"""Utilidades compartidas del clasificador de gastos.

Portafolio de Gabriel Juarez.
Los datos de este proyecto son SINTETICOS / de ejemplo: no corresponden a
comprobantes, proveedores ni importes reales.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.dummy import DummyClassifier
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import FunctionTransformer, OneHotEncoder, StandardScaler
from sklearn.svm import LinearSVC
from sklearn.calibration import CalibratedClassifierCV

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

SEMILLA = 42
N_FILAS_DEFAULT = 3600
UMBRAL_DEFAULT = 0.55
ETIQUETA_REVISION = "revisar manualmente"

CATEGORIAS = [
    "Alquiler",
    "Servicios",
    "Insumos de oficina",
    "Honorarios profesionales",
    "Impuestos y tasas",
    "Combustible y movilidad",
    "Comidas y viaticos",
    "Software y suscripciones",
    "Mantenimiento y reparaciones",
    "Bancarios y comisiones",
]

COLUMNAS_DATOS = [
    "fecha",
    "proveedor",
    "descripcion",
    "tipo_comprobante",
    "monto",
    "categoria",
]
COLUMNAS_ENTRADA = [
    "fecha",
    "proveedor",
    "descripcion",
    "tipo_comprobante",
    "monto",
]
TIPOS_COMPROBANTE = ["Factura A", "Factura B", "Factura C", "Ticket", "Recibo"]

RUTA_DATOS = BASE_DIR / "datos_entrada" / "gastos_sinteticos_EJEMPLO.csv"
RUTA_MUESTRA = BASE_DIR / "datos_entrada" / "gastos_a_clasificar_EJEMPLO.csv"
RUTA_MODELO = BASE_DIR / "modelo" / "clasificador_gastos.joblib"
RUTA_METRICAS = BASE_DIR / "modelo" / "metricas.json"
RUTA_MATRIZ = BASE_DIR / "matriz_confusion.png"

STOPWORDS_ES = [
    "de", "la", "el", "los", "las", "del", "y", "en", "a", "por", "para",
    "con", "un", "una", "al", "se", "su", "sus", "o", "u", "que", "es",
]


def parse_monto(valor) -> float:
    """Convierte montos en formato argentino o anglosajón a float."""
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        raise ValueError("Monto vacío")
    if isinstance(valor, (int, float, np.integer, np.floating)):
        return float(valor)

    texto = str(valor).strip()
    if not texto:
        raise ValueError("Monto vacío")
    texto = texto.replace("\u00a0", " ").replace("$", "").replace("ARS", "").strip()
    negativo = texto.startswith("(") and texto.endswith(")")
    if negativo:
        texto = texto[1:-1].strip()
    if texto.startswith("-"):
        negativo = True
        texto = texto[1:].strip()
    texto = texto.replace(" ", "")
    if not texto:
        raise ValueError(f"Monto no reconocido: {valor!r}")

    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        partes = texto.split(",")
        if len(partes) == 2 and len(partes[1]) == 3 and partes[0].isdigit():
            texto = "".join(partes)
        else:
            texto = texto.replace(",", ".")
    elif "." in texto:
        partes = texto.split(".")
        if len(partes) == 2 and len(partes[1]) == 3 and partes[0].isdigit():
            texto = "".join(partes)

    try:
        monto = float(texto)
    except ValueError as exc:
        raise ValueError(f"Monto no reconocido: {valor!r}") from exc
    return -monto if negativo else monto


def _serie_texto(df: pd.DataFrame, columna: str) -> pd.Series:
    if columna not in df.columns:
        return pd.Series([""] * len(df), index=df.index)
    return df[columna].fillna("").astype(str)


def preparar_features(df: pd.DataFrame) -> pd.DataFrame:
    """Arma las columnas que consume el Pipeline (texto, tipo y monto)."""
    out = pd.DataFrame(index=df.index)
    proveedor = _serie_texto(df, "proveedor")
    descripcion = _serie_texto(df, "descripcion")
    if "concepto" in df.columns and descripcion.str.strip().eq("").all():
        descripcion = _serie_texto(df, "concepto")
    out["texto"] = (proveedor + " " + descripcion).str.replace(r"\s+", " ", regex=True).str.strip()
    tipo = _serie_texto(df, "tipo_comprobante")
    if "tipo" in df.columns and tipo.str.strip().eq("").all():
        tipo = _serie_texto(df, "tipo")
    out["tipo_comprobante"] = tipo.replace("", "Desconocido")
    montos = []
    col_monto = "monto" if "monto" in df.columns else None
    if col_monto is None:
        raise ValueError("Falta la columna monto")
    for valor in df[col_monto]:
        montos.append(parse_monto(valor))
    out["monto"] = np.clip(np.asarray(montos, dtype=float), a_min=0.0, a_max=None)
    return out


def _log1p_monto(valores):
    arr = np.asarray(valores, dtype=float).reshape(-1, 1)
    return np.log1p(np.clip(arr, a_min=0.0, a_max=None))


def construir_preprocesador(max_features_word: int = 6000, max_features_char: int = 8000) -> ColumnTransformer:
    texto_word = TfidfVectorizer(
        analyzer="word",
        ngram_range=(1, 2),
        min_df=2,
        max_features=max_features_word,
        lowercase=True,
        strip_accents="unicode",
        stop_words=STOPWORDS_ES,
        sublinear_tf=True,
    )
    texto_char = TfidfVectorizer(
        analyzer="char_wb",
        ngram_range=(3, 5),
        min_df=2,
        max_features=max_features_char,
        lowercase=True,
        strip_accents="unicode",
        sublinear_tf=True,
    )
    monto = Pipeline(
        steps=[
            ("log1p", FunctionTransformer(_log1p_monto, validate=False)),
            ("escala", StandardScaler()),
        ]
    )
    return ColumnTransformer(
        transformers=[
            ("tfidf_word", texto_word, "texto"),
            ("tfidf_char", texto_char, "texto"),
            ("tipo", OneHotEncoder(handle_unknown="ignore"), ["tipo_comprobante"]),
            ("monto", monto, ["monto"]),
        ]
    )


def construir_clasificador(nombre: str, semilla: int = SEMILLA):
    if nombre == "dummy":
        return DummyClassifier(strategy="most_frequent", random_state=semilla)
    if nombre == "regresion_logistica":
        return LogisticRegression(
            max_iter=2000,
            solver="lbfgs",
            class_weight="balanced",
            random_state=semilla,
        )
    if nombre == "linear_svc":
        base = LinearSVC(
            class_weight="balanced",
            random_state=semilla,
            max_iter=4000,
            dual="auto",
        )
        return CalibratedClassifierCV(base, method="sigmoid", cv=3)
    raise ValueError(f"Modelo no reconocido: {nombre}")


def construir_pipeline(
    nombre: str,
    semilla: int = SEMILLA,
    max_features_word: int = 6000,
    max_features_char: int = 8000,
) -> Pipeline:
    return Pipeline(
        steps=[
            ("prep", construir_preprocesador(max_features_word, max_features_char)),
            ("clf", construir_clasificador(nombre, semilla)),
        ]
    )


def normalizar_columnas(df: pd.DataFrame) -> pd.DataFrame:
    """Pasa los encabezados a minúsculas y acepta alias habituales."""
    out = df.copy()
    out.columns = [re.sub(r"\s+", "_", str(c).strip().lower()) for c in out.columns]
    alias = {
        "concepto": "descripcion",
        "tipo": "tipo_comprobante",
        "importe": "monto",
        "total": "monto",
    }
    return out.rename(columns={k: v for k, v in alias.items() if k in out.columns and v not in out.columns})


def leer_tabla(ruta: Path) -> pd.DataFrame:
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")
    if ruta.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(ruta, dtype=str)
    else:
        df = pd.read_csv(ruta, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    return normalizar_columnas(df)


def leer_tabla_subida(archivo, nombre: str) -> pd.DataFrame:
    """Lee un CSV o Excel subido por el usuario."""
    nombre = (nombre or "").lower()
    try:
        if nombre.endswith((".xlsx", ".xls")):
            df = pd.read_excel(archivo, dtype=str)
        else:
            df = pd.read_csv(archivo, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    except Exception as exc:
        raise ValueError(
            "No se pudo leer el archivo. Tiene que ser un CSV o Excel con encabezados en la primera fila."
        ) from exc
    return normalizar_columnas(df)


def probabilidades(modelo: Pipeline, features: pd.DataFrame) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    clases = np.asarray(modelo.classes_)
    if hasattr(modelo, "predict_proba"):
        proba = modelo.predict_proba(features)
    else:
        pred = modelo.predict(features)
        proba = np.zeros((len(features), len(clases)))
        for i, etiqueta in enumerate(pred):
            proba[i, list(clases).index(etiqueta)] = 1.0
    idx = proba.argmax(axis=1)
    pred = clases[idx]
    conf = proba.max(axis=1)
    return pred, conf, proba


def marcar_revision(confianza: np.ndarray, umbral: float) -> list[str]:
    return [ETIQUETA_REVISION if c < umbral else "ok" for c in confianza]


def validar_tabla_gastos(df: pd.DataFrame) -> list[str]:
    """Revisa un archivo de gastos y devuelve errores en lenguaje simple.

    Lista vacía = el archivo se puede clasificar.
    """
    errores: list[str] = []
    if df is None or df.empty:
        return ["El archivo está vacío. Tiene que tener al menos una fila de gastos."]

    faltantes = [c for c in COLUMNAS_ENTRADA if c not in df.columns]
    if faltantes:
        nombres = ", ".join(faltantes)
        esperadas = ", ".join(COLUMNAS_ENTRADA)
        errores.append(
            f"Faltan columnas: {nombres}. "
            f"El archivo tiene que incluir: {esperadas}. "
            "Podés descargar la plantilla de ejemplo desde la aplicación."
        )
        return errores

    if df["proveedor"].fillna("").astype(str).str.strip().eq("").all() and df[
        "descripcion"
    ].fillna("").astype(str).str.strip().eq("").all():
        errores.append("Todas las filas tienen proveedor y descripción vacíos.")

    montos_malos = []
    for i, valor in enumerate(df["monto"].tolist(), start=1):
        try:
            parse_monto(valor)
        except ValueError:
            montos_malos.append(i)
            if len(montos_malos) >= 5:
                break
    if montos_malos:
        filas = ", ".join(str(n) for n in montos_malos)
        errores.append(
            f"Hay montos que no se entienden (filas {filas}). "
            "Usá números como 12500.50 o 12.500,50."
        )
    return errores


def _nombres_features(modelo: Pipeline) -> list[str]:
    """Nombres de columnas internas del modelo ya entrenado.

    El transformador del monto no expone nombres, así que se reconstruyen
    en el mismo orden en que ColumnTransformer arma la matriz.
    """
    prep = modelo.named_steps["prep"]
    palabras = prep.named_transformers_["tfidf_word"].get_feature_names_out()
    letras = prep.named_transformers_["tfidf_char"].get_feature_names_out()
    tipos = prep.named_transformers_["tipo"].get_feature_names_out(["tipo_comprobante"])
    return (
        [f"palabra:{n}" for n in palabras]
        + [f"letras:{n}" for n in letras]
        + [f"tipo:{n}" for n in tipos]
        + ["monto"]
    )


def _texto_feature(nombre: str, categoria: str, valor_feature: float, monto: float) -> str:
    """Pasa un feature interno a una frase corta para el usuario."""
    if nombre.startswith("palabra:"):
        palabra = nombre.split(":", 1)[1]
        return f"La palabra «{palabra}» empujó la predicción hacia {categoria}."
    if nombre.startswith("letras:"):
        letras = nombre.split(":", 1)[1].strip()
        return f"La secuencia de letras «{letras}» empujó la predicción hacia {categoria}."
    if nombre.startswith("tipo:"):
        tipo = nombre.split(":", 1)[1].replace("tipo_comprobante_", "")
        return f"El tipo de comprobante {tipo} sumó a favor de {categoria}."
    if nombre == "monto":
        monto_txt = f"$ {monto:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        if valor_feature < 0:
            return (
                f"El monto {monto_txt} es más bajo que el promedio de los gastos de ejemplo "
                f"y eso coincidió con {categoria}."
            )
        return (
            f"El monto {monto_txt} es más alto que el promedio de los gastos de ejemplo "
            f"y eso coincidió con {categoria}."
        )
    return f"El dato «{nombre}» influyó en la predicción de {categoria}."


def explicar_prediccion(modelo: Pipeline, fila: pd.DataFrame, top_n: int = 5) -> dict:
    """Explica una predicción con los coeficientes de la regresión logística.

    Devuelve la categoría, la confianza y las pistas que más empujaron
    esa categoría (palabras, tipo de comprobante o monto).
    """
    if len(fila) != 1:
        raise ValueError("explicar_prediccion espera exactamente una fila")
    clf = modelo.named_steps["clf"]
    if not hasattr(clf, "coef_"):
        raise ValueError("La explicación pide un modelo lineal con coeficientes (regresión logística).")

    features = preparar_features(fila)
    pred, conf, _ = probabilidades(modelo, features)
    categoria = str(pred[0])
    X = modelo.named_steps["prep"].transform(features)
    vector = X[0].toarray().ravel() if hasattr(X, "toarray") else np.asarray(X[0]).ravel()
    nombres = _nombres_features(modelo)
    if len(nombres) != len(vector):
        raise RuntimeError("No coinciden los nombres de features con el modelo entrenado.")

    idx_clase = list(modelo.classes_).index(categoria)
    aportes = clf.coef_[idx_clase] * vector
    # Primero palabras y tipo/monto: se leen mejor que los fragmentos de letras.
    orden = np.argsort(aportes)[::-1]
    elegidos = []
    vistos = set()
    for i in orden:
        if aportes[i] <= 0:
            break
        nombre = nombres[i]
        if nombre.startswith("letras:") and any(n.startswith("palabra:") for n in vistos):
            continue
        elegidos.append(i)
        vistos.add(nombre)
        if len(elegidos) >= top_n:
            break
    if not elegidos:
        elegidos = [int(orden[0])]

    monto = float(features.iloc[0]["monto"])
    pistas = []
    for i in elegidos:
        pistas.append(
            {
                "feature": nombres[i],
                "aporte": float(aportes[i]),
                "texto": _texto_feature(nombres[i], categoria, float(vector[i]), monto),
            }
        )
    return {
        "categoria": categoria,
        "confianza": float(conf[0]),
        "pistas": pistas,
        "texto_plano": " ".join(p["texto"] for p in pistas),
    }


def plantilla_csv() -> str:
    """Plantilla mínima para que el usuario arme su CSV."""
    return (
        "fecha;proveedor;descripcion;tipo_comprobante;monto\n"
        "15/03/2026;YPF SA;carga nafta super;Ticket;25000,00\n"
        "16/03/2026;Edenor SA;factura de luz;Factura B;18450,30\n"
    )
