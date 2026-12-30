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


def leer_tabla(ruta: Path) -> pd.DataFrame:
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")
    if ruta.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(ruta, dtype=str)
    else:
        df = pd.read_csv(ruta, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    df.columns = [re.sub(r"\s+", "_", c.strip().lower()) for c in df.columns]
    alias = {
        "concepto": "descripcion",
        "tipo": "tipo_comprobante",
        "importe": "monto",
        "total": "monto",
    }
    df = df.rename(columns={k: v for k, v in alias.items() if k in df.columns and v not in df.columns})
    return df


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
