"""Tests rapidos del clasificador de gastos (datos sinteticos)."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
PROYECTO = ROOT / "11_clasificador_gastos_ml"


@pytest.fixture(scope="session")
def gastos_ml():
    from tests.conftest import load_script

    return load_script("gastos_ml", PROYECTO / "gastos_ml.py")


@pytest.fixture(scope="session")
def generar_datos():
    from tests.conftest import load_script

    return load_script("generar_datos", PROYECTO / "generar_datos.py")


@pytest.fixture(scope="session")
def clasificar_mod():
    from tests.conftest import load_script

    return load_script("clasificar_gastos", PROYECTO / "clasificar.py")


def test_generacion_reproducible_y_esquema(generar_datos, gastos_ml):
    a = generar_datos.generar_dataset(n_filas=240, semilla=42)
    b = generar_datos.generar_dataset(n_filas=240, semilla=42)
    c = generar_datos.generar_dataset(n_filas=240, semilla=7)

    pd.testing.assert_frame_equal(a, b)
    assert not a.equals(c)
    assert list(a.columns) == gastos_ml.COLUMNAS_DATOS
    assert len(a) == 240
    assert set(a["categoria"]) == set(gastos_ml.CATEGORIAS)
    assert a["monto"].min() > 0
    assert set(a["tipo_comprobante"]).issubset(set(gastos_ml.TIPOS_COMPROBANTE))


def test_dataset_publicado_es_sintetico_y_completo(gastos_ml):
    ruta = PROYECTO / "datos_entrada" / "gastos_sinteticos_EJEMPLO.csv"
    muestra = PROYECTO / "datos_entrada" / "gastos_a_clasificar_EJEMPLO.csv"
    assert ruta.is_file()
    assert muestra.is_file()
    df = pd.read_csv(ruta, sep=";", encoding="utf-8-sig")
    assert list(df.columns) == gastos_ml.COLUMNAS_DATOS
    assert len(df) >= 2000
    assert set(df["categoria"]) == set(gastos_ml.CATEGORIAS)
    muestra_df = pd.read_csv(muestra, sep=";", encoding="utf-8-sig")
    assert "categoria" not in muestra_df.columns
    assert len(muestra_df) >= 10


def test_pipeline_entrena_en_muestra_chica(generar_datos, gastos_ml):
    df = generar_datos.generar_dataset(n_filas=160, semilla=42)
    pipe = gastos_ml.construir_pipeline(
        "regresion_logistica",
        max_features_word=400,
        max_features_char=400,
    )
    X = gastos_ml.preparar_features(df)
    y = df["categoria"]
    pipe.fit(X, y)
    pred = pipe.predict(X)
    assert len(pred) == len(df)
    assert set(pred).issubset(set(gastos_ml.CATEGORIAS))
    proba = pipe.predict_proba(X)
    assert proba.shape == (len(df), len(pipe.classes_))


def test_modelo_supera_baseline_dummy(generar_datos, gastos_ml):
    from sklearn.metrics import accuracy_score, f1_score
    from sklearn.model_selection import train_test_split

    df = generar_datos.generar_dataset(n_filas=280, semilla=42)
    X = gastos_ml.preparar_features(df)
    y = df["categoria"]
    X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.25, random_state=42, stratify=y)

    dummy = gastos_ml.construir_pipeline("dummy", max_features_word=500, max_features_char=500)
    modelo = gastos_ml.construir_pipeline("regresion_logistica", max_features_word=500, max_features_char=500)
    dummy.fit(X_train, y_train)
    modelo.fit(X_train, y_train)

    dummy_pred = dummy.predict(X_test)
    modelo_pred = modelo.predict(X_test)
    dummy_f1 = f1_score(y_test, dummy_pred, average="macro", zero_division=0)
    modelo_f1 = f1_score(y_test, modelo_pred, average="macro", zero_division=0)
    assert modelo_f1 > dummy_f1
    assert accuracy_score(y_test, modelo_pred) > accuracy_score(y_test, dummy_pred)


def test_clasificar_formato_y_umbral(generar_datos, gastos_ml, clasificar_mod, tmp_path):
    df = generar_datos.generar_dataset(n_filas=140, semilla=3)
    pipe = gastos_ml.construir_pipeline(
        "regresion_logistica",
        max_features_word=400,
        max_features_char=400,
    )
    pipe.fit(gastos_ml.preparar_features(df), df["categoria"])

    entrada = df.drop(columns=["categoria"]).head(12)
    alto = clasificar_mod.clasificar_dataframe(entrada, pipe, umbral=0.99)
    bajo = clasificar_mod.clasificar_dataframe(entrada, pipe, umbral=0.01)

    for salida in (alto, bajo):
        assert list(salida.columns[-4:]) == [
            "categoria_predicha",
            "confianza",
            "revision",
            "umbral_confianza",
        ]
        assert salida["confianza"].between(0, 1).all()
        assert set(salida["categoria_predicha"]).issubset(set(gastos_ml.CATEGORIAS))

    assert (bajo["revision"] == "ok").all()
    assert (alto["revision"] == gastos_ml.ETIQUETA_REVISION).sum() >= 1

    csv_out = tmp_path / "salida.csv"
    xlsx_out = tmp_path / "salida.xlsx"
    clasificar_mod.guardar_salida(bajo, csv_out)
    clasificar_mod.guardar_salida(bajo, xlsx_out)
    leido = pd.read_csv(csv_out, sep=";", encoding="utf-8-sig")
    assert "categoria_predicha" in leido.columns
    assert leido["fecha"].astype(str).str.match(r"\d{2}/\d{2}/\d{4}").all()
    assert xlsx_out.is_file() and xlsx_out.stat().st_size > 0


def test_parse_monto_formatos_argentinos(gastos_ml):
    assert gastos_ml.parse_monto("18.422,42") == pytest.approx(18422.42)
    assert gastos_ml.parse_monto("$ 1.250.000,50") == pytest.approx(1250000.50)
    assert gastos_ml.parse_monto("125000.50") == pytest.approx(125000.50)


def test_fechas_se_normalizan_a_formato_argentino(gastos_ml):
    assert gastos_ml.formatear_fecha("2026-05-04") == "04/05/2026"
    assert gastos_ml.formatear_fecha("12/04/2026") == "12/04/2026"
    assert gastos_ml.formatear_fecha("4/5/2026") == "04/05/2026"
    assert gastos_ml.parse_fecha("no-es-fecha") is None


def test_barra_confianza_usa_colores_por_nivel(gastos_ml):
    alta = gastos_ml.barra_confianza(0.99, umbral=0.55)
    media = gastos_ml.barra_confianza(0.60, umbral=0.55)
    baja = gastos_ml.barra_confianza(0.40, umbral=0.55)
    assert "🟩" in alta and "99 %" in alta
    assert "🟨" in media
    assert "🟥" in baja
    assert gastos_ml.marca_nivel(0.99, 0.55) == "🟢"
    assert gastos_ml.marca_nivel(0.40, 0.55) == "🔴"


def test_ypf_playa_queda_como_combustible(generar_datos):
    df = generar_datos.generar_dataset(n_filas=800, semilla=42)
    texto = (df["proveedor"].fillna("") + " " + df["descripcion"].fillna("")).str.lower()
    playa = df[texto.str.contains("playa") & texto.str.contains("ypf|shell|axion|puma")]
    assert len(playa) >= 5
    proporcion_combustible = (playa["categoria"] == "Combustible y movilidad").mean()
    assert proporcion_combustible >= 0.85


def test_validar_csv_ok_y_errores_claros(gastos_ml):
    muestra = pd.read_csv(
        PROYECTO / "datos_entrada" / "gastos_a_clasificar_EJEMPLO.csv",
        sep=";",
        encoding="utf-8-sig",
    )
    muestra = gastos_ml.normalizar_columnas(muestra)
    assert gastos_ml.validar_tabla_gastos(muestra) == []

    vacio = pd.DataFrame()
    assert any("vacío" in e.lower() or "vacio" in e.lower() for e in gastos_ml.validar_tabla_gastos(vacio))

    incompleto = pd.DataFrame({"fecha": ["01/01/2026"], "proveedor": ["YPF"]})
    errores = gastos_ml.validar_tabla_gastos(incompleto)
    assert errores
    assert "Faltan columnas" in errores[0]
    assert "plantilla" in errores[0].lower()

    malo = muestra.copy()
    malo.loc[0, "monto"] = "no-es-un-monto"
    errores_monto = gastos_ml.validar_tabla_gastos(malo)
    assert any("montos" in e.lower() for e in errores_monto)

    mala_fecha = muestra.copy()
    mala_fecha.loc[0, "fecha"] = "fecha-rara"
    errores_fecha = gastos_ml.validar_tabla_gastos(mala_fecha)
    assert any("fechas" in e.lower() for e in errores_fecha)


def test_explicar_prediccion_en_lenguaje_simple(gastos_ml):
    import joblib

    modelo = joblib.load(PROYECTO / "modelo" / "clasificador_gastos.joblib")
    fila = gastos_ml.leer_tabla(PROYECTO / "datos_entrada" / "gastos_a_clasificar_EJEMPLO.csv").iloc[[0]]
    explicacion = gastos_ml.explicar_prediccion(modelo, fila, top_n=4)

    assert explicacion["categoria"] in gastos_ml.CATEGORIAS
    assert 0 <= explicacion["confianza"] <= 1
    assert 1 <= len(explicacion["pistas"]) <= 4
    assert explicacion["texto_plano"]
    for pista in explicacion["pistas"]:
        assert pista["texto"]
        assert pista["aporte"] > 0
        assert any(palabra in pista["texto"].lower() for palabra in ("palabra", "letras", "comprobante", "monto"))


def test_app_streamlit_smoke():
    pytest.importorskip("streamlit")
    from streamlit.testing.v1 import AppTest

    at = AppTest.from_file(str(PROYECTO / "app.py"), default_timeout=20)
    at.run()
    assert not at.exception
    assert "Clasificador de gastos" in " ".join(t.value for t in at.title)
    # El botón de ejemplo tiene que poder clasificar sin subir un archivo.
    botones = [b for b in at.button if "ejemplo" in b.label.lower()]
    assert botones, "No aparece el botón para probar el archivo de ejemplo"
    botones[0].click().run()
    assert not at.exception
    assert at.metric
