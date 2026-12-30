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
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.25, random_state=42, stratify=y
    )

    dummy = gastos_ml.construir_pipeline("dummy", max_features_word=500, max_features_char=500)
    modelo = gastos_ml.construir_pipeline(
        "regresion_logistica", max_features_word=500, max_features_char=500
    )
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
    assert xlsx_out.is_file() and xlsx_out.stat().st_size > 0


def test_parse_monto_formatos_argentinos(gastos_ml):
    assert gastos_ml.parse_monto("18.422,42") == pytest.approx(18422.42)
    assert gastos_ml.parse_monto("$ 1.250.000,50") == pytest.approx(1250000.50)
    assert gastos_ml.parse_monto("125000.50") == pytest.approx(125000.50)
