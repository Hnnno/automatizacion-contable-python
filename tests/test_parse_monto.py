"""Casos de parse_monto en los tres módulos del portafolio."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]

# Formatos habituales en extractos bancarios y exportaciones ARCA.
CASOS_OK = [
    ("1.250.000", 1_250_000.0),
    ("$ 1.250.000,50", 1_250_000.50),
    ("1.250.000,50", 1_250_000.50),
    ("1,250,000.50", 1_250_000.50),
    ("1250000.00", 1_250_000.00),
    ("1250000,00", 1_250_000.00),
    ("-1.500,00", -1_500.00),
    ("(1.500,00)", -1_500.00),
    ("  1.250.000,50  ", 1_250_000.50),
    ("1\u00a0250\u00a0000,50", 1_250_000.50),
    ("$\u00a01.250.000,50", 1_250_000.50),
    # Un único separador + exactamente 3 dígitos = miles; si no, decimal.
    ("1.250", 1_250.0),
    ("1,250", 1_250.0),
    ("12,50", 12.50),
    ("12.50", 12.50),
    ("0,00", 0.0),
    ("", 0.0),
    (None, 0.0),
]


def _assert_monto(parse, valor, esperado):
    obtenido = parse(valor)
    assert obtenido == pytest.approx(esperado), f"{valor!r} → {obtenido!r}, se esperaba {esperado!r}"


@pytest.mark.parametrize("valor,esperado", CASOS_OK)
def test_parse_monto_consolidador(consolidador, valor, esperado):
    _assert_monto(consolidador.parse_monto, valor, esperado)


@pytest.mark.parametrize("valor,esperado", CASOS_OK)
def test_parse_monto_conciliador(conciliador, valor, esperado):
    _assert_monto(conciliador.parse_monto, valor, esperado)


@pytest.mark.parametrize("valor,esperado", CASOS_OK)
def test_parse_monto_monotributo(monotributo, valor, esperado):
    _assert_monto(monotributo.parse_monto, valor, esperado)


def test_parse_monto_invalido_consolidador_devuelve_none(consolidador):
    # El consolidador informa el dato ilegible en la hoja de auditoría.
    assert consolidador.parse_monto("abc") is None
    assert consolidador.parse_monto("12,34,56.78.90") is None


@pytest.mark.parametrize("modulo", ["conciliador", "monotributo"])
def test_parse_monto_invalido_menciona_valor_original(modulo, conciliador, monotributo):
    parse = conciliador.parse_monto if modulo == "conciliador" else monotributo.parse_monto
    with pytest.raises(ValueError, match="no-es-un-monto"):
        parse("no-es-un-monto")


def _montos_csv(path: Path, columnas: list[str]) -> list[str]:
    df = pd.read_csv(path, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    df.columns = [c.strip().lower() for c in df.columns]
    valores = []
    for col in columnas:
        valores.extend(v for v in df[col].dropna().tolist() if str(v).strip())
    return valores


def test_montos_csv_conciliador_conservan_significado(conciliador):
    """Los CSV de ejemplo no deben cambiar de valor con la nueva regla."""
    extracto = ROOT / "05_conciliador_extracto_bancario" / "datos_entrada" / "extracto_banco.csv"
    libro = ROOT / "05_conciliador_extracto_bancario" / "datos_entrada" / "libro_banco_interno.csv"
    for valor in _montos_csv(extracto, ["credito", "debito"]) + _montos_csv(libro, ["ingreso", "egreso"]):
        # En estos CSV el decimal es siempre de 2 dígitos (.00 o ,00).
        esperado = float(valor.replace(",", "."))
        assert conciliador.parse_monto(valor) == pytest.approx(esperado)


def test_montos_csv_monotributo_conservan_significado(monotributo):
    fact = ROOT / "06_control_monotributo_alertas" / "datos_entrada" / "facturacion_clientes.csv"
    topes = ROOT / "06_control_monotributo_alertas" / "datos_entrada" / "topes_monotributo_EJEMPLO.csv"
    valores = _montos_csv(fact, ["facturacion"]) + _montos_csv(topes, ["tope_ingresos_brutos_anuales"])
    for valor in valores:
        if "," in valor and "." in valor:
            esperado = float(valor.replace(".", "").replace(",", "."))
        elif "," in valor:
            esperado = float(valor.replace(",", "."))
        else:
            esperado = float(valor)
        assert monotributo.parse_monto(valor) == pytest.approx(esperado)
