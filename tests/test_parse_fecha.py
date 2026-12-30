"""Formatos de fecha aceptados por el consolidador y el conciliador."""

from __future__ import annotations

from datetime import date

import pytest


@pytest.mark.parametrize(
    "valor,esperado",
    [
        ("01/11/2026", date(2026, 11, 1)),
        ("2026-11-01", date(2026, 11, 1)),
        ("01-11-2026", date(2026, 11, 1)),
        ("  15/03/2026  ", date(2026, 3, 15)),
    ],
)
def test_parse_fecha_conciliador(conciliador, valor, esperado):
    assert conciliador.parse_fecha(valor) == esperado


def test_parse_fecha_conciliador_invalida(conciliador):
    with pytest.raises(ValueError, match="Fecha no reconocida"):
        conciliador.parse_fecha("31-31-2026")


@pytest.mark.parametrize(
    "valor,esperado",
    [
        ("22/10/2026", date(2026, 10, 22)),
        ("3/10/2026", date(2026, 10, 3)),
        ("2026-10-10", date(2026, 10, 10)),
        ("01-11-2026", date(2026, 11, 1)),
        ("22/10/26", date(2026, 10, 22)),
        ("2026/10/22", date(2026, 10, 22)),
    ],
)
def test_parse_fecha_consolidador(consolidador, valor, esperado):
    assert consolidador.parse_fecha(valor) == esperado


def test_parse_fecha_consolidador_invalida_devuelve_none(consolidador):
    assert consolidador.parse_fecha("no-es-fecha") is None
