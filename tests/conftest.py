"""Carga los scripts standalone (las carpetas empiezan con dígitos)."""

from __future__ import annotations

import importlib.util
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def load_script(nombre: str, ruta: Path):
    spec = importlib.util.spec_from_file_location(nombre, ruta)
    if spec is None or spec.loader is None:
        raise ImportError(f"No se pudo cargar {ruta}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


@pytest.fixture(scope="session")
def consolidador():
    return load_script(
        "consolidar_comprobantes",
        ROOT / "04_consolidador_comprobantes_iva" / "consolidar_comprobantes.py",
    )


@pytest.fixture(scope="session")
def conciliador():
    return load_script(
        "conciliar_banco",
        ROOT / "05_conciliador_extracto_bancario" / "conciliar_banco.py",
    )


@pytest.fixture(scope="session")
def monotributo():
    return load_script(
        "control_monotributo",
        ROOT / "06_control_monotributo_alertas" / "control_monotributo.py",
    )
