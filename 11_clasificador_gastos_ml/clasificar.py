#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Clasifica un CSV/Excel de gastos con el modelo entrenado.

Portafolio de Gabriel Juarez.
AVISO: el modelo se entreno con DATOS SINTETICOS DE EJEMPLO. Las predicciones
sobre archivos reales deben revisarse; no reemplazan el criterio contable.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import joblib
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from gastos_ml import (  # noqa: E402
    ETIQUETA_REVISION,
    RUTA_MODELO,
    RUTA_MUESTRA,
    UMBRAL_DEFAULT,
    leer_tabla,
    marcar_revision,
    preparar_features,
    probabilidades,
)

SALIDA_DEFAULT = BASE_DIR / "gastos_clasificados_EJEMPLO.xlsx"


def clasificar_dataframe(df: pd.DataFrame, modelo, umbral: float = UMBRAL_DEFAULT) -> pd.DataFrame:
    if umbral < 0 or umbral > 1:
        raise ValueError("El umbral de confianza debe estar entre 0 y 1")
    features = preparar_features(df)
    pred, conf, _ = probabilidades(modelo, features)
    out = df.copy()
    out["categoria_predicha"] = pred
    out["confianza"] = [round(float(c), 4) for c in conf]
    out["revision"] = marcar_revision(conf, umbral)
    out["umbral_confianza"] = umbral
    return out


def guardar_salida(df: pd.DataFrame, ruta: Path) -> Path:
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if ruta.suffix.lower() in {".xlsx", ".xls"}:
        with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Clasificacion")
            resumen = (
                df.groupby(["categoria_predicha", "revision"], dropna=False)
                .size()
                .reset_index(name="cantidad")
            )
            resumen.to_excel(writer, index=False, sheet_name="Resumen")
            meta = pd.DataFrame(
                {
                    "nota": [
                        "DATOS Y PREDICCIONES DE EJEMPLO. El modelo se entreno con datos sinteticos.",
                        f"Filas marcadas '{ETIQUETA_REVISION}': {int((df['revision'] == ETIQUETA_REVISION).sum())}",
                    ]
                }
            )
            meta.to_excel(writer, index=False, sheet_name="Aviso")
    else:
        df.to_csv(ruta, index=False, sep=";", encoding="utf-8-sig")
    return ruta


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Clasifica gastos en categorias contables.")
    parser.add_argument("--entrada", type=Path, default=RUTA_MUESTRA)
    parser.add_argument("--salida", type=Path, default=SALIDA_DEFAULT)
    parser.add_argument("--modelo", type=Path, default=RUTA_MODELO)
    parser.add_argument("--umbral", type=float, default=UMBRAL_DEFAULT, help="Confianza minima; debajo se marca revision manual")
    args = parser.parse_args(argv)

    if not args.modelo.is_file():
        raise SystemExit(f"No esta el modelo {args.modelo}. Ejecuta primero: python3 entrenar.py")
    if not args.entrada.is_file():
        raise SystemExit(f"No se encontro la entrada: {args.entrada}")

    modelo = joblib.load(args.modelo)
    df = leer_tabla(args.entrada)
    clasificado = clasificar_dataframe(df, modelo, umbral=args.umbral)
    guardar_salida(clasificado, args.salida)

    n_rev = int((clasificado["revision"] == ETIQUETA_REVISION).sum())
    print("Clasificacion de ejemplo. El modelo se entreno con datos SINTETICOS.")
    print(f"Filas: {len(clasificado)}  |  a revisar manualmente: {n_rev}  |  umbral: {args.umbral}")
    print(clasificado["categoria_predicha"].value_counts().to_string())
    print(f"Salida: {args.salida}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
