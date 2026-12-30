#!/usr/bin/env python3
"""Clasifica un CSV/Excel de gastos con el modelo entrenado.

Portafolio de Gabriel Juarez.
AVISO: el modelo se entrenó con DATOS SINTETICOS DE EJEMPLO. Las predicciones
sobre archivos reales deben revisarse; no reemplazan el criterio contable.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from gastos_ml import (  # noqa: E402
    ETIQUETA_REVISION,
    RUTA_MODELO,
    RUTA_MUESTRA,
    UMBRAL_DEFAULT,
    cargar_modelo,
    clasificar_dataframe,
    leer_tabla,
    parse_monto,
    validar_tabla_gastos,
)

SALIDA_DEFAULT = BASE_DIR / "gastos_clasificados_EJEMPLO.xlsx"


def resumen_por_categoria(df: pd.DataFrame) -> pd.DataFrame:
    """Totales de cantidad y monto por categoría final o predicha."""
    tmp = df.copy()
    tmp["monto_num"] = tmp["monto"].map(parse_monto)
    columna = "categoria_final" if "categoria_final" in tmp.columns else "categoria_predicha"
    return (
        tmp.groupby(columna, dropna=False)
        .agg(cantidad=("monto_num", "size"), monto_ars=("monto_num", "sum"))
        .reset_index()
        .rename(columns={columna: "categoria"})
        .sort_values("monto_ars", ascending=False)
    )


def guardar_salida(df: pd.DataFrame, ruta: Path) -> Path:
    """Guarda la clasificación en CSV o Excel, con una hoja de resumen."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if ruta.suffix.lower() in {".xlsx", ".xls"}:
        with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Clasificacion")
            resumen_por_categoria(df).to_excel(writer, index=False, sheet_name="Resumen")
            meta = pd.DataFrame(
                {
                    "nota": [
                        "DATOS Y PREDICCIONES DE EJEMPLO. El modelo se entrenó con datos sintéticos.",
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
    parser.add_argument(
        "--umbral",
        type=float,
        default=UMBRAL_DEFAULT,
        help="Confianza minima; debajo se marca revision manual",
    )
    args = parser.parse_args(argv)

    try:
        modelo = cargar_modelo(args.modelo)
        df = leer_tabla(args.entrada)
    except (FileNotFoundError, ValueError) as exc:
        raise SystemExit(str(exc)) from exc

    errores = validar_tabla_gastos(df)
    if errores:
        raise SystemExit("No se pudo clasificar el archivo:\n- " + "\n- ".join(errores))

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
