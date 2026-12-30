#!/usr/bin/env python3
"""Entrena y evalua el clasificador de gastos.

Portafolio de Gabriel Juarez.
AVISO: el entrenamiento usa DATOS SINTETICOS DE EJEMPLO, no comprobantes reales.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import joblib
import matplotlib
import numpy as np
import pandas as pd

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from sklearn.metrics import (  # noqa: E402
    accuracy_score,
    classification_report,
    confusion_matrix,
    f1_score,
)
from sklearn.model_selection import StratifiedKFold, cross_val_score, train_test_split

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from gastos_ml import (  # noqa: E402
    CATEGORIAS,
    N_FILAS_DEFAULT,
    RUTA_DATOS,
    RUTA_MATRIZ,
    RUTA_METRICAS,
    RUTA_MODELO,
    SEMILLA,
    construir_pipeline,
    leer_tabla,
    preparar_features,
)
from generar_datos import generar_dataset, guardar_csv  # noqa: E402

MODELOS = ["dummy", "regresion_logistica", "linear_svc"]


def asegurar_datos(ruta: Path, n_filas: int, semilla: int) -> pd.DataFrame:
    if not ruta.is_file():
        print(f"No hay dataset en {ruta}. Se generan datos SINTETICOS de ejemplo.")
        df = generar_dataset(n_filas=n_filas, semilla=semilla)
        guardar_csv(df, ruta)
        return df
    df = leer_tabla(ruta)
    if "categoria" not in df.columns:
        raise ValueError("El dataset de entrenamiento debe incluir la columna categoria")
    return df


def _metricas_holdout(y_true, y_pred) -> dict:
    reporte = classification_report(
        y_true,
        y_pred,
        labels=CATEGORIAS,
        output_dict=True,
        zero_division=0,
    )
    return {
        "exactitud": float(accuracy_score(y_true, y_pred)),
        "f1_macro": float(f1_score(y_true, y_pred, average="macro", zero_division=0)),
        "reporte_clasificacion": reporte,
    }


def evaluar_modelos(
    df: pd.DataFrame,
    semilla: int = SEMILLA,
    test_size: float = 0.2,
    cv_folds: int = 5,
    max_features_word: int = 6000,
    max_features_char: int = 8000,
) -> dict:
    features = preparar_features(df)
    y = df["categoria"].astype(str)
    X_train, X_test, y_train, y_test = train_test_split(
        features,
        y,
        test_size=test_size,
        random_state=semilla,
        stratify=y,
    )
    cv = StratifiedKFold(n_splits=cv_folds, shuffle=True, random_state=semilla)
    resultados = {}
    predicciones = {}

    for nombre in MODELOS:
        pipe = construir_pipeline(
            nombre,
            semilla=semilla,
            max_features_word=max_features_word,
            max_features_char=max_features_char,
        )
        cv_scores = cross_val_score(pipe, X_train, y_train, cv=cv, scoring="f1_macro", n_jobs=-1)
        pipe.fit(X_train, y_train)
        y_pred = pipe.predict(X_test)
        holdout = _metricas_holdout(y_test, y_pred)
        resultados[nombre] = {
            "cv_f1_macro_media": float(np.mean(cv_scores)),
            "cv_f1_macro_desvio": float(np.std(cv_scores)),
            "cv_f1_macro_folds": [float(s) for s in cv_scores],
            **holdout,
        }
        predicciones[nombre] = y_pred
        print(
            f"{nombre:22s}  CV F1-macro={resultados[nombre]['cv_f1_macro_media']:.4f}  "
            f"test exactitud={holdout['exactitud']:.4f}  test F1-macro={holdout['f1_macro']:.4f}"
        )

    candidatos = [n for n in MODELOS if n != "dummy"]
    # El ganador es el de mayor F1-macro en el holdout; la CV desempata.
    mejor = max(candidatos, key=lambda n: (resultados[n]["f1_macro"], resultados[n]["cv_f1_macro_media"]))
    matriz = confusion_matrix(y_test, predicciones[mejor], labels=CATEGORIAS)
    return {
        "mejor_modelo": mejor,
        "n_train": int(len(X_train)),
        "n_test": int(len(X_test)),
        "y_test": y_test,
        "y_pred_mejor": predicciones[mejor],
        "matriz": matriz,
        "modelos": resultados,
        "X_train": X_train,
        "y_train": y_train,
    }


def guardar_matriz(matriz: np.ndarray, ruta: Path, titulo: str) -> None:
    fig, ax = plt.subplots(figsize=(11.5, 9.2))
    im = ax.imshow(matriz, interpolation="nearest", cmap="Blues")
    fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    ax.set_xticks(range(len(CATEGORIAS)))
    ax.set_yticks(range(len(CATEGORIAS)))
    ax.set_xticklabels(CATEGORIAS, rotation=45, ha="right")
    ax.set_yticklabels(CATEGORIAS)
    ax.set_xlabel("Categoria predicha")
    ax.set_ylabel("Categoria verdadera")
    ax.set_title(titulo)
    umbral = matriz.max() / 2 if matriz.size else 0
    for i in range(matriz.shape[0]):
        for j in range(matriz.shape[1]):
            color = "white" if matriz[i, j] > umbral else "black"
            ax.text(j, i, int(matriz[i, j]), ha="center", va="center", color=color, fontsize=8)
    fig.tight_layout()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(ruta, dpi=140)
    plt.close(fig)


def entrenar_final(
    df: pd.DataFrame,
    nombre: str,
    semilla: int,
    max_features_word: int,
    max_features_char: int,
):
    pipe = construir_pipeline(
        nombre,
        semilla=semilla,
        max_features_word=max_features_word,
        max_features_char=max_features_char,
    )
    pipe.fit(preparar_features(df), df["categoria"].astype(str))
    return pipe


def serializar_metricas(eval_info: dict, df: pd.DataFrame, semilla: int, test_size: float) -> dict:
    modelos = {}
    for nombre, info in eval_info["modelos"].items():
        modelos[nombre] = {
            "cv_f1_macro_media": round(info["cv_f1_macro_media"], 6),
            "cv_f1_macro_desvio": round(info["cv_f1_macro_desvio"], 6),
            "cv_f1_macro_folds": [round(s, 6) for s in info["cv_f1_macro_folds"]],
            "exactitud": round(info["exactitud"], 6),
            "f1_macro": round(info["f1_macro"], 6),
            "reporte_clasificacion": info["reporte_clasificacion"],
        }
    mejor = eval_info["mejor_modelo"]
    return {
        "aviso": (
            "Metricas obtenidas sobre un dataset SINTETICO de ejemplo. "
            "No representan desempeño sobre comprobantes reales."
        ),
        "semilla": semilla,
        "n_filas": int(len(df)),
        "n_train": eval_info["n_train"],
        "n_test": eval_info["n_test"],
        "test_size": test_size,
        "mejor_modelo": mejor,
        "exactitud": modelos[mejor]["exactitud"],
        "f1_macro": modelos[mejor]["f1_macro"],
        "modelos": modelos,
        "etiquetas": CATEGORIAS,
        "matriz_confusion": eval_info["matriz"].astype(int).tolist(),
        "modelo_final": (
            "El modelo guardado se reentrena con todas las filas despues de "
            "elegir el ganador por F1-macro en el conjunto de prueba."
        ),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Entrena el clasificador de gastos (datos sinteticos).")
    parser.add_argument("--datos", type=Path, default=RUTA_DATOS)
    parser.add_argument("--modelo", type=Path, default=RUTA_MODELO)
    parser.add_argument("--metricas", type=Path, default=RUTA_METRICAS)
    parser.add_argument("--matriz", type=Path, default=RUTA_MATRIZ)
    parser.add_argument("--filas", type=int, default=N_FILAS_DEFAULT)
    parser.add_argument("--semilla", type=int, default=SEMILLA)
    parser.add_argument("--test-size", type=float, default=0.2)
    parser.add_argument("--cv", type=int, default=5)
    args = parser.parse_args(argv)

    print("DATOS SINTETICOS DE EJEMPLO: no corresponden a gastos reales.")
    df = asegurar_datos(args.datos, n_filas=args.filas, semilla=args.semilla)
    print(f"Filas de entrenamiento: {len(df)}")
    eval_info = evaluar_modelos(df, semilla=args.semilla, test_size=args.test_size, cv_folds=args.cv)
    mejor = eval_info["mejor_modelo"]
    dummy_f1 = eval_info["modelos"]["dummy"]["f1_macro"]
    mejor_f1 = eval_info["modelos"][mejor]["f1_macro"]
    if mejor_f1 <= dummy_f1:
        raise SystemExit("El mejor modelo no supero al baseline dummy.")

    modelo = entrenar_final(df, mejor, args.semilla, 6000, 8000)
    args.modelo.parent.mkdir(parents=True, exist_ok=True)
    joblib.dump(modelo, args.modelo)

    metricas = serializar_metricas(eval_info, df, args.semilla, args.test_size)
    args.metricas.write_text(json.dumps(metricas, ensure_ascii=False, indent=2), encoding="utf-8")

    titulo = (
        f"Matriz de confusion – {mejor} (datos sinteticos)\n"
        f"exactitud={metricas['exactitud']:.3f}  F1-macro={metricas['f1_macro']:.3f}"
    )
    guardar_matriz(eval_info["matriz"], args.matriz, titulo)

    print()
    print(f"Mejor modelo: {mejor}")
    print(f"Exactitud test: {metricas['exactitud']:.4f}")
    print(f"F1-macro test: {metricas['f1_macro']:.4f}")
    print(classification_report(eval_info["y_test"], eval_info["y_pred_mejor"], labels=CATEGORIAS, zero_division=0))
    print(f"Modelo guardado en {args.modelo}")
    print(f"Metricas en {args.metricas}")
    print(f"Matriz de confusion en {args.matriz}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
