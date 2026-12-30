#!/usr/bin/env python3
"""Aplicación Streamlit para clasificar gastos.

Pensada para alguien de administración o contabilidad, sin conocimientos
técnicos. El modelo se entrenó con DATOS SINTETICOS DE EJEMPLO.
"""

from __future__ import annotations

import io
import sys
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from clasificar import resumen_por_categoria  # noqa: E402
from gastos_ml import (  # noqa: E402
    CATEGORIAS,
    ETIQUETA_REVISION,
    RUTA_MODELO,
    RUTA_MUESTRA,
    UMBRAL_DEFAULT,
    barra_confianza,
    cargar_modelo,
    clasificar_dataframe,
    explicar_prediccion,
    formato_ars,
    leer_tabla,
    leer_tabla_subida,
    marca_nivel,
    plantilla_csv,
    validar_tabla_gastos,
)

st.set_page_config(
    page_title="Clasificador de gastos",
    page_icon="📒",
    layout="wide",
)

CSS_OSCURO = """
<style>
.stApp { background-color: #1E2329; color: #E8E4DC; }
[data-testid="stSidebar"] { background-color: #2A313A; }
div[data-testid="stMetricValue"] { color: #E8E4DC; }
.stAlert { border-radius: 8px; }
</style>
"""

CSS_CLARO = """
<style>
.stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"],
[data-testid="stToolbar"], [data-testid="stMain"] {
  background-color: #F4F1EA !important; color: #1F2933 !important;
}
[data-testid="stSidebar"], [data-testid="stSidebarContent"] {
  background-color: #E7E2D8 !important;
}
[data-testid="stMain"] h1, [data-testid="stMain"] h2, [data-testid="stMain"] h3,
[data-testid="stMain"] p, [data-testid="stMain"] label, [data-testid="stMain"] li,
[data-testid="stSidebar"] p, [data-testid="stSidebar"] label, [data-testid="stSidebar"] span {
  color: #1F2933 !important;
}
div[data-testid="stMetricValue"], div[data-testid="stMetricLabel"] { color: #1F2933 !important; }

/* Avisos: fondo claro y texto oscuro, sin heredar el tema dark. */
div[data-testid="stAlert"],
div[data-testid="stAlert"] > div,
[data-testid="stNotification"] {
  background-color: #FFF6D8 !important;
  color: #1F2933 !important;
}
div[data-testid="stAlert"] p,
div[data-testid="stAlert"] span,
div[data-testid="stAlert"] div {
  color: #1F2933 !important;
}

[data-testid="stFileUploader"] section,
[data-testid="stFileUploaderDropzone"],
[data-testid="stFileUploader"] button,
div[data-baseweb="select"] > div,
div[data-baseweb="popover"] ul,
div[data-baseweb="input"] > div {
  background-color: #FFFFFF !important;
  color: #1F2933 !important;
}
[data-testid="stFileUploader"] button *,
[data-testid="stFileUploader"] small,
[data-testid="stFileUploader"] span,
div[data-baseweb="select"],
div[data-baseweb="select"] > div,
div[data-baseweb="select"] * {
  background-color: #FFFFFF !important;
  color: #1F2933 !important;
}
[data-testid="stCheckbox"] span[data-baseweb="checkbox"] > span,
[data-testid="stCheckbox"] div[data-baseweb="checkbox"] {
  background-color: #FFFFFF !important;
  border-color: #1F4E78 !important;
}

.stButton button, .stDownloadButton button,
[data-testid="stBaseButton-secondary"] {
  background-color: #FFFFFF !important;
  color: #1F2933 !important;
  border: 1px solid #C8C1B4 !important;
}
.stButton button[kind="primary"],
[data-testid="stBaseButton-primary"] {
  background-color: #1F4E78 !important;
  color: #FFFFFF !important;
  border-color: #1F4E78 !important;
}
.stButton button[kind="primary"] *,
[data-testid="stBaseButton-primary"] * { color: #FFFFFF !important; }

[data-testid="stExpander"] { background-color: #FFFFFF !important; }
[data-testid="stCheckbox"] label span { color: #1F2933 !important; }
.stAlert { border-radius: 8px; }
</style>
"""


@st.cache_resource
def cargar_modelo_cache():
    """Carga el modelo una sola vez por sesión del servidor."""
    if not RUTA_MODELO.is_file():
        return None
    return cargar_modelo(RUTA_MODELO)


def aplicar_tema(modo: str) -> None:
    st.markdown(CSS_CLARO if modo == "Claro" else CSS_OSCURO, unsafe_allow_html=True)


def preparar_tabla_vista(df: pd.DataFrame, umbral: float) -> pd.DataFrame:
    """Arma la tabla visible: fechas AR, montos y barras de confianza."""
    vista = df.copy()
    vista["confianza_barra"] = [barra_confianza(float(c), umbral) for c in vista["confianza"]]
    vista["aviso"] = [marca_nivel(float(c), umbral) for c in vista["confianza"]]
    vista["Revisar"] = vista["revision"].map(lambda v: "Revisar" if v == ETIQUETA_REVISION else "OK")
    if "categoria_final" not in vista.columns:
        vista["categoria_final"] = vista["categoria_predicha"]
    vista["monto_ars"] = vista["monto"].map(formato_ars)
    return vista


def excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Clasificacion")
        resumen_por_categoria(df).to_excel(writer, index=False, sheet_name="Resumen")
        pd.DataFrame(
            {
                "nota": [
                    "DATOS Y PREDICCIONES DE EJEMPLO. El modelo se entrenó con datos sintéticos.",
                    "Las categorías corregidas a mano quedan en la columna categoria_final.",
                ]
            }
        ).to_excel(writer, index=False, sheet_name="Aviso")
    return buffer.getvalue()


def grafico_resumen(resumen: pd.DataFrame, modo: str) -> alt.Chart:
    color_barra = "#8FB4D6" if modo == "Oscuro" else "#1F4E78"
    color_texto = "#E8E4DC" if modo == "Oscuro" else "#1F2933"
    color_fondo = "#1E2329" if modo == "Oscuro" else "#F4F1EA"
    return (
        alt.Chart(resumen)
        .mark_bar(color=color_barra)
        .encode(
            x=alt.X("monto_ars:Q", title="Monto ARS"),
            y=alt.Y(
                "categoria:N",
                sort="-x",
                title="",
                axis=alt.Axis(labelLimit=320, labelFontSize=13, labelColor=color_texto),
            ),
            tooltip=[
                alt.Tooltip("categoria:N", title="Categoría"),
                alt.Tooltip("cantidad:Q", title="Cantidad"),
                alt.Tooltip("monto_ars:Q", title="Monto ARS", format=",.2f"),
            ],
        )
        .properties(height=340, background=color_fondo)
        .configure_axis(labelColor=color_texto, titleColor=color_texto, gridColor="#3A4350")
        .configure_view(strokeWidth=0, fill=color_fondo)
    )


def main() -> None:
    if "tema" not in st.session_state:
        st.session_state["tema"] = "Oscuro"

    with st.sidebar:
        st.header("Apariencia")
        st.radio(
            "Tema",
            options=["Oscuro", "Claro"],
            key="tema",
            help="El modo oscuro es el predeterminado para cuidar la vista.",
        )
        st.caption("El modo oscuro usa gris oscuro, no negro puro.")
    tema = st.session_state["tema"]

    aplicar_tema(tema)

    st.title("Clasificador de gastos")
    st.caption("Propone una categoría contable para cada comprobante y marca lo que conviene revisar.")
    st.warning(
        "Los datos de entrenamiento son **sintéticos de ejemplo**. "
        "No son comprobantes reales ni de ARCA. Usá el resultado como ayuda, no como asiento definitivo."
    )

    modelo = cargar_modelo_cache()
    if modelo is None:
        st.error("No está el modelo entrenado. En la carpeta del proyecto ejecutá: `python3 entrenar.py`.")
        st.stop()

    with st.expander("Cómo funciona", expanded=False):
        st.markdown(
            """
1. Lee el proveedor, la descripción, el tipo de comprobante y el monto.
2. Compara esas palabras con ejemplos que ya vio al entrenarse.
3. Elige la categoría más probable y calcula una confianza, de 0 a 100 %.
4. Si la confianza queda por debajo del umbral, marca la fila como **Revisar**.
5. Muestra qué palabras o datos empujaron esa decisión, para que puedas corregirla.
            """
        )

    st.subheader("1. Cargar gastos")
    col_a, col_b, col_c = st.columns([2, 1, 1])
    with col_a:
        archivo = st.file_uploader(
            "Subí un CSV o Excel con columnas: fecha, proveedor, descripcion, tipo_comprobante, monto",
            type=["csv", "xlsx", "xls"],
        )
    with col_b:
        st.download_button(
            "Descargar plantilla CSV",
            data=plantilla_csv().encode("utf-8-sig"),
            file_name="plantilla_gastos.csv",
            mime="text/csv",
            width="stretch",
        )
        st.download_button(
            "Descargar archivo de ejemplo",
            data=RUTA_MUESTRA.read_bytes(),
            file_name="gastos_a_clasificar_EJEMPLO.csv",
            mime="text/csv",
            width="stretch",
        )
    with col_c:
        usar_ejemplo = st.button("Probar con el archivo de ejemplo", type="primary", width="stretch")

    umbral_pct = st.slider(
        "Umbral de confianza",
        min_value=30,
        max_value=90,
        value=int(UMBRAL_DEFAULT * 100),
        step=5,
        help="Si el modelo está menos seguro que este porcentaje, la fila se marca para revisar.",
    )
    st.caption(
        f"Si la confianza es menor a **{umbral_pct} %**, la fila queda marcada como **Revisar**. "
        "Barras verdes = confianza alta, ámbar = media, rojas = baja. "
        "Un umbral más alto marca más filas (más prudente). Uno más bajo marca menos."
    )
    umbral = umbral_pct / 100.0

    df_entrada = None
    origen = None
    if usar_ejemplo:
        df_entrada = leer_tabla(RUTA_MUESTRA)
        origen = "archivo de ejemplo"
        st.session_state["origen"] = origen
        st.session_state["df_entrada"] = df_entrada
    elif archivo is not None:
        try:
            df_entrada = leer_tabla_subida(archivo, archivo.name)
            origen = archivo.name
            st.session_state["origen"] = origen
            st.session_state["df_entrada"] = df_entrada
        except ValueError as exc:
            st.error(str(exc))
            st.stop()
    elif "df_entrada" in st.session_state:
        df_entrada = st.session_state["df_entrada"]
        origen = st.session_state.get("origen")

    if df_entrada is None:
        st.info("Subí un archivo o tocá **Probar con el archivo de ejemplo** para ver el resultado.")
        st.stop()

    errores = validar_tabla_gastos(df_entrada)
    if errores:
        for msg in errores:
            st.error(msg)
        st.stop()

    st.success(f"Archivo listo: {origen} · {len(df_entrada)} filas.")

    clasificado = clasificar_dataframe(df_entrada, modelo, umbral=umbral)
    vista = preparar_tabla_vista(clasificado, umbral)

    prev = st.session_state.get("tabla_editada")
    if prev is not None and len(prev) == len(vista) and "categoria_final" in prev.columns:
        vista["categoria_final"] = prev["categoria_final"].values

    st.subheader("2. Resultados")
    filtro_cat = st.multiselect(
        "Filtrar por categoría",
        options=CATEGORIAS,
        default=[],
        placeholder="Todas las categorías",
    )
    solo_revisar = st.checkbox("Solo los que hay que revisar")

    filtrada = vista.copy()
    if filtro_cat:
        filtrada = filtrada[filtrada["categoria_final"].isin(filtro_cat)]
    if solo_revisar:
        filtrada = filtrada[filtrada["Revisar"] == "Revisar"]

    n_revisar = int((vista["Revisar"] == "Revisar").sum())
    m1, m2, m3 = st.columns(3)
    m1.metric("Comprobantes", len(vista))
    m2.metric("Para revisar", n_revisar)
    m3.metric("Umbral", f"{umbral_pct} %")

    editada = st.data_editor(
        filtrada[
            [
                "fecha",
                "proveedor",
                "descripcion",
                "tipo_comprobante",
                "monto_ars",
                "categoria_predicha",
                "confianza_barra",
                "aviso",
                "Revisar",
                "categoria_final",
            ]
        ],
        hide_index=True,
        width="stretch",
        height=680,
        disabled=[
            "fecha",
            "proveedor",
            "descripcion",
            "tipo_comprobante",
            "monto_ars",
            "categoria_predicha",
            "confianza_barra",
            "aviso",
            "Revisar",
        ],
        column_config={
            "confianza_barra": st.column_config.TextColumn("Confianza", width="medium"),
            "aviso": st.column_config.TextColumn("Nivel", width="small"),
            "categoria_final": st.column_config.SelectboxColumn(
                "Categoría final",
                options=CATEGORIAS,
                required=True,
            ),
            "categoria_predicha": "Categoría sugerida",
            "monto_ars": "Monto",
            "tipo_comprobante": "Comprobante",
            "fecha": "Fecha",
        },
        key=f"editor_{solo_revisar}_{'|'.join(filtro_cat)}",
    )

    if not editada.empty:
        vista.loc[editada.index, "categoria_final"] = editada["categoria_final"].values
    st.session_state["tabla_editada"] = vista

    st.caption(
        "🟢 / barras verdes: confianza alta · 🟡 / ámbar: media · 🔴 / rojas: baja. "
        "Las fechas se muestran como DD/MM/AAAA. Podés corregir la categoría final."
    )

    st.subheader("3. Por qué sugirió esa categoría")
    if vista.empty:
        st.info("No hay filas para explicar.")
    else:
        opciones = [
            f"{i + 1}. {row.proveedor} · {str(row.descripcion)[:48]}"
            for i, row in vista.reset_index(drop=True).iterrows()
        ]
        elegido = st.selectbox("Elegí un comprobante", opciones)
        idx = opciones.index(elegido)
        fila = df_entrada.iloc[[idx]]
        try:
            explicacion = explicar_prediccion(modelo, fila, top_n=5)
            st.write(
                f"El modelo sugirió **{explicacion['categoria']}** "
                f"con **{explicacion['confianza'] * 100:.0f} %** de confianza."
            )
            for pista in explicacion["pistas"]:
                st.write(f"- {pista['texto']}")
        except ValueError as exc:
            st.warning(str(exc))

    st.subheader("4. Resumen")
    resumen = resumen_por_categoria(vista)
    st.dataframe(
        resumen.assign(monto_ars=resumen["monto_ars"].map(formato_ars)),
        hide_index=True,
        width="stretch",
    )
    st.altair_chart(grafico_resumen(resumen, tema), width="stretch")
    st.caption("Suma de montos en ARS por categoría final.")

    st.subheader("5. Descargar")
    salida = vista.drop(columns=["confianza_barra", "aviso", "monto_ars"], errors="ignore")
    csv_bytes = salida.to_csv(index=False, sep=";").encode("utf-8-sig")
    d1, d2 = st.columns(2)
    d1.download_button(
        "Descargar Excel",
        data=excel_bytes(salida),
        file_name="gastos_clasificados.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
    d2.download_button(
        "Descargar CSV",
        data=csv_bytes,
        file_name="gastos_clasificados.csv",
        mime="text/csv",
        width="stretch",
    )


if __name__ == "__main__":
    main()
