#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Control de Monotributo y alertas de recategorización
====================================================
Portafolio de Gabriel Juarez - Asistente Contable / Administrativo-Contable

Qué hace:
  1. Lee datos_entrada/facturacion_clientes.csv (facturación mensual por cliente)
     y datos_entrada/topes_monotributo_EJEMPLO.csv (topes por categoría).
  2. Carga ambos en una base SQLite local (control_monotributo.db).
  3. Con consultas SQL calcula, para cada cliente, la facturación acumulada de los
     últimos 12 meses (ventana móvil que termina en el último período cargado) y el
     porcentaje utilizado del tope de su categoría.
  4. Asigna un semáforo:
       OK                     hasta 80 %
       Atención (>80%)        más de 80 % y hasta 95 %
       Recategorizar (>95%)   más de 95 % y hasta 100 %
       Riesgo Exclusión (>100%) más de 100 %
  5. Exporta Reporte_Control_Monotributo.xlsx con formato condicional, resumen
     ejecutivo (fórmulas COUNTIF) y la evolución mensual por cliente.

Uso:
  python3 control_monotributo.py

Todos los datos y topes son de ejemplo.
"""
from __future__ import annotations

import argparse
import re
import sqlite3
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
AUTOR = "Gabriel Juarez"
NOTA_TOPES = "Topes de referencia de ejemplo — actualizables según tabla vigente ARCA"

AZUL = "1F4E78"
AZUL_CLARO = "D9E1F2"
FMT_ARS = '"$" #,##0.00;[Red]-"$" #,##0.00'
BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)

ESTADOS = {
    "OK": ("C6EFCE", "006100"),
    "Atención (>80%)": ("FFEB9C", "9C5700"),
    "Recategorizar (>95%)": ("FCD5B4", "974706"),
    "Riesgo Exclusión (>100%)": ("FFC7CE", "9C0006"),
}


def parse_monto(valor) -> float:
    """Convierte montos en formato argentino o anglosajón a float.

    Reglas:
      - Si aparecen '.' y ',', el último separador es el decimal
        (1.250.000,50 y 1,250,000.50 → 1250000.50).
      - Varios separadores iguales se toman como miles (1.250.000 → 1250000).
      - Un único '.' o ',' seguido de exactamente 3 dígitos y sin otro
        separador se toma como miles (1.250 → 1250); en cualquier otro
        caso el separador único es decimal (12,50 / 12.50 / 1250000.00).
      - Acepta '$', espacios (también no separables), signo '-' y
        negativos contables entre paréntesis: (1.500,00) → -1500.
    """
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return 0.0
    original = valor
    s = str(valor).strip().replace("$", "").replace(" ", "").replace("\u00a0", "")
    if s == "" or s.lower() == "nan":
        return 0.0
    negativo = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = s.strip("-()").strip()
    if s == "":
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        partes = s.split(",")
        if len(partes) > 2 or (len(partes) == 2 and len(partes[1]) == 3):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif "." in s:
        partes = s.split(".")
        if len(partes) > 2 or (len(partes) == 2 and len(partes[1]) == 3):
            s = s.replace(".", "")
    try:
        n = float(s)
    except ValueError:
        raise ValueError(f"Monto no reconocido: {original!r}") from None
    return -n if negativo else n


def normalizar_cuit(valor) -> str:
    d = re.sub(r"\D", "", str(valor))
    return f"{d[:2]}-{d[2:10]}-{d[10]}" if len(d) == 11 else str(valor).strip()


def normalizar_periodo(valor) -> str:
    s = str(valor).strip()
    for fmt in ("%Y-%m", "%m/%Y", "%Y/%m", "%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m")
        except ValueError:
            continue
    raise ValueError(f"Período no reconocido: {valor!r}")


def cargar_sqlite(fact_csv: Path, topes_csv: Path, db_path: Path) -> sqlite3.Connection:
    fact = pd.read_csv(fact_csv, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    topes = pd.read_csv(topes_csv, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    fact.columns = [c.strip().lower() for c in fact.columns]
    topes.columns = [c.strip().lower() for c in topes.columns]

    fact["cuit"] = fact["cuit"].map(normalizar_cuit)
    fact["cliente"] = fact["cliente"].map(lambda x: re.sub(r"\s+", " ", str(x)).strip())
    fact["categoria"] = fact["categoria"].str.strip().str.upper()
    fact["periodo"] = fact["periodo"].map(normalizar_periodo)
    fact["facturacion"] = fact["facturacion"].map(parse_monto)
    topes["categoria"] = topes["categoria"].str.strip().str.upper()
    topes["tope"] = topes["tope_ingresos_brutos_anuales"].map(parse_monto)

    if db_path.exists():
        db_path.unlink()
    con = sqlite3.connect(db_path)
    con.executescript(
        """
        CREATE TABLE clientes (
            cuit TEXT PRIMARY KEY,
            nombre TEXT NOT NULL,
            categoria TEXT NOT NULL
        );
        CREATE TABLE facturacion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cuit TEXT NOT NULL REFERENCES clientes(cuit),
            periodo TEXT NOT NULL,          -- formato YYYY-MM
            facturacion REAL NOT NULL,
            UNIQUE (cuit, periodo)
        );
        CREATE TABLE topes (
            categoria TEXT PRIMARY KEY,
            tope_anual REAL NOT NULL,
            nota TEXT
        );
        """
    )
    clientes = fact[["cuit", "cliente", "categoria"]].drop_duplicates("cuit")
    clientes.rename(columns={"cliente": "nombre"}).to_sql("clientes", con, if_exists="append", index=False)
    fact[["cuit", "periodo", "facturacion"]].to_sql("facturacion", con, if_exists="append", index=False)
    topes[["categoria", "tope", "nota"]].rename(columns={"tope": "tope_anual"}).to_sql(
        "topes", con, if_exists="append", index=False)
    con.commit()
    return con


SQL_CONTROL = """
WITH ventana AS (
    SELECT MAX(periodo) AS hasta,
           strftime('%Y-%m', date(MAX(periodo) || '-01', '-11 months')) AS desde
    FROM facturacion
),
acumulado AS (
    SELECT f.cuit,
           ROUND(SUM(f.facturacion), 2) AS acumulado_12m,
           COUNT(*) AS meses_con_datos
    FROM facturacion f, ventana v
    WHERE f.periodo BETWEEN v.desde AND v.hasta
    GROUP BY f.cuit
)
SELECT c.cuit,
       c.nombre                                   AS cliente,
       c.categoria,
       t.tope_anual                               AS tope,
       COALESCE(a.acumulado_12m, 0)               AS acumulado_12m,
       COALESCE(a.meses_con_datos, 0)             AS meses_con_datos,
       ROUND(COALESCE(a.acumulado_12m, 0) / t.tope_anual, 4) AS pct_tope,
       ROUND(t.tope_anual - COALESCE(a.acumulado_12m, 0), 2) AS margen_disponible,
       CASE
           WHEN COALESCE(a.acumulado_12m, 0) / t.tope_anual > 1.00 THEN 'Riesgo Exclusión (>100%)'
           WHEN COALESCE(a.acumulado_12m, 0) / t.tope_anual > 0.95 THEN 'Recategorizar (>95%)'
           WHEN COALESCE(a.acumulado_12m, 0) / t.tope_anual > 0.80 THEN 'Atención (>80%)'
           ELSE 'OK'
       END                                        AS estado,
       (SELECT desde FROM ventana)                AS desde,
       (SELECT hasta FROM ventana)                AS hasta
FROM clientes c
JOIN topes t ON t.categoria = c.categoria
LEFT JOIN acumulado a ON a.cuit = c.cuit
ORDER BY pct_tope DESC;
"""

SQL_MENSUAL = """
WITH ventana AS (
    SELECT MAX(periodo) AS hasta,
           strftime('%Y-%m', date(MAX(periodo) || '-01', '-11 months')) AS desde
    FROM facturacion
)
SELECT c.cuit, c.nombre AS cliente, f.periodo, f.facturacion
FROM facturacion f
JOIN clientes c ON c.cuit = f.cuit, ventana v
WHERE f.periodo BETWEEN v.desde AND v.hasta
ORDER BY c.nombre, f.periodo;
"""

SQL_RESUMEN = """
SELECT estado, COUNT(*) AS clientes
FROM (SELECT CASE
           WHEN COALESCE(a.total, 0) / t.tope_anual > 1.00 THEN 'Riesgo Exclusión (>100%)'
           WHEN COALESCE(a.total, 0) / t.tope_anual > 0.95 THEN 'Recategorizar (>95%)'
           WHEN COALESCE(a.total, 0) / t.tope_anual > 0.80 THEN 'Atención (>80%)'
           ELSE 'OK' END AS estado
      FROM clientes c
      JOIN topes t ON t.categoria = c.categoria
      LEFT JOIN (SELECT cuit, SUM(facturacion) AS total
                 FROM facturacion
                 WHERE periodo BETWEEN (SELECT strftime('%Y-%m', date(MAX(periodo) || '-01', '-11 months')) FROM facturacion)
                                   AND (SELECT MAX(periodo) FROM facturacion)
                 GROUP BY cuit) a ON a.cuit = c.cuit)
GROUP BY estado;
"""


# ------------------------------------------------------------------ excel
def encabezado(ws, fila, titulos):
    for j, t in enumerate(titulos):
        c = ws.cell(row=fila, column=1 + j, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDE
    ws.row_dimensions[fila].height = 32


def titulo(ws, texto, subtitulo):
    ws["A1"] = texto
    ws["A1"].font = Font(bold=True, size=16, color=AZUL)
    ws["A2"] = subtitulo
    ws["A2"].font = Font(italic=True, size=10, color="595959")
    ws.sheet_view.showGridLines = False


def ajustar_anchos(ws, min_w=10, max_w=50, desde_fila=3):
    for col in ws.columns:
        letra = get_column_letter(col[0].column)
        largo = 0
        for c in col:
            if c.row < desde_fila or c.value is None:
                continue
            if isinstance(c.value, str) and c.value.startswith("="):
                largo = max(largo, 15)
            elif isinstance(c.value, (int, float)):
                largo = max(largo, 16)
            else:
                largo = max(largo, len(str(c.value)))
        ws.column_dimensions[letra].width = max(min_w, min(max_w, largo + 3))


def periodo_legible(p: str) -> str:
    return f"{p[5:7]}/{p[:4]}"


def exportar(control: pd.DataFrame, mensual: pd.DataFrame, topes: pd.DataFrame, salida: Path):
    wb = Workbook()
    ws_r = wb.active
    ws_r.title = "Resumen Ejecutivo"
    ws_c = wb.create_sheet("Control por cliente")
    ws_m = wb.create_sheet("Facturación mensual")
    ws_t = wb.create_sheet("Topes de referencia")

    desde, hasta = control["desde"].iloc[0], control["hasta"].iloc[0]
    ventana_txt = f"Ventana de 12 meses: {periodo_legible(desde)} a {periodo_legible(hasta)}"

    # ---------------- Control por cliente
    titulo(ws_c, "Control de Monotributo por cliente",
           f"{ventana_txt} · Datos ficticios · % del tope y semáforo calculados con fórmulas de Excel")
    cols = ["CUIT", "Cliente", "Categoría", "Tope anual de la categoría", "Facturación acumulada 12 meses",
            "% del tope utilizado", "Margen hasta el tope", "Semáforo", "Meses con datos"]
    encabezado(ws_c, 4, cols)
    n = len(control)
    for i, r in control.iterrows():
        f = 5 + i
        valores = [r["cuit"], r["cliente"], r["categoria"], float(r["tope"]), float(r["acumulado_12m"]),
                   f"=E{f}/D{f}", f"=D{f}-E{f}",
                   f'=IF(F{f}>1,"Riesgo Exclusión (>100%)",IF(F{f}>0.95,"Recategorizar (>95%)",IF(F{f}>0.8,"Atención (>80%)","OK")))',
                   int(r["meses_con_datos"])]
        for j, v in enumerate(valores):
            c = ws_c.cell(row=f, column=j + 1, value=v)
            c.border = BORDE
        for j in (4, 5, 7):
            ws_c.cell(row=f, column=j).number_format = FMT_ARS
        ws_c.cell(row=f, column=6).number_format = "0.0%"
        for j in (1, 3, 9):
            ws_c.cell(row=f, column=j).alignment = Alignment(horizontal="center")
        ws_c.cell(row=f, column=8).alignment = Alignment(horizontal="center")
    ult = 4 + n
    ft = ult + 1
    ws_c.cell(row=ft, column=2, value="TOTAL").font = Font(bold=True)
    for j in (5, 7):
        L = get_column_letter(j)
        c = ws_c.cell(row=ft, column=j, value=f"=SUM({L}5:{L}{ult})")
        c.number_format = FMT_ARS
        c.font = Font(bold=True)
    for j in range(1, 10):
        ws_c.cell(row=ft, column=j).fill = PatternFill("solid", fgColor=AZUL_CLARO)

    # formato condicional del semáforo y de la barra de porcentaje
    for estado, (fondo, fuente) in ESTADOS.items():
        ws_c.conditional_formatting.add(
            f"H5:H{ult}",
            CellIsRule(operator="equal", formula=[f'"{estado}"'],
                       fill=PatternFill("solid", fgColor=fondo, bgColor=fondo),
                       font=Font(color=fuente, bold=True)))
    from openpyxl.formatting.rule import DataBarRule
    ws_c.conditional_formatting.add(
        f"F5:F{ult}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1.1,
                    color="5B9BD5", showValue=True, minLength=None, maxLength=None))
    ws_c.freeze_panes = "C5"
    ws_c.auto_filter.ref = f"A4:I{ult}"
    ajustar_anchos(ws_c)
    ws_c.column_dimensions["D"].width = 22
    ws_c.column_dimensions["E"].width = 24
    ws_c.column_dimensions["H"].width = 27

    # ---------------- Facturación mensual (matriz cliente x mes)
    titulo(ws_m, "Facturación mensual por cliente",
           f"{ventana_txt} · Datos ficticios · El acumulado se calcula con fórmula SUM")
    periodos = sorted(mensual["periodo"].unique())
    piv = mensual.pivot_table(index=["cuit", "cliente"], columns="periodo", values="facturacion", aggfunc="sum").fillna(0)
    orden = control[["cuit", "cliente"]].apply(tuple, axis=1).tolist()
    piv = piv.reindex(orden)
    heads = ["CUIT", "Cliente"] + [periodo_legible(p) for p in periodos] + ["Acumulado 12 meses"]
    encabezado(ws_m, 4, heads)
    col_acum = 3 + len(periodos)
    for i, ((cuit, cliente), fila) in enumerate(piv.iterrows()):
        f = 5 + i
        ws_m.cell(row=f, column=1, value=cuit).alignment = Alignment(horizontal="center")
        ws_m.cell(row=f, column=2, value=cliente)
        for k, p in enumerate(periodos):
            c = ws_m.cell(row=f, column=3 + k, value=round(float(fila[p]), 2))
            c.number_format = '$#,##0'
        c = ws_m.cell(row=f, column=col_acum,
                      value=f"=SUM(C{f}:{get_column_letter(col_acum - 1)}{f})")
        c.number_format = FMT_ARS
        c.font = Font(bold=True)
        for j in range(1, col_acum + 1):
            ws_m.cell(row=f, column=j).border = BORDE
    ws_m.freeze_panes = "C5"
    ajustar_anchos(ws_m)
    for k in range(len(periodos)):
        ws_m.column_dimensions[get_column_letter(3 + k)].width = 14
    ws_m.column_dimensions[get_column_letter(col_acum)].width = 22

    # ---------------- Topes
    titulo(ws_t, "Topes de referencia por categoría", NOTA_TOPES)
    encabezado(ws_t, 4, ["Categoría", "Tope de ingresos brutos anuales", "Nota"])
    for i, r in topes.iterrows():
        f = 5 + i
        ws_t.cell(row=f, column=1, value=r["categoria"]).alignment = Alignment(horizontal="center")
        ws_t.cell(row=f, column=2, value=float(r["tope_anual"])).number_format = FMT_ARS
        ws_t.cell(row=f, column=3, value=r["nota"])
        for j in range(1, 4):
            ws_t.cell(row=f, column=j).border = BORDE
    ajustar_anchos(ws_t)
    ws_t.column_dimensions["B"].width = 30

    # ---------------- Resumen ejecutivo
    titulo(ws_r, "Control de Monotributo – Resumen ejecutivo",
           f"Portafolio de {AUTOR} · {ventana_txt} · Datos ficticios · Generado el {datetime.now():%d/%m/%Y %H:%M}")
    ws_r["A3"] = NOTA_TOPES
    ws_r["A3"].font = Font(bold=True, italic=True, size=10, color="C00000")
    C = "'Control por cliente'!"
    rng_estado = f"{C}$H$5:$H${ult}"
    encabezado(ws_r, 5, ["Semáforo", "Clientes", "% de la cartera", "Criterio"])
    criterios = {
        "OK": "Hasta 80 % del tope",
        "Atención (>80%)": "Más de 80 % y hasta 95 %: seguir de cerca",
        "Recategorizar (>95%)": "Más de 95 % y hasta 100 %: preparar recategorización",
        "Riesgo Exclusión (>100%)": "Superó el tope: evaluar exclusión del régimen",
    }
    orden_estados = list(ESTADOS)
    for i, est in enumerate(orden_estados):
        f = 6 + i
        c = ws_r.cell(row=f, column=1, value=est)
        fondo, fuente = ESTADOS[est]
        c.fill = PatternFill("solid", fgColor=fondo)
        c.font = Font(bold=True, color=fuente)
        ws_r.cell(row=f, column=2, value=f'=COUNTIF({rng_estado},A{f})').alignment = Alignment(horizontal="center")
        ws_r.cell(row=f, column=3, value=f"=IF($B$10=0,0,B{f}/$B$10)").number_format = "0.0%"
        ws_r.cell(row=f, column=4, value=criterios[est])
        for j in range(1, 5):
            ws_r.cell(row=f, column=j).border = BORDE
    ws_r.cell(row=10, column=1, value="Total de clientes").font = Font(bold=True)
    ws_r.cell(row=10, column=2, value="=SUM(B6:B9)").font = Font(bold=True)
    ws_r.cell(row=10, column=2).alignment = Alignment(horizontal="center")
    ws_r.cell(row=10, column=3, value="=SUM(C6:C9)").number_format = "0.0%"
    for j in range(1, 5):
        ws_r.cell(row=10, column=j).border = BORDE
        ws_r.cell(row=10, column=j).fill = PatternFill("solid", fgColor=AZUL_CLARO)

    ws_r.cell(row=12, column=1, value="Alertas disparadas (clientes fuera de OK)").font = Font(bold=True)
    c = ws_r.cell(row=12, column=2, value=f'=COUNTIF({rng_estado},"<>OK")')
    c.font = Font(bold=True)
    c.alignment = Alignment(horizontal="center")
    ws_r.cell(row=13, column=1, value="Facturación acumulada 12 meses (todos los clientes)")
    ws_r.cell(row=13, column=2, value=f"={C}E{ft}").number_format = FMT_ARS
    for rr in (12, 13):
        for j in (1, 2):
            ws_r.cell(row=rr, column=j).border = BORDE

    ws_r.cell(row=15, column=1, value="Clientes con alerta").font = Font(bold=True, size=12, color=AZUL)
    heads = ["Cliente", "Categoría", "% del tope utilizado", "Semáforo"]
    encabezado(ws_r, 16, heads)
    alertas = control[control["estado"] != "OK"]
    fila_por_cuit = {r["cuit"]: 5 + i for i, r in control.iterrows()}
    f = 17
    for _, r in alertas.iterrows():
        src = fila_por_cuit[r["cuit"]]
        ws_r.cell(row=f, column=1, value=f"={C}B{src}")
        ws_r.cell(row=f, column=2, value=f"={C}C{src}").alignment = Alignment(horizontal="center")
        ws_r.cell(row=f, column=3, value=f"={C}F{src}").number_format = "0.0%"
        ws_r.cell(row=f, column=4, value=f"={C}H{src}").alignment = Alignment(horizontal="center")
        for j in range(1, 5):
            ws_r.cell(row=f, column=j).border = BORDE
        f += 1
    ult_alertas = f - 1
    if len(alertas):
        for estado, (fondo, fuente) in ESTADOS.items():
            ws_r.conditional_formatting.add(
                f"D17:D{ult_alertas}",
                FormulaRule(formula=[f'$D17="{estado}"'],
                            fill=PatternFill("solid", fgColor=fondo, bgColor=fondo),
                            font=Font(color=fuente, bold=True)))

    chart = BarChart()
    chart.type = "col"
    chart.title = "Clientes por semáforo"
    chart.y_axis.title = "Clientes"
    chart.legend = None
    data = Reference(ws_r, min_col=2, min_row=5, max_row=9)
    cats = Reference(ws_r, min_col=1, min_row=6, max_row=9)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 7
    chart.width = 14
    ws_r.add_chart(chart, f"A{ult_alertas + 3}")

    ajustar_anchos(ws_r, desde_fila=5)
    ws_r.column_dimensions["A"].width = 50
    ws_r.column_dimensions["D"].width = 52

    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = f"{AUTOR} · Portafolio Asistente Contable · Datos de ejemplo"
    ws_r.page_setup.fitToHeight = 1
    wb.properties.creator = AUTOR
    wb.properties.title = "Reporte de control de Monotributo"
    wb.save(salida)


def main():
    ap = argparse.ArgumentParser(description="Control de Monotributo: acumulado 12 meses, % del tope y semáforo.")
    ap.add_argument("--facturacion", default=str(BASE_DIR / "datos_entrada" / "facturacion_clientes.csv"))
    ap.add_argument("--topes", default=str(BASE_DIR / "datos_entrada" / "topes_monotributo_EJEMPLO.csv"))
    ap.add_argument("--db", default=str(BASE_DIR / "control_monotributo.db"))
    ap.add_argument("--salida", default=str(BASE_DIR / "Reporte_Control_Monotributo.xlsx"))
    args = ap.parse_args()

    con = cargar_sqlite(Path(args.facturacion), Path(args.topes), Path(args.db))
    control = pd.read_sql_query(SQL_CONTROL, con)
    mensual = pd.read_sql_query(SQL_MENSUAL, con)
    topes = pd.read_sql_query("SELECT categoria, tope_anual, nota FROM topes ORDER BY categoria", con)
    resumen_sql = pd.read_sql_query(SQL_RESUMEN, con)
    n_fact = con.execute("SELECT COUNT(*) FROM facturacion").fetchone()[0]
    con.close()

    salida = Path(args.salida)
    exportar(control, mensual, topes, salida)

    print("=== Control de Monotributo ===")
    print(f"Registros de facturación cargados en SQLite: {n_fact}")
    print(f"Clientes: {len(control)} | Ventana: {control['desde'].iloc[0]} a {control['hasta'].iloc[0]}")
    for _, r in control.iterrows():
        print(f"  {r['cliente']:<32} cat {r['categoria']}  acum {r['acumulado_12m']:>15,.2f}  "
              f"tope {r['tope']:>14,.2f}  {r['pct_tope'] * 100:6.1f}%  {r['estado']}")
    conteo = control["estado"].value_counts()
    for est in ESTADOS:
        print(f"{est:<28}: {int(conteo.get(est, 0))}")
    print(f"Alertas disparadas (no OK)  : {int((control['estado'] != 'OK').sum())}")
    print("Resumen SQL:", dict(zip(resumen_sql["estado"], resumen_sql["clientes"])))
    print(f"Base SQLite                 : {args.db}")
    print(f"Reporte generado            : {salida}")


if __name__ == "__main__":
    main()
