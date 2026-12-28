#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Conciliador automático de extracto bancario vs. libro banco interno
==================================================================
Portafolio de Gabriel Juarez - Asistente Contable / Administrativo-Contable

Qué hace:
  1. Lee datos_entrada/extracto_banco.csv y datos_entrada/libro_banco_interno.csv.
  2. Normaliza fechas y montos y calcula un importe con signo (+ ingreso / - egreso).
  3. Cruza los movimientos en tres pasadas:
       a) misma referencia + mismo importe  -> Conciliado (exacto)
       b) misma referencia + importe distinto -> Diferencia de importe
       c) mismo importe + fecha cercana (<= 5 días) -> Conciliado (por importe y fecha)
  4. Lo que queda sin cruzar se separa en:
       - Pendiente en banco (está en el extracto, falta registrar en el libro):
         comisiones, impuestos, etc.
       - Pendiente en libro (está en el libro, todavía no impactó en el banco):
         depósitos en tránsito, cheques emitidos no cobrados.
  5. Arma la conciliación bancaria clásica y verifica que ambos lados lleguen
     al mismo saldo conciliado.
  6. Exporta Reporte_Conciliacion_Automatica.xlsx.

Uso:
  python3 conciliar_banco.py

Todos los datos de ejemplo son ficticios.
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
AUTOR = "Gabriel Juarez"
TOLERANCIA_DIAS = 5

AZUL = "1F4E78"
AZUL_CLARO = "D9E1F2"
VERDE = "E2EFDA"
AMARILLO = "FFF2CC"
NARANJA = "FCE4D6"
ROJO = "F8CBAD"
FMT_ARS = '"$" #,##0.00;[Red]-"$" #,##0.00'
FMT_FECHA = "DD/MM/YYYY"
BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


# ------------------------------------------------------------------ utilidades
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


def parse_fecha(valor):
    s = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Fecha no reconocida: {valor!r}")


def leer(path: Path, col_ingreso: str, col_egreso: str, origen: str):
    df = pd.read_csv(path, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    df.columns = [c.strip().lower() for c in df.columns]
    df["fecha"] = df["fecha"].map(parse_fecha)
    df["referencia"] = df["referencia"].fillna("").map(lambda x: re.sub(r"\s+", "", str(x)).upper())
    df["descripcion"] = df["descripcion"].fillna("").map(lambda x: re.sub(r"\s+", " ", str(x)).strip())
    df["ingreso"] = df[col_ingreso].map(parse_monto)
    df["egreso"] = df[col_egreso].map(parse_monto)
    df["importe"] = (df["ingreso"] - df["egreso"]).round(2)
    df["origen"] = origen
    df["fila"] = range(2, len(df) + 2)
    es_saldo = df["referencia"].eq("SI") | df["descripcion"].str.upper().str.contains("SALDO")
    saldo_inicial = float(df.loc[es_saldo, "importe"].sum())
    movs = df.loc[~es_saldo, ["fila", "fecha", "referencia", "descripcion", "importe"]].reset_index(drop=True)
    movs["id"] = [f"{origen[0]}{i + 1:03d}" for i in range(len(movs))]
    return saldo_inicial, movs


# ------------------------------------------------------------------ cruce
def conciliar(banco: pd.DataFrame, libro: pd.DataFrame):
    b_libres = set(banco.index)
    l_libres = set(libro.index)
    conciliados, diferencias = [], []

    # a) referencia + importe exacto
    for ib in list(banco.index):
        ref = banco.at[ib, "referencia"]
        if not ref:
            continue
        for il in list(l_libres):
            if libro.at[il, "referencia"] == ref and abs(libro.at[il, "importe"] - banco.at[ib, "importe"]) < 0.005:
                conciliados.append((ib, il, "Exacto (referencia + importe)"))
                b_libres.discard(ib)
                l_libres.discard(il)
                break

    # b) misma referencia, importe distinto
    for ib in list(b_libres):
        ref = banco.at[ib, "referencia"]
        if not ref:
            continue
        for il in list(l_libres):
            if libro.at[il, "referencia"] == ref:
                diferencias.append((ib, il))
                b_libres.discard(ib)
                l_libres.discard(il)
                break

    # c) mismo importe y fecha cercana (para movimientos sin referencia común)
    for ib in list(b_libres):
        candidatos = [il for il in l_libres
                      if abs(libro.at[il, "importe"] - banco.at[ib, "importe"]) < 0.005
                      and abs((libro.at[il, "fecha"] - banco.at[ib, "fecha"]).days) <= TOLERANCIA_DIAS]
        if candidatos:
            il = min(candidatos, key=lambda x: abs((libro.at[x, "fecha"] - banco.at[ib, "fecha"]).days))
            conciliados.append((ib, il, "Por importe y fecha"))
            b_libres.discard(ib)
            l_libres.discard(il)

    return conciliados, diferencias, sorted(b_libres), sorted(l_libres)


def clasificar_pendiente_libro(desc: str, importe: float) -> str:
    d = desc.lower()
    if "tránsito" in d or "transito" in d or ("depósito" in d and importe > 0):
        return "Depósito en tránsito"
    if "cheque" in d and importe < 0:
        return "Cheque emitido no cobrado"
    return "Registrado en libro, no en banco"


def clasificar_pendiente_banco(desc: str) -> str:
    d = desc.lower()
    if "comisi" in d:
        return "Comisión bancaria no registrada"
    if "impuesto" in d or "ley 25413" in d or "sellado" in d:
        return "Impuesto / débito bancario no registrado"
    return "Movimiento del banco no registrado en libro"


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


def ajustar_anchos(ws, min_w=10, max_w=55, desde_fila=3):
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
            elif hasattr(c.value, "year"):
                largo = max(largo, 11)
            else:
                largo = max(largo, len(str(c.value)))
        ws.column_dimensions[letra].width = max(min_w, min(max_w, largo + 3))


def escribir_tabla(ws, fila_h, columnas, filas, formatos, color=None):
    encabezado(ws, fila_h, columnas)
    for i, fila in enumerate(filas):
        f = fila_h + 1 + i
        for j, nombre in enumerate(columnas):
            v = fila.get(nombre)
            c = ws.cell(row=f, column=j + 1, value=v)
            c.border = BORDE
            if color:
                c.fill = PatternFill("solid", fgColor=color)
            fmt = formatos.get(nombre)
            if fmt:
                c.number_format = fmt
            if fmt == FMT_FECHA or nombre in ("Referencia", "ID banco", "ID libro"):
                c.alignment = Alignment(horizontal="center")
    return fila_h + len(filas)  # última fila con datos


def exportar(res, salida: Path):
    wb = Workbook()
    ws_r = wb.active
    ws_r.title = "Resumen Ejecutivo"
    ws_c = wb.create_sheet("Conciliados")
    ws_p = wb.create_sheet("Pendientes y Diferencias")
    ws_m = wb.create_sheet("Movimientos")

    banco, libro = res["banco"], res["libro"]

    # ---------------- Conciliados
    titulo(ws_c, "Movimientos conciliados",
           "Cruce automático entre extracto bancario y libro banco interno · Datos de ejemplo ficticios")
    cols = ["ID banco", "Fecha banco", "Descripción banco", "ID libro", "Fecha libro", "Descripción libro",
            "Referencia", "Importe", "Criterio de cruce", "Días de diferencia"]
    filas = []
    for ib, il, crit in res["conciliados"]:
        b, l = banco.loc[ib], libro.loc[il]
        filas.append({"ID banco": b["id"], "Fecha banco": b["fecha"], "Descripción banco": b["descripcion"],
                      "ID libro": l["id"], "Fecha libro": l["fecha"], "Descripción libro": l["descripcion"],
                      "Referencia": l["referencia"] or b["referencia"], "Importe": float(b["importe"]),
                      "Criterio de cruce": crit,
                      "Días de diferencia": abs((b["fecha"] - l["fecha"]).days)})
    ult_c = escribir_tabla(ws_c, 4, cols, filas, {"Fecha banco": FMT_FECHA, "Fecha libro": FMT_FECHA, "Importe": FMT_ARS}, VERDE)
    ft = ult_c + 1
    ws_c.cell(row=ft, column=7, value="Total conciliado").font = Font(bold=True)
    c = ws_c.cell(row=ft, column=8, value=f"=SUM(H5:H{ult_c})")
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    ws_c.freeze_panes = "A5"
    ws_c.auto_filter.ref = f"A4:J{ult_c}"
    ajustar_anchos(ws_c)

    # ---------------- Pendientes y diferencias
    titulo(ws_p, "Pendientes y diferencias",
           "Partidas a registrar o a esperar: banco no registrado, libro no acreditado/debitado y diferencias de importe")
    fila = 4
    ws_p.cell(row=fila, column=1, value="A. Pendientes en banco (en el extracto, falta registrar en el libro)").font = Font(bold=True, size=12, color=AZUL)
    cols_b = ["ID banco", "Fecha banco", "Referencia", "Descripción banco", "Importe", "Clasificación", "Acción sugerida"]
    filas_b = [{"ID banco": banco.at[i, "id"], "Fecha banco": banco.at[i, "fecha"], "Referencia": banco.at[i, "referencia"] or "—",
                "Descripción banco": banco.at[i, "descripcion"], "Importe": float(banco.at[i, "importe"]),
                "Clasificación": clasificar_pendiente_banco(banco.at[i, "descripcion"]),
                "Acción sugerida": "Registrar en el libro banco"} for i in res["pend_banco"]]
    fila += 1
    ini_b = fila + 1
    ult_b = escribir_tabla(ws_p, fila, cols_b, filas_b, {"Fecha banco": FMT_FECHA, "Importe": FMT_ARS}, AMARILLO)
    tot_b = ult_b + 1
    ws_p.cell(row=tot_b, column=4, value="Total pendientes en banco").font = Font(bold=True)
    c = ws_p.cell(row=tot_b, column=5, value=f"=SUM(E{ini_b}:E{ult_b})" if filas_b else 0)
    c.number_format = FMT_ARS
    c.font = Font(bold=True)

    fila = tot_b + 3
    ws_p.cell(row=fila, column=1, value="B. Pendientes en libro (en el libro, todavía no impactó en el banco)").font = Font(bold=True, size=12, color=AZUL)
    cols_l = ["ID libro", "Fecha libro", "Referencia", "Descripción libro", "Importe", "Clasificación", "Acción sugerida"]
    filas_l = [{"ID libro": libro.at[i, "id"], "Fecha libro": libro.at[i, "fecha"], "Referencia": libro.at[i, "referencia"] or "—",
                "Descripción libro": libro.at[i, "descripcion"], "Importe": float(libro.at[i, "importe"]),
                "Clasificación": clasificar_pendiente_libro(libro.at[i, "descripcion"], libro.at[i, "importe"]),
                "Acción sugerida": "Partida conciliatoria: verificar en el próximo extracto"} for i in res["pend_libro"]]
    fila += 1
    ini_l = fila + 1
    ult_l = escribir_tabla(ws_p, fila, cols_l, filas_l, {"Fecha libro": FMT_FECHA, "Importe": FMT_ARS}, NARANJA)
    tot_l = ult_l + 1
    ws_p.cell(row=tot_l, column=4, value="Total pendientes en libro").font = Font(bold=True)
    c = ws_p.cell(row=tot_l, column=5, value=f"=SUM(E{ini_l}:E{ult_l})" if filas_l else 0)
    c.number_format = FMT_ARS
    c.font = Font(bold=True)

    fila = tot_l + 3
    ws_p.cell(row=fila, column=1, value="C. Diferencias de importe (misma referencia, distinto importe)").font = Font(bold=True, size=12, color=AZUL)
    cols_d = ["ID banco", "ID libro", "Referencia", "Descripción", "Importe banco", "Importe libro",
              "Diferencia (libro − banco)", "Acción sugerida"]
    filas_d = []
    for ib, il in res["diferencias"]:
        filas_d.append({"ID banco": banco.at[ib, "id"], "ID libro": libro.at[il, "id"],
                        "Referencia": libro.at[il, "referencia"], "Descripción": libro.at[il, "descripcion"],
                        "Importe banco": float(banco.at[ib, "importe"]), "Importe libro": float(libro.at[il, "importe"]),
                        "Acción sugerida": "Revisar el comprobante y ajustar el libro"})
    fila += 1
    encabezado(ws_p, fila, cols_d)
    ini_d = fila + 1
    for i, fd in enumerate(filas_d):
        f = ini_d + i
        for j, nombre in enumerate(cols_d):
            if nombre == "Diferencia (libro − banco)":
                v = f"=F{f}-E{f}"
            else:
                v = fd.get(nombre)
            c = ws_p.cell(row=f, column=j + 1, value=v)
            c.border = BORDE
            c.fill = PatternFill("solid", fgColor=ROJO)
            if nombre in ("Importe banco", "Importe libro", "Diferencia (libro − banco)"):
                c.number_format = FMT_ARS
    ult_d = fila + max(len(filas_d), 1)
    if not filas_d:
        ws_p.cell(row=ini_d, column=1, value="Sin diferencias de importe.")
    tot_d = ult_d + 1
    ws_p.cell(row=tot_d, column=6, value="Total diferencias").font = Font(bold=True)
    c = ws_p.cell(row=tot_d, column=7, value=f"=SUM(G{ini_d}:G{ult_d})" if filas_d else 0)
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    ajustar_anchos(ws_p)
    ws_p.freeze_panes = "A4"

    P = "'Pendientes y Diferencias'!"

    # ---------------- Movimientos (ambos orígenes con su estado)
    titulo(ws_m, "Movimientos de ambos orígenes con su estado",
           "Trazabilidad: cada movimiento del extracto y del libro con el resultado del cruce")
    cols_m = ["Origen", "ID", "Fecha", "Referencia", "Descripción", "Importe", "Estado", "Cruzado con"]
    estado = {}
    for ib, il, crit in res["conciliados"]:
        estado[("b", ib)] = ("Conciliado", libro.at[il, "id"])
        estado[("l", il)] = ("Conciliado", banco.at[ib, "id"])
    for ib, il in res["diferencias"]:
        estado[("b", ib)] = ("Diferencia de importe", libro.at[il, "id"])
        estado[("l", il)] = ("Diferencia de importe", banco.at[ib, "id"])
    for ib in res["pend_banco"]:
        estado[("b", ib)] = ("Pendiente en banco", "")
    for il in res["pend_libro"]:
        estado[("l", il)] = ("Pendiente en libro", "")
    filas_m = []
    for origen, df, key in (("Extracto bancario", banco, "b"), ("Libro banco interno", libro, "l")):
        for i, r in df.iterrows():
            est, cru = estado[(key, i)]
            filas_m.append({"Origen": origen, "ID": r["id"], "Fecha": r["fecha"], "Referencia": r["referencia"] or "—",
                            "Descripción": r["descripcion"], "Importe": float(r["importe"]), "Estado": est, "Cruzado con": cru})
    ult_m = escribir_tabla(ws_m, 4, cols_m, filas_m, {"Fecha": FMT_FECHA, "Importe": FMT_ARS})
    colores = {"Conciliado": VERDE, "Diferencia de importe": ROJO, "Pendiente en banco": AMARILLO, "Pendiente en libro": NARANJA}
    for f in range(5, ult_m + 1):
        col = colores.get(ws_m.cell(row=f, column=7).value)
        if col:
            ws_m.cell(row=f, column=7).fill = PatternFill("solid", fgColor=col)
    ws_m.freeze_panes = "A5"
    ws_m.auto_filter.ref = f"A4:H{ult_m}"
    ajustar_anchos(ws_m)

    # ---------------- Resumen ejecutivo con fórmulas
    titulo(ws_r, "Conciliación bancaria automática – Resumen ejecutivo",
           f"Portafolio de {AUTOR} · Datos de ejemplo ficticios · Período de ejemplo: noviembre 2026 · Generado el {datetime.now():%d/%m/%Y %H:%M}")
    encabezado(ws_r, 4, ["Indicador", "Cantidad", "Importe"])
    indicadores = [
        ("Movimientos del extracto bancario", len(banco), float(banco["importe"].sum())),
        ("Movimientos del libro banco interno", len(libro), float(libro["importe"].sum())),
        ("Conciliados (exactos)", sum(1 for x in res["conciliados"] if x[2].startswith("Exacto")),
         float(sum(banco.at[ib, "importe"] for ib, _, c_ in res["conciliados"] if c_.startswith("Exacto")))),
        ("Conciliados (por importe y fecha)", sum(1 for x in res["conciliados"] if not x[2].startswith("Exacto")),
         float(sum(banco.at[ib, "importe"] for ib, _, c_ in res["conciliados"] if not c_.startswith("Exacto")))),
        ("Pendientes en banco (a registrar en libro)", len(res["pend_banco"]), f"={P}E{tot_b}"),
        ("Pendientes en libro (partidas conciliatorias)", len(res["pend_libro"]), f"={P}E{tot_l}"),
        ("Diferencias de importe", len(res["diferencias"]), f"={P}G{tot_d}"),
    ]
    for i, (k, n_, imp) in enumerate(indicadores):
        f = 5 + i
        ws_r.cell(row=f, column=1, value=k)
        ws_r.cell(row=f, column=2, value=n_).alignment = Alignment(horizontal="center")
        ws_r.cell(row=f, column=3, value=imp).number_format = FMT_ARS
        for j in range(1, 4):
            ws_r.cell(row=f, column=j).border = BORDE

    # Conciliación bancaria
    f0 = 14
    ws_r.cell(row=f0, column=1, value="Conciliación bancaria").font = Font(bold=True, size=12, color=AZUL)
    encabezado(ws_r, f0 + 1, ["Concepto", "Importe"])
    sb, sl = res["saldo_banco"], res["saldo_libro"]
    pend_l = [(libro.at[i, "descripcion"], float(libro.at[i, "importe"])) for i in res["pend_libro"]]
    dep_transito = sum(v for d, v in pend_l if clasificar_pendiente_libro(d, v) == "Depósito en tránsito")
    cheques = sum(v for d, v in pend_l if clasificar_pendiente_libro(d, v) == "Cheque emitido no cobrado")
    otros_l = sum(v for d, v in pend_l if clasificar_pendiente_libro(d, v) == "Registrado en libro, no en banco")

    r = f0 + 2
    lineas_banco = [
        ("Saldo según extracto bancario", round(sb, 2), False),
        ("(+) Depósitos en tránsito", round(dep_transito, 2), False),
        ("(+) Cheques emitidos no cobrados (importe negativo)", round(cheques, 2), False),
    ]
    if abs(otros_l) > 0.004:
        lineas_banco.append(("(+/-) Otras partidas del libro no reflejadas en el banco", round(otros_l, 2), False))
    ini_cb = r
    for txt, val, _ in lineas_banco:
        ws_r.cell(row=r, column=1, value=txt)
        ws_r.cell(row=r, column=2, value=val).number_format = FMT_ARS
        r += 1
    fin_cb = r - 1
    fila_cb = r
    ws_r.cell(row=r, column=1, value="Saldo conciliado (desde el extracto)").font = Font(bold=True)
    c = ws_r.cell(row=r, column=2, value=f"=SUM(B{ini_cb}:B{fin_cb})")
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    r += 2

    ws_r.cell(row=r, column=1, value="Saldo según libro banco interno")
    ws_r.cell(row=r, column=2, value=round(sl, 2)).number_format = FMT_ARS
    ini_cl = r
    r += 1
    ws_r.cell(row=r, column=1, value="(+) Pendientes en banco (comisiones, impuestos y otros; con su signo)")
    ws_r.cell(row=r, column=2, value=f"={P}E{tot_b}").number_format = FMT_ARS
    r += 1
    ws_r.cell(row=r, column=1, value="(−) Diferencias de importe (libro − banco)")
    ws_r.cell(row=r, column=2, value=f"=-{P}G{tot_d}").number_format = FMT_ARS
    fin_cl = r
    r += 1
    fila_cl = r
    ws_r.cell(row=r, column=1, value="Saldo conciliado (desde el libro)").font = Font(bold=True)
    c = ws_r.cell(row=r, column=2, value=f"=SUM(B{ini_cl}:B{fin_cl})")
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    r += 2
    fila_dif = r
    ws_r.cell(row=r, column=1, value="Diferencia entre saldos conciliados").font = Font(bold=True)
    c = ws_r.cell(row=r, column=2, value=f"=B{fila_cb}-B{fila_cl}")
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    r += 1
    ws_r.cell(row=r, column=1, value="Estado de la conciliación").font = Font(bold=True)
    c = ws_r.cell(row=r, column=2, value=f'=IF(ABS(B{fila_dif})<0.01,"CONCILIADA","REVISAR")')
    c.font = Font(bold=True)
    c.alignment = Alignment(horizontal="right")
    fila_estado = r
    for rr in list(range(f0 + 2, fila_cb + 1)) + list(range(ini_cl, fila_cl + 1)) + [fila_dif, fila_estado]:
        for j in (1, 2):
            ws_r.cell(row=rr, column=j).border = BORDE
    for rr in (fila_cb, fila_cl):
        for j in (1, 2):
            ws_r.cell(row=rr, column=j).fill = PatternFill("solid", fgColor=AZUL_CLARO)

    r += 2
    ws_r.cell(row=r, column=1, value="Criterio de lectura").font = Font(bold=True, size=12, color=AZUL)
    notas = [
        "Los importes tienen signo: positivo = ingreso / crédito, negativo = egreso / débito.",
        "Pendientes en banco: movimientos que el banco ya debitó o acreditó y todavía no están en el libro (se registran).",
        "Pendientes en libro: depósitos en tránsito y cheques emitidos no cobrados (se esperan en el próximo extracto).",
        "Diferencias de importe: misma referencia con importes distintos; requieren revisar el comprobante.",
    ]
    for k, t in enumerate(notas):
        ws_r.cell(row=r + 1 + k, column=1, value=t)
    ajustar_anchos(ws_r)
    ws_r.column_dimensions["A"].width = 62
    ws_r.column_dimensions["B"].width = 18
    ws_r.column_dimensions["C"].width = 20

    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = f"{AUTOR} · Portafolio Asistente Contable · Datos de ejemplo"
    ws_r.page_setup.fitToHeight = 1
    wb.properties.creator = AUTOR
    wb.properties.title = "Reporte de conciliación bancaria automática"
    wb.save(salida)
    return {"fila_cb": fila_cb, "fila_cl": fila_cl, "fila_estado": fila_estado}


def main():
    ap = argparse.ArgumentParser(description="Concilia el extracto bancario contra el libro banco interno.")
    ap.add_argument("--extracto", default=str(BASE_DIR / "datos_entrada" / "extracto_banco.csv"))
    ap.add_argument("--libro", default=str(BASE_DIR / "datos_entrada" / "libro_banco_interno.csv"))
    ap.add_argument("--salida", default=str(BASE_DIR / "Reporte_Conciliacion_Automatica.xlsx"))
    args = ap.parse_args()

    saldo_ini_b, banco = leer(Path(args.extracto), "credito", "debito", "Banco")
    saldo_ini_l, libro = leer(Path(args.libro), "ingreso", "egreso", "Libro")
    conciliados, diferencias, pend_banco, pend_libro = conciliar(banco, libro)
    saldo_banco = saldo_ini_b + banco["importe"].sum()
    saldo_libro = saldo_ini_l + libro["importe"].sum()

    res = {"banco": banco, "libro": libro, "conciliados": conciliados, "diferencias": diferencias,
           "pend_banco": pend_banco, "pend_libro": pend_libro,
           "saldo_banco": saldo_banco, "saldo_libro": saldo_libro}
    salida = Path(args.salida)
    exportar(res, salida)

    # verificación en Python de la conciliación
    pend_l_sum = sum(libro.at[i, "importe"] for i in pend_libro)
    pend_b_sum = sum(banco.at[i, "importe"] for i in pend_banco)
    dif_sum = sum(libro.at[il, "importe"] - banco.at[ib, "importe"] for ib, il in diferencias)
    conc_b = saldo_banco + pend_l_sum
    conc_l = saldo_libro + pend_b_sum - dif_sum

    print("=== Conciliador de extracto bancario ===")
    print(f"Movimientos extracto      : {len(banco)}")
    print(f"Movimientos libro         : {len(libro)}")
    print(f"Conciliados               : {len(conciliados)} "
          f"(exactos {sum(1 for x in conciliados if x[2].startswith('Exacto'))}, "
          f"por importe/fecha {sum(1 for x in conciliados if not x[2].startswith('Exacto'))})")
    print(f"Diferencias de importe    : {len(diferencias)}")
    for ib, il in diferencias:
        print(f"   {libro.at[il, 'referencia']}: banco {banco.at[ib, 'importe']:,.2f} vs libro {libro.at[il, 'importe']:,.2f}")
    print(f"Pendientes en banco       : {len(pend_banco)}")
    for i in pend_banco:
        print(f"   {banco.at[i, 'fecha']:%d/%m/%Y} {banco.at[i, 'descripcion']} {banco.at[i, 'importe']:,.2f}")
    print(f"Pendientes en libro       : {len(pend_libro)}")
    for i in pend_libro:
        print(f"   {libro.at[i, 'fecha']:%d/%m/%Y} {libro.at[i, 'referencia']} {libro.at[i, 'descripcion']} {libro.at[i, 'importe']:,.2f}")
    print(f"Saldo inicial banco/libro : {saldo_ini_b:,.2f} / {saldo_ini_l:,.2f}")
    print(f"Saldo final extracto      : {saldo_banco:,.2f}")
    print(f"Saldo final libro         : {saldo_libro:,.2f}")
    print(f"Saldo conciliado extracto : {conc_b:,.2f}")
    print(f"Saldo conciliado libro    : {conc_l:,.2f}")
    print(f"Conciliación              : {'CONCILIADA' if abs(conc_b - conc_l) < 0.01 else 'REVISAR'}")
    print(f"Reporte generado          : {salida}")


if __name__ == "__main__":
    main()
