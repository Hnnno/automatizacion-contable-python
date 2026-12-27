#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Consolidador de comprobantes IVA (Mis Comprobantes - ARCA)
=========================================================
Portafolio de Gabriel Juarez - Asistente Contable / Administrativo-Contable

Qué hace:
  1. Lee todos los CSV de la carpeta datos_entrada/ (exportaciones tipo "Mis Comprobantes").
  2. Normaliza fechas (DD/MM/YYYY, D/M/YYYY, YYYY-MM-DD), CUITs (XX-XXXXXXXX-X),
     denominaciones (espacios extra) y montos (1.234,56 / 1234.56 / 1,234.56 / $ ...).
  3. Detecta duplicados (mismo tipo + punto de venta + número + CUIT de la contraparte)
     y los deja registrados en una hoja de auditoría.
  4. Calcula la alícuota de IVA de cada comprobante y controla que el total cierre.
  5. Exporta Reporte_Comprobantes_Limpios_IVA.xlsx con resúmenes armados con fórmulas.

Uso:
  python3 consolidar_comprobantes.py
  python3 consolidar_comprobantes.py --entrada otra_carpeta --salida otro_reporte.xlsx

Todos los datos de ejemplo son ficticios.
"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
AUTOR = "Gabriel Juarez"

AZUL = "1F4E78"
AZUL_CLARO = "D9E1F2"
GRIS = "F2F2F2"
NARANJA = "FCE4D6"
AMARILLO = "FFF2CC"
FMT_ARS = '"$" #,##0.00;[Red]-"$" #,##0.00'
FMT_FECHA = "DD/MM/YYYY"
BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def _norm_col(nombre: str) -> str:
    """'Imp. Neto Gravado' -> 'imp neto gravado' (sin acentos, minúsculas)."""
    s = unicodedata.normalize("NFKD", str(nombre)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


def parse_monto(valor) -> float | None:
    """Convierte montos en formato argentino o anglosajón a float."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return 0.0
    s = str(valor).strip().replace("$", "").replace(" ", "").replace("\u00a0", "")
    if s == "" or s.lower() == "nan":
        return 0.0
    negativo = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = s.strip("-()")
    if "," in s and "." in s:
        # el último separador que aparece es el decimal
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        partes = s.split(",")
        if len(partes) == 2 and len(partes[1]) != 3:
            s = s.replace(",", ".")          # coma decimal: 1234,56
        elif len(partes) == 2 and len(partes[1]) == 3 and len(partes[0]) <= 3:
            s = s.replace(",", "")           # coma de miles: 1,234
        else:
            s = s.replace(",", ".") if len(partes) == 2 else s.replace(",", "")
    elif "." in s:
        partes = s.split(".")
        if len(partes) > 2 or (len(partes) == 2 and len(partes[1]) == 3 and len(partes[0]) <= 3):
            s = s.replace(".", "")           # punto de miles: 1.234 / 1.234.567
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if negativo else n


def parse_fecha(valor):
    s = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def cuit_valido(digitos: str) -> bool:
    if len(digitos) != 11 or not digitos.isdigit():
        return False
    pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]
    suma = sum(int(d) * p for d, p in zip(digitos[:10], pesos))
    dv = 11 - suma % 11
    dv = 0 if dv == 11 else 9 if dv == 10 else dv
    return dv == int(digitos[10])


def normalizar_cuit(valor) -> tuple[str, bool]:
    digitos = re.sub(r"\D", "", str(valor))
    if len(digitos) != 11:
        return str(valor).strip(), False
    return f"{digitos[:2]}-{digitos[2:10]}-{digitos[10]}", cuit_valido(digitos)


def limpiar_texto(valor) -> str:
    return re.sub(r"\s+", " ", str(valor)).strip()


TIPOS = {
    "1": "Factura A", "2": "Nota de Débito A", "3": "Nota de Crédito A",
    "6": "Factura B", "7": "Nota de Débito B", "8": "Nota de Crédito B",
    "11": "Factura C", "12": "Nota de Débito C", "13": "Nota de Crédito C",
    "51": "Factura M",
}


def normalizar_tipo(valor) -> tuple[str, str]:
    """Devuelve (código, descripción). Acepta 'Factura A' o '1 - Factura A'."""
    s = limpiar_texto(valor)
    m = re.match(r"^(\d+)\s*-\s*(.+)$", s)
    if m:
        return m.group(1), limpiar_texto(m.group(2))
    for cod, desc in TIPOS.items():
        if desc.lower() == s.lower():
            return cod, desc
    return "", s


ALICUOTAS = [0.0, 0.025, 0.05, 0.105, 0.21, 0.27]


def inferir_alicuota(neto: float, iva: float) -> float | None:
    if neto == 0:
        return 0.0 if iva == 0 else None
    ratio = abs(iva / neto)
    for a in ALICUOTAS:
        if abs(ratio - a) <= 0.002:
            return a
    return None


COLUMNAS = {
    "fecha de emision": "fecha_orig",
    "tipo de comprobante": "tipo_orig",
    "punto de venta": "pv",
    "numero desde": "numero",
    "nro doc emisor": "cuit_emisor_orig",
    "denominacion emisor": "nombre_emisor",
    "nro doc receptor": "cuit_receptor_orig",
    "denominacion receptor": "nombre_receptor",
    "imp neto gravado": "neto",
    "imp neto no gravado": "no_gravado",
    "imp op exentas": "exento",
    "otros tributos": "otros",
    "iva": "iva",
    "imp total": "total",
}


def leer_csv(path: Path) -> pd.DataFrame:
    df = None
    for enc in ("utf-8-sig", "latin-1"):
        try:
            df = pd.read_csv(path, sep=None, engine="python", dtype=str, encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if df is None:
        raise ValueError(f"No se pudo leer {path.name}")
    df.columns = [_norm_col(c) for c in df.columns]
    faltan = [c for c in COLUMNAS if c not in df.columns]
    if faltan:
        raise ValueError(f"{path.name}: faltan columnas {faltan}")
    df = df.rename(columns=COLUMNAS)[list(COLUMNAS.values())].copy()
    df["archivo_origen"] = path.name
    df["fila_origen"] = range(2, len(df) + 2)  # fila real en el CSV (encabezado = 1)
    nombre = path.name.lower()
    df["operacion"] = "Ventas (emitidos)" if "emitid" in nombre else "Compras (recibidos)"
    return df


def procesar(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    registros, descartes = [], []
    for _, r in df.iterrows():
        base = {"Archivo origen": r["archivo_origen"], "Fila origen": int(r["fila_origen"]),
                "Operación": r["operacion"]}
        fecha = parse_fecha(r["fecha_orig"])
        montos = {k: parse_monto(r[k]) for k in ("neto", "no_gravado", "exento", "otros", "iva", "total")}
        if r["operacion"].startswith("Compras"):
            cuit_cp, nombre_cp = r["cuit_emisor_orig"], r["nombre_emisor"]
        else:
            cuit_cp, nombre_cp = r["cuit_receptor_orig"], r["nombre_receptor"]
        cuit, cuit_ok = normalizar_cuit(cuit_cp)
        problemas = []
        if fecha is None:
            problemas.append(f"fecha inválida '{r['fecha_orig']}'")
        if any(v is None for v in montos.values()):
            problemas.append("monto ilegible")
        if problemas:
            descartes.append({**base, "Motivo": "Dato inválido: " + "; ".join(problemas),
                              "Fecha original": r["fecha_orig"], "Tipo original": r["tipo_orig"],
                              "Punto de venta": r["pv"], "Número": r["numero"], "CUIT original": cuit_cp,
                              "Total original": r["total"], "Se conserva": ""})
            continue
        cod, tipo = normalizar_tipo(r["tipo_orig"])
        signo = -1 if "credito" in _norm_col(tipo) else 1
        alic = inferir_alicuota(montos["neto"], montos["iva"])
        registros.append({
            **base,
            "Fecha": fecha,
            "Cód. tipo": cod,
            "Tipo de comprobante": tipo,
            "Punto de venta": int(str(r["pv"]).strip()),
            "Número": int(str(r["numero"]).strip()),
            "CUIT contraparte": cuit,
            "CUIT válido": "Sí" if cuit_ok else "No",
            "Denominación": limpiar_texto(nombre_cp),
            "Neto gravado": signo * montos["neto"],
            "No gravado": signo * montos["no_gravado"],
            "Exento": signo * montos["exento"],
            "Otros tributos": signo * montos["otros"],
            "IVA": signo * montos["iva"],
            "Importe total": signo * montos["total"],
            "Alícuota": alic,
            "_cuit_orig": cuit_cp, "_fecha_orig": r["fecha_orig"], "_tipo_orig": r["tipo_orig"],
            "_total_orig": r["total"],
        })
    limpio = pd.DataFrame(registros)
    if limpio.empty:
        return limpio, pd.DataFrame(descartes)

    limpio["Comprobante"] = limpio.apply(
        lambda x: f'{x["Punto de venta"]:04d}-{x["Número"]:08d}', axis=1)
    clave = ["Operación", "Cód. tipo", "Tipo de comprobante", "Comprobante", "CUIT contraparte"]
    limpio = limpio.sort_values(["Archivo origen", "Fila origen"])
    dup_mask = limpio.duplicated(subset=clave, keep="first")
    conservados = limpio[~dup_mask].set_index(clave)
    for _, r in limpio[dup_mask].iterrows():
        k = tuple(r[c] for c in clave)
        orig = conservados.loc[[k]].iloc[0] if k in conservados.index else None
        conserva = f'{orig["Archivo origen"]} fila {orig["Fila origen"]}' if orig is not None else ""
        descartes.append({
            "Archivo origen": r["Archivo origen"], "Fila origen": r["Fila origen"], "Operación": r["Operación"],
            "Motivo": "Duplicado (mismo tipo, punto de venta, número y CUIT)",
            "Fecha original": r["_fecha_orig"], "Tipo original": r["_tipo_orig"],
            "Punto de venta": r["Punto de venta"], "Número": r["Número"], "CUIT original": r["_cuit_orig"],
            "Total original": r["_total_orig"], "Se conserva": conserva,
        })
    limpio = limpio[~dup_mask].copy()
    limpio["Control total"] = (limpio["Importe total"] - limpio[
        ["Neto gravado", "No gravado", "Exento", "Otros tributos", "IVA"]].sum(axis=1)).round(2)
    limpio["Observación"] = limpio.apply(
        lambda x: "; ".join(filter(None, [
            "Total no coincide con neto + IVA + otros" if abs(x["Control total"]) > 0.05 else "",
            "CUIT con dígito verificador inválido" if x["CUIT válido"] == "No" else "",
            "Alícuota no reconocida" if x["Alícuota"] is None else "",
        ])) or "OK", axis=1)
    limpio = limpio.sort_values(["Operación", "Fecha", "Punto de venta", "Número"]).reset_index(drop=True)
    audit = pd.DataFrame(descartes)
    if not audit.empty:
        audit = audit.sort_values(["Archivo origen", "Fila origen"]).reset_index(drop=True)
    return limpio, audit


# ---------------------------------------------------------------- excel
def encabezado(ws, fila, titulos, col_ini=1):
    for j, t in enumerate(titulos):
        c = ws.cell(row=fila, column=col_ini + j, value=t)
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


def ajustar_anchos(ws, min_w=9, max_w=48, desde_fila=1):
    for col in ws.columns:
        letra = get_column_letter(col[0].column)
        largo = 0
        for c in col:
            if c.row < desde_fila or c.value is None:
                continue
            if isinstance(c.value, str) and c.value.startswith("="):
                largo = max(largo, 14)
            elif isinstance(c.value, (int, float)):
                largo = max(largo, 16)
            elif hasattr(c.value, "year"):
                largo = max(largo, 11)
            else:
                largo = max(largo, len(str(c.value)))
        ws.column_dimensions[letra].width = max(min_w, min(max_w, largo + 3))


def preparar_impresion(wb):
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = f"{AUTOR} · Portafolio Asistente Contable · Datos de ejemplo"


def exportar(limpio, audit, archivos, total_leidas, salida: Path):
    wb = Workbook()
    ws_res = wb.active
    ws_res.title = "Resumen"
    ws_det = wb.create_sheet("Comprobantes limpios")
    ws_ali = wb.create_sheet("Resumen por alícuota")
    ws_aud = wb.create_sheet("Auditoría descartes")

    # ---- detalle
    cols = ["Operación", "Fecha", "Tipo de comprobante", "Comprobante", "CUIT contraparte", "Denominación",
            "Neto gravado", "No gravado", "Exento", "Otros tributos", "Alícuota", "IVA", "Importe total",
            "Control total", "Observación", "Archivo origen", "Fila origen"]
    titulo(ws_det, "Comprobantes limpios y normalizados",
           "Datos de ejemplo ficticios · Las notas de crédito figuran con signo negativo · Generado con Python + Pandas")
    fila_h = 4
    encabezado(ws_det, fila_h, cols)
    montos_cols = ("Neto gravado", "No gravado", "Exento", "Otros tributos", "IVA", "Importe total", "Control total")
    for i, r in limpio.iterrows():
        f = fila_h + 1 + i
        for j, nombre in enumerate(cols):
            v = r[nombre]
            if isinstance(v, float) and pd.isna(v):
                v = None
            c = ws_det.cell(row=f, column=j + 1, value=v)
            c.border = BORDE
            if i % 2 == 1:
                c.fill = PatternFill("solid", fgColor=GRIS)
            if nombre in montos_cols:
                c.number_format = FMT_ARS
            elif nombre == "Fecha":
                c.number_format = FMT_FECHA
                c.alignment = Alignment(horizontal="center")
            elif nombre == "Alícuota":
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="center")
            elif nombre in ("Comprobante", "CUIT contraparte", "Operación", "Fila origen"):
                c.alignment = Alignment(horizontal="center")
        if r["Observación"] != "OK":
            ws_det.cell(row=f, column=cols.index("Observación") + 1).fill = PatternFill("solid", fgColor=NARANJA)
    n = len(limpio)
    ult = fila_h + n
    fila_tot = ult + 1
    ws_det.cell(row=fila_tot, column=1, value="TOTAL (suma algebraica)").font = Font(bold=True)
    for nombre in montos_cols[:-1]:
        j = cols.index(nombre) + 1
        L = get_column_letter(j)
        c = ws_det.cell(row=fila_tot, column=j, value=f"=SUM({L}{fila_h + 1}:{L}{ult})")
        c.number_format = FMT_ARS
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=AZUL_CLARO)
    ws_det.freeze_panes = ws_det.cell(row=fila_h + 1, column=1)
    ws_det.auto_filter.ref = f"A{fila_h}:{get_column_letter(len(cols))}{ult}"
    ajustar_anchos(ws_det, desde_fila=fila_h)
    ws_det.column_dimensions["A"].width = 20

    D = "'Comprobantes limpios'!"

    def rango(nombre):
        L = get_column_letter(cols.index(nombre) + 1)
        return f"{D}${L}${fila_h + 1}:${L}${ult}"

    R_OP, R_ALIC = rango("Operación"), rango("Alícuota")
    R_NETO, R_IVA, R_TOTAL = rango("Neto gravado"), rango("IVA"), rango("Importe total")
    R_NOGRAV, R_EXE = rango("No gravado"), rango("Exento")
    R_COMP = rango("Comprobante")

    # ---- resumen por alícuota (con fórmulas)
    titulo(ws_ali, "Resumen por alícuota de IVA",
           "Totales calculados con fórmulas SUMIFS / COUNTIFS sobre la hoja 'Comprobantes limpios'")
    alicuotas = sorted({float(a) for a in limpio["Alícuota"].dropna().unique()})
    fila = 4
    bloques = {}
    for op in ("Compras (recibidos)", "Ventas (emitidos)"):
        ws_ali.cell(row=fila, column=1, value=op).font = Font(bold=True, size=12, color=AZUL)
        fila += 1
        heads = ["Alícuota", "Cantidad de comprobantes", "Neto gravado", "No gravado + Exento", "IVA", "Importe total"]
        encabezado(ws_ali, fila, heads)
        ini = fila + 1
        for k, a in enumerate(alicuotas):
            f = ini + k
            ws_ali.cell(row=f, column=1, value=a).number_format = "0.0%"
            ws_ali.cell(row=f, column=2, value=f'=COUNTIFS({R_OP},"{op}",{R_ALIC},A{f})')
            ws_ali.cell(row=f, column=3, value=f'=SUMIFS({R_NETO},{R_OP},"{op}",{R_ALIC},A{f})')
            ws_ali.cell(row=f, column=4,
                        value=f'=SUMIFS({R_NOGRAV},{R_OP},"{op}",{R_ALIC},A{f})+SUMIFS({R_EXE},{R_OP},"{op}",{R_ALIC},A{f})')
            ws_ali.cell(row=f, column=5, value=f'=SUMIFS({R_IVA},{R_OP},"{op}",{R_ALIC},A{f})')
            ws_ali.cell(row=f, column=6, value=f'=SUMIFS({R_TOTAL},{R_OP},"{op}",{R_ALIC},A{f})')
            for j in range(1, 7):
                cc = ws_ali.cell(row=f, column=j)
                cc.border = BORDE
                if j >= 3:
                    cc.number_format = FMT_ARS
                if j == 2:
                    cc.alignment = Alignment(horizontal="center")
        fin = ini + len(alicuotas) - 1
        ft = fin + 1
        ws_ali.cell(row=ft, column=1, value="Total")
        for j in range(2, 7):
            L = get_column_letter(j)
            c = ws_ali.cell(row=ft, column=j, value=f"=SUM({L}{ini}:{L}{fin})")
            if j >= 3:
                c.number_format = FMT_ARS
        for j in range(1, 7):
            ws_ali.cell(row=ft, column=j).border = BORDE
            ws_ali.cell(row=ft, column=j).fill = PatternFill("solid", fgColor=AZUL_CLARO)
            ws_ali.cell(row=ft, column=j).font = Font(bold=True)
        bloques[op] = ft
        fila = ft + 3

    ws_ali.cell(row=fila, column=1, value="Posición de IVA del período (débito − crédito)").font = Font(bold=True, size=12, color=AZUL)
    fila += 1
    encabezado(ws_ali, fila, ["Concepto", "Importe"])
    ws_ali.cell(row=fila + 1, column=1, value="IVA débito fiscal (ventas)")
    ws_ali.cell(row=fila + 1, column=2, value=f"=E{bloques['Ventas (emitidos)']}").number_format = FMT_ARS
    ws_ali.cell(row=fila + 2, column=1, value="IVA crédito fiscal (compras)")
    ws_ali.cell(row=fila + 2, column=2, value=f"=E{bloques['Compras (recibidos)']}").number_format = FMT_ARS
    fr = fila + 3
    ws_ali.cell(row=fr, column=1, value="Saldo técnico (positivo = a pagar)").font = Font(bold=True)
    c = ws_ali.cell(row=fr, column=2, value=f"=B{fila + 1}-B{fila + 2}")
    c.number_format = FMT_ARS
    c.font = Font(bold=True)
    for f in range(fila + 1, fr + 1):
        for j in (1, 2):
            ws_ali.cell(row=f, column=j).border = BORDE
    ws_ali.cell(row=fr + 2, column=1,
                value="Nota: cálculo simplificado con datos de ejemplo; no contempla saldos a favor anteriores, retenciones ni percepciones.").font = Font(italic=True, size=9, color="595959")
    ajustar_anchos(ws_ali, desde_fila=4)
    ws_ali.column_dimensions["A"].width = 42
    ws_ali.column_dimensions["B"].width = 26

    # ---- auditoría
    titulo(ws_aud, "Auditoría de filas descartadas",
           "Duplicados eliminados y filas con datos inválidos, con archivo y fila de origen")
    cols_a = ["Archivo origen", "Fila origen", "Operación", "Motivo", "Fecha original", "Tipo original",
              "Punto de venta", "Número", "CUIT original", "Total original", "Se conserva"]
    encabezado(ws_aud, 4, cols_a)
    if audit.empty:
        ws_aud.cell(row=5, column=1, value="Sin filas descartadas.")
    else:
        for i, r in audit.iterrows():
            color = AMARILLO if str(r["Motivo"]).startswith("Duplicado") else NARANJA
            for j, nombre in enumerate(cols_a):
                v = r[nombre]
                c = ws_aud.cell(row=5 + i, column=j + 1, value=None if pd.isna(v) else v)
                c.border = BORDE
                c.fill = PatternFill("solid", fgColor=color)
        ws_aud.auto_filter.ref = f"A4:{get_column_letter(len(cols_a))}{4 + len(audit)}"
    ws_aud.freeze_panes = "A5"
    ajustar_anchos(ws_aud, desde_fila=4)

    # ---- resumen ejecutivo
    titulo(ws_res, "Reporte de comprobantes limpios – IVA",
           f"Portafolio de {AUTOR} · Datos de ejemplo ficticios · Generado el {datetime.now():%d/%m/%Y %H:%M}")
    n_dup = int(audit["Motivo"].str.startswith("Duplicado").sum()) if not audit.empty else 0
    n_inv = int(len(audit) - n_dup)
    n_obs = int((limpio["Observación"] != "OK").sum())
    filas = [
        ("Archivos procesados", len(archivos)),
        ("Filas leídas", total_leidas),
        ("Duplicados detectados y eliminados", n_dup),
        ("Filas descartadas por datos inválidos", n_inv),
        ("Comprobantes limpios", f"=COUNTA({R_COMP})"),
        ("Comprobantes con observaciones a revisar", n_obs),
        ("Compras (recibidos)", f'=COUNTIF({R_OP},"Compras (recibidos)")'),
        ("Ventas (emitidos)", f'=COUNTIF({R_OP},"Ventas (emitidos)")'),
    ]
    encabezado(ws_res, 4, ["Indicador", "Valor"])
    for i, (k, v) in enumerate(filas):
        f = 5 + i
        ws_res.cell(row=f, column=1, value=k).border = BORDE
        c = ws_res.cell(row=f, column=2, value=v)
        c.border = BORDE
        c.alignment = Alignment(horizontal="center")
    f = 5 + len(filas) + 1
    ws_res.cell(row=f, column=1, value="Totales por operación").font = Font(bold=True, size=12, color=AZUL)
    f += 1
    encabezado(ws_res, f, ["Operación", "Neto gravado", "IVA", "Importe total"])
    for k, op in enumerate(("Compras (recibidos)", "Ventas (emitidos)")):
        ff = f + 1 + k
        ws_res.cell(row=ff, column=1, value=op)
        ws_res.cell(row=ff, column=2, value=f'=SUMIF({R_OP},A{ff},{R_NETO})').number_format = FMT_ARS
        ws_res.cell(row=ff, column=3, value=f'=SUMIF({R_OP},A{ff},{R_IVA})').number_format = FMT_ARS
        ws_res.cell(row=ff, column=4, value=f'=SUMIF({R_OP},A{ff},{R_TOTAL})').number_format = FMT_ARS
        for j in range(1, 5):
            ws_res.cell(row=ff, column=j).border = BORDE
    f = f + 4
    ws_res.cell(row=f, column=1, value="Archivos de origen").font = Font(bold=True, size=12, color=AZUL)
    for k, p in enumerate(archivos):
        ws_res.cell(row=f + 1 + k, column=1, value=p.name)
    f = f + len(archivos) + 2
    ws_res.cell(row=f, column=1, value="Hojas del reporte").font = Font(bold=True, size=12, color=AZUL)
    for k, t in enumerate([
        "Comprobantes limpios: detalle normalizado (fechas, CUIT XX-XXXXXXXX-X, montos) con control de totales.",
        "Resumen por alícuota: neto e IVA por alícuota para compras y ventas, y posición de IVA (fórmulas SUMIFS).",
        "Auditoría descartes: cada duplicado o fila inválida, con archivo, fila de origen y cuál se conservó.",
    ]):
        ws_res.cell(row=f + 1 + k, column=1, value=t)
    ajustar_anchos(ws_res, desde_fila=4)
    ws_res.column_dimensions["A"].width = 44

    preparar_impresion(wb)
    wb.properties.creator = AUTOR
    wb.properties.title = "Reporte de comprobantes limpios - IVA"
    wb.save(salida)


def main():
    ap = argparse.ArgumentParser(description="Consolida exportaciones de Mis Comprobantes y arma el reporte de IVA.")
    ap.add_argument("--entrada", default=str(BASE_DIR / "datos_entrada"), help="Carpeta con los CSV")
    ap.add_argument("--salida", default=str(BASE_DIR / "Reporte_Comprobantes_Limpios_IVA.xlsx"), help="Excel de salida")
    args = ap.parse_args()

    archivos = sorted(Path(args.entrada).glob("*.csv"))
    if not archivos:
        sys.exit(f"No se encontraron CSV en {args.entrada}")
    crudo = pd.concat([leer_csv(p) for p in archivos], ignore_index=True)
    limpio, audit = procesar(crudo)
    salida = Path(args.salida)
    exportar(limpio, audit, archivos, len(crudo), salida)

    n_dup = int(audit["Motivo"].str.startswith("Duplicado").sum()) if not audit.empty else 0
    print("=== Consolidador de comprobantes IVA ===")
    print(f"Archivos procesados : {len(archivos)}")
    print(f"Filas leídas        : {len(crudo)}")
    print(f"Duplicados          : {n_dup}")
    print(f"Inválidas           : {len(audit) - n_dup}")
    print(f"Comprobantes limpios: {len(limpio)}")
    print(f"Con observaciones   : {int((limpio['Observación'] != 'OK').sum())}")
    for op, g in limpio.groupby("Operación"):
        print(f"  {op}: {len(g)} comprobantes | neto {g['Neto gravado'].sum():,.2f} | IVA {g['IVA'].sum():,.2f}")
    print(f"Reporte generado    : {salida}")


if __name__ == "__main__":
    main()
