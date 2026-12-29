"""07 · Sistema contable en SQLite.
Crea la base en memoria, verifica la partida doble y exporta los informes a Excel.
Todos los registros son datos de ejemplo ficticios.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
AZUL = "1F4E78"
AZUL_CLARO = "D9E1F2"
FMT_ARS = '"$" #,##0.00;[Red]-"$" #,##0.00;"$" 0.00'
FMT_MIL = '"$" #,##0;[Red]-"$" #,##0;"$" 0'
BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)

def nuevo_libro():
    wb = Workbook()
    wb.properties.creator = "Gabriel Juarez"
    wb.properties.description = "Portafolio de Gabriel Juarez. Datos de ejemplo ficticios."
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcMode = "auto"
    return wb

def hoja(wb, nombre, titulo_, columnas, anchos, nota=None):
    if len(wb.worksheets)==1 and wb.worksheets[0].title=="Sheet" and wb.worksheets[0]["A1"].value is None:
        ws=wb.active
        ws.title=nombre
    else:
        ws=wb.create_sheet(nombre)
    n=len(columnas)
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n)
    ws["A1"]=titulo_
    ws["A1"].font=Font(name="Calibri",bold=True,size=16,color="FFFFFF")
    ws["A1"].fill=PatternFill("solid",fgColor=AZUL)
    ws["A1"].alignment=Alignment(vertical="center",indent=1)
    ws.row_dimensions[1].height=32
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=n)
    ws["A2"]=nota or "DATOS DE EJEMPLO: empresa, personas, identificadores e importes ficticios. Portafolio de Gabriel Juarez."
    ws["A2"].font=Font(name="Calibri",italic=True,size=10,color="7F6000")
    ws["A2"].fill=PatternFill("solid",fgColor="FFF2CC")
    ws["A2"].alignment=Alignment(vertical="center",wrap_text=True,indent=1)
    ws.row_dimensions[2].height=32 if nota else 22
    ws.sheet_view.showGridLines=False
    encabezado(ws,4,columnas)
    for i,a in enumerate(anchos,1):
        ws.column_dimensions[get_column_letter(i)].width=a
    ws.freeze_panes="A5"
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation="landscape"
    ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth=1
    ws.page_setup.fitToHeight=0
    ws.print_title_rows="$1:$4"
    ws.oddFooter.center.text="Datos de ejemplo ficticios"
    ws.sheet_view.zoomScale=90
    return ws

def encabezado(ws,fila,titulos,col=1):
    for j,t in enumerate(titulos,col):
        c=ws.cell(fila,j,t)
        c.font=Font(name="Calibri",bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor=AZUL)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        c.border=BORDE
    ws.row_dimensions[fila].height=32

def fila(ws,n,valores,col=1,total=False,entrada=(),formatos=None):
    for j,v in enumerate(valores,col):
        c=ws.cell(n,j,v)
        c.border=BORDE
        c.alignment=Alignment(vertical="center",wrap_text=True,
                              horizontal="center" if not isinstance(v,str) or (isinstance(v,str) and v.startswith("=")) else "left")
        c.font=Font(name="Calibri",size=10,bold=total,color="17365D" if total else "222222")
        if isinstance(v,(datetime,date)):
            c.number_format="DD/MM/YYYY HH:MM" if isinstance(v,datetime) else "DD/MM/YYYY"
        elif isinstance(v,(int,float)) and not isinstance(v,bool):
            c.number_format="#,##0" if float(v).is_integer() else "#,##0.00"
        fm=(formatos or {}).get(j)
        if fm: c.number_format=fm
        if total:
            c.fill=PatternFill("solid",fgColor=AZUL_CLARO)
        elif j in entrada:
            c.fill=PatternFill("solid",fgColor="FFF8DC")
            c.font=Font(name="Calibri",size=10,color="0000CC")
        elif (n%2)==1:
            c.fill=PatternFill("solid",fgColor="F5F8FB")
    ws.row_dimensions[n].height=23
    return n

def marcar(ws,rango,texto,fondo="FFC7CE",fuente="9C0006"):
    ws.conditional_formatting.add(rango,CellIsRule(operator="equal",formula=[f'"{texto}"'],
        fill=PatternFill("solid",fgColor=fondo,bgColor=fondo),font=Font(color=fuente,bold=True)))


import re
import sqlite3
import pandas as pd
from openpyxl.chart import BarChart, Reference

def leer_consultas(ruta):
    partes=re.split(r"^-- nombre: (.+)\n",ruta.read_text(encoding="utf-8"),flags=re.M)
    return {partes[i].strip():partes[i+1].strip() for i in range(1,len(partes),2)}

def preparar_base(esquema, semilla):
    con=sqlite3.connect(":memory:")
    con.execute("PRAGMA foreign_keys=ON")
    con.executescript(Path(esquema).read_text(encoding="utf-8"))
    con.executescript(Path(semilla).read_text(encoding="utf-8"))
    con.execute("PRAGMA foreign_keys=ON")
    verificar(con)
    return con

def verificar(con):
    malos=con.execute("""SELECT asiento,debe_centavos,haber_centavos,cantidad_renglones
        FROM v_control_asientos
        WHERE debe_centavos<>haber_centavos OR cantidad_renglones<2""").fetchall()
    if malos:
        raise ValueError(f"Asientos vacíos o desbalanceados: {malos}")
    errores=con.execute("PRAGMA foreign_key_check").fetchall()
    if errores:
        raise ValueError(f"Errores de integridad referencial: {errores}")

def convertido(v):
    if pd.isna(v): return None
    if hasattr(v,"item"): return v.item()
    return v

ANCHOS={
 "Libro diario":[11,14,43,12,30,32,19,19],
 "Libro mayor":[12,30,14,11,43,19,19,23,16],
 "Sumas y saldos":[12,32,21,21,21,21,21],
 "Clientes y proveedores":[17,35,23,27,27,23],
 "Resultado mensual":[18,23,23,23],
 "Plan de cuentas":[15,38,25,20],
}

def main():
    ap=argparse.ArgumentParser(description="Genera libros contables desde SQLite (datos de ejemplo).")
    ap.add_argument("--salida",type=Path,default=BASE_DIR/"Reporte_Sistema_Contable_SQL.xlsx")
    ap.add_argument("--db",type=Path,help="Opcional: guardar además una copia de la base SQLite.")
    args=ap.parse_args()
    if args.db and args.db.exists():
        ap.error(f"La base {args.db} ya existe. Indicá otra ruta o eliminá la copia anterior.")
    if args.db:
        args.db.parent.mkdir(parents=True, exist_ok=True)
    con=preparar_base(BASE_DIR/"esquema.sql",BASE_DIR/"datos_ejemplo.sql")
    consultas=leer_consultas(BASE_DIR/"consultas.sql")
    datos={nombre:pd.read_sql_query(sql,con) for nombre,sql in consultas.items()}
    balance=datos["Sumas y saldos"]
    for a,b in [("Sumas Debe","Sumas Haber"),("Saldo deudor","Saldo acreedor")]:
        if round(float(balance[a].sum()-balance[b].sum()),2)!=0:
            raise ValueError(f"El balance no cuadra: {a} / {b}")

    wb=nuevo_libro()
    resumen=hoja(wb,"Resumen ejecutivo","Sistema contable SQL — Resumen ejecutivo",
                 ["Indicador","Importe / resultado","Detalle"],[43,25,75])
    fines={}
    for nombre,df in datos.items():
        cols=list(df.columns)
        ws=hoja(wb,nombre,f"{nombre} — Distribuidora Horizonte Ficticia",cols,ANCHOS[nombre])
        dinero=[j for j,c in enumerate(cols,1) if c in
                ["Debe","Haber","Saldo acumulado según naturaleza","Sumas Debe","Sumas Haber",
                 "Saldo deudor","Saldo acreedor","Facturado (neto de notas de crédito)",
                 "Cobrado, pagado o acreditado","Saldo pendiente","Ingresos","Costos y gastos","Resultado del mes"]]
        for i,rec in enumerate(df.itertuples(index=False,name=None),5):
            vals=[convertido(v) for v in rec]
            for j,c in enumerate(cols):
                if c=="Fecha" and vals[j]: vals[j]=date.fromisoformat(vals[j])
            fila(ws,i,vals,formatos={j:FMT_ARS for j in dinero})
            for j,c in enumerate(cols,1):
                if c=="Asiento": ws.cell(i,j).number_format="0"
        fin=4+len(df)
        fines[nombre]=fin
        ws.auto_filter.ref=f"A4:{get_column_letter(len(cols))}{fin}"
        if nombre in ["Libro diario","Libro mayor","Sumas y saldos","Resultado mensual"]:
            vals=[None]*len(cols); vals[0]="TOTAL"
            for j in dinero:
                if nombre=="Libro mayor" and j==8: continue
                L=get_column_letter(j)
                vals[j-1]=f"=SUM({L}5:{L}{fin})"
            fila(ws,fin+1,vals,total=True,formatos={j:FMT_ARS for j in dinero})

    b=fines["Sumas y saldos"]
    c=fines["Clientes y proveedores"]
    m=fines["Resultado mensual"]
    cantidad=int(con.execute("SELECT COUNT(*) FROM asientos").fetchone()[0])
    filas=[
      ("Cantidad de asientos",cantidad,"Período: octubre y noviembre de 2026","0"),
      ("Total Debe",f"='Sumas y saldos'!D{b+1}","Suma de todos los débitos",FMT_ARS),
      ("Total Haber",f"='Sumas y saldos'!E{b+1}","Suma de todos los créditos",FMT_ARS),
      ("Diferencia Debe − Haber","=ROUND(B6-B7,2)","Debe ser igual a cero: control de partida doble",FMT_ARS),
      ("Control de saldos",f"=ROUND('Sumas y saldos'!F{b+1}-'Sumas y saldos'!G{b+1},2)","Diferencia entre saldos deudores y acreedores",FMT_ARS),
      ("Caja y bancos", "='Sumas y saldos'!F5-'Sumas y saldos'!G5+'Sumas y saldos'!F6-'Sumas y saldos'!G6","Cuentas 1.1.01 y 1.1.02",FMT_ARS),
      ("Total a cobrar a clientes",f"=SUMIF('Clientes y proveedores'!A5:A{c},\"Cliente\",'Clientes y proveedores'!F5:F{c})","Saldo de Deudores por ventas",FMT_ARS),
      ("Total a pagar a proveedores",f"=SUMIF('Clientes y proveedores'!A5:A{c},\"Proveedor\",'Clientes y proveedores'!F5:F{c})","Saldo de Proveedores",FMT_ARS),
      ("Resultado del período",f"='Resultado mensual'!D{m+1}","Ingresos menos costos y gastos, antes de impuestos sobre las ganancias",FMT_ARS),
    ]
    for i,(a,v,d,fm) in enumerate(filas,5):
        fila(resumen,i,[a,v,d],formatos={2:fm})
    ch=BarChart()
    ch.type="col"; ch.title="Ingresos y costos por mes (datos de ejemplo)"
    ch.y_axis.title="Pesos"; ch.x_axis.title=None
    ch.add_data(Reference(wb["Resultado mensual"],min_col=2,max_col=3,min_row=4,max_row=m),titles_from_data=True)
    ch.set_categories(Reference(wb["Resultado mensual"],min_col=1,min_row=5,max_row=m))
    ch.width=25; ch.height=10
    resumen.add_chart(ch,"A16")
    args.salida.parent.mkdir(parents=True,exist_ok=True)
    wb.save(args.salida)
    if args.db:
        with sqlite3.connect(args.db) as destino:
            con.backup(destino)
    con.close()
    print(f"Reporte generado: {args.salida} ({cantidad} asientos equilibrados)")

if __name__=="__main__":
    main()
