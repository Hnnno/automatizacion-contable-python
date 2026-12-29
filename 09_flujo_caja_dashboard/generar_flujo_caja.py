"""09 · Proyecto del portafolio de Gabriel Juarez. Utiliza datos de ejemplo ficticios."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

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


import random
from openpyxl.chart.series import DataPoint

random.seed(27)
MESES=["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
ING=[("Cobros de ventas en local",5200000),("Cobros de ventas online",2100000),
     ("Cobros de clientes mayoristas",1800000),("Otros cobros",150000)]
EGR=[("Mercaderías",4100000),("Sueldos y cargas sociales",2100000),("Alquiler",550000),
     ("Servicios",240000),("Impuestos y tasas",570000),("Logística y otros gastos",300000),
     ("Inversiones en equipamiento",0)]
EST=[.88,.90,1.02,.96,1,1.05,1.12,1,.98,1.02,1.12,1.35]
NOTA=("DATOS DE EJEMPLO ficticios · Comercio Horizonte Ficticio S.R.L. · Escenario demostrativo 2026. "
      "Enero a septiembre: reales simulados; octubre a diciembre: proyectados. Celdas amarillas: editables.")

wb=nuevo_libro()
cols=["Categoría"]+[f"{m} 2026" for m in MESES]+["Total anual"]
widths=[33]+[15]*12+[18]
L=lambda n:get_column_letter(n)
C=[L(i) for i in range(2,14)]
wb.calculation.fullCalcOnLoad=True

dash=hoja(wb,"Tablero","Tablero de flujo de caja — 2026",
 ["Mes","Ingresos presupuesto","Egresos presupuesto","Ingresos actualizados","Egresos actualizados",
  "Flujo neto actualizado","Saldo acumulado presupuesto","Saldo acumulado actualizado"],
 [29,21,21,21,21,21,24,24],NOTA)
flow=hoja(wb,"Flujo de caja","Flujo de caja mensual — real y proyectado",cols,widths,NOTA)
pres=hoja(wb,"Presupuesto","Presupuesto de caja — 12 meses",cols,widths,NOTA)
real=hoja(wb,"Real","Movimientos reales de caja — datos de ejemplo",cols,widths,NOTA)
comp=hoja(wb,"Presupuesto vs Real","Presupuesto vs. real — meses cerrados",
 ["Tipo","Categoría","Presupuesto a la fecha","Real a la fecha","Desvío (real − presupuesto)","Desvío %","Impacto en caja","Estado"],
 [16,34,24,24,26,16,24,20],NOTA)
par=hoja(wb,"Parámetros y uso","Parámetros e instrucciones",
 ["Mes / parámetro","Cerrado (Sí/No)","Instrucciones"],[29,21,110],NOTA)

fila(par,5,["Saldo inicial de caja",3500000,"Saldo disponible al 1 de enero de 2026. Importe ficticio."],entrada=(2,),formatos={2:FMT_MIL})
fila(par,6,["Saldo mínimo deseado",2500000,"Umbral editable para alertar meses con poca disponibilidad de caja."],entrada=(2,),formatos={2:FMT_MIL})
encabezado(par,8,["Mes","Cerrado (Sí/No)","Instrucciones"])
for i,m in enumerate(MESES):
    fila(par,9+i,[f"{m} 2026","Sí" if i<9 else "No",
         "El flujo actualizado usa los reales únicamente si el mes está marcado como cerrado." if i==0 else
         "Cerrá los meses en orden. Para cerrar un mes, completá todos sus valores reales; usá 0 si no hubo movimientos." if i==1 else ""],
         entrada=(2,))
dv=DataValidation(type="list",formula1='"Sí,No"',allow_blank=False)
dv.showErrorMessage=True;dv.error="Seleccioná Sí o No.";par.add_data_validation(dv);dv.add("B9:B20")
instr=[
 "Editá los importes amarillos de Presupuesto y Real. Ingresá todos los egresos como números positivos.",
 "La comparación Presupuesto vs Real incluye solamente los meses cerrados, para no mezclar períodos distintos.",
 "Impacto en caja: positivo es favorable. En ingresos equivale a real − presupuesto; en egresos, a presupuesto − real.",
 "Flujo neto del mes = ingresos − egresos. Saldo acumulado = saldo del mes anterior + flujo neto.",
 "El total anual de saldos no suma los meses: muestra el saldo inicial de enero o el saldo final de diciembre.",
 "Es una proyección simplificada sobre base de caja; no incorpora inflación, créditos ni ajustes por tipo de cambio.",
]
for i,t in enumerate(instr,22):
    par.merge_cells(start_row=i,start_column=1,end_row=i,end_column=3)
    par.cell(i,1,t);par.cell(i,1).alignment=Alignment(wrap_text=True,vertical="center")
    par.row_dimensions[i].height=25

# Filas comunes a las tres matrices.
# 5 ingresos; 6-9 categorías; 10 total ingresos
# 11 egresos; 12-18 categorías; 19 total egresos
# 21 saldo inicial; 22 flujo neto; 23 saldo acumulado; 24 alerta; 25 estado
RI=list(range(6,10)); RE=list(range(12,19))
saldo="'Parámetros y uso'!$B$5"
minimo="'Parámetros y uso'!$B$6"

def red(x): return int(round(x/1000)*1000)

for ws in [pres,real,flow]:
    for r,label in [(5,"INGRESOS"),(11,"EGRESOS")]:
        fila(ws,r,[label]+[None]*13,total=True)
        for cel in ws[r]:
            cel.fill=PatternFill("solid",fgColor="BDD3EA")
    cats=[(6+i,x[0]) for i,x in enumerate(ING)]+[(12+i,x[0]) for i,x in enumerate(EGR)]
    for tipo,lista,base in [(1,ING,6),(-1,EGR,12)]:
        for i,(cat,monto) in enumerate(lista):
            r=base+i
            vals=[cat]
            for m in range(12):
                c=C[m]
                b=monto*(EST[m] if tipo==1 else 1+.008*m)
                if tipo==1 and cat=="Otros cobros": b=monto
                if cat=="Mercaderías": b=monto*EST[m]
                if cat=="Sueldos y cargas sociales" and m in (5,11): b+=850000
                if cat=="Inversiones en equipamiento": b={1:1600000,7:2200000,10:1400000}.get(m,0)
                b=red(b)
                factor=random.uniform(.91,1.08)
                if ws is pres: v=b
                elif ws is real: v=red(b*factor) if m<9 else None
                else:
                    v=f"=IF('Parámetros y uso'!$B{9+m}=\"Sí\",N(Real!{c}{r}),Presupuesto!{c}{r})"
                vals.append(v)
            vals.append(f"=SUM(B{r}:M{r})")
            fila(ws,r,vals,entrada=tuple(range(2,14)) if ws is not flow else (),
                 formatos={j:FMT_MIL for j in range(2,15)})
    for r,label,a,b in [(10,"Total de ingresos",6,9),(19,"Total de egresos",12,18)]:
        fila(ws,r,[label]+[f"=SUM({L(j)}{a}:{L(j)}{b})" for j in range(2,15)],
             total=True,formatos={j:FMT_MIL for j in range(2,15)})
    formula_rows={
      21:"Saldo inicial",22:"Flujo neto del mes",23:"Saldo acumulado",24:"Alerta de liquidez"}
    for r,label in formula_rows.items():
        if ws is real and r!=22: continue
        vals=[label]
        for m in range(12):
            c=C[m]
            if r==21: v="="+saldo if m==0 else f"={C[m-1]}23"
            elif r==22: v=f"={c}10-{c}19"
            elif r==23: v=f"={c}21+{c}22"
            else: v=f'=IF({c}23<0,"Déficit",IF({c}23<{minimo},"Atención","OK"))'
            vals.append(v)
        if r==21: vals.append("=B21")
        elif r==22: vals.append("=SUM(B22:M22)")
        elif r==23: vals.append("=M23")
        else: vals.append("")
        fila(ws,r,vals,total=r in (22,23),formatos={j:FMT_MIL for j in range(2,15)})
    if ws is flow:
        fila(ws,25,["Estado del mes"]+[f"=IF('Parámetros y uso'!$B{9+m}=\"Sí\",\"Real\",\"Proyectado\")" for m in range(12)]+["Actualizado"])
    elif ws is real:
        fila(ws,25,["Estado del mes"]+[f"=IF('Parámetros y uso'!$B{9+m}=\"Sí\",\"Cerrado\",\"Pendiente\")" for m in range(12)]+[""])
    if ws is not real:
        for texto,fondo,fuente in [("OK","C6EFCE","006100"),("Atención","FFEB9C","9C5700"),("Déficit","FFC7CE","9C0006")]:
            marcar(ws,"B24:M24",texto,fondo,fuente)
        ws.conditional_formatting.add("B23:N23",CellIsRule(operator="lessThan",formula=["0"],
            fill=PatternFill("solid",fgColor="FFC7CE"),font=Font(color="9C0006",bold=True)))
    else:
        ws["A27"]="Los meses pendientes quedan vacíos. El total de esta hoja suma únicamente los valores reales cargados."
        ws.merge_cells("A27:N27")
    if ws in (pres,real):
        d=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
        d.showErrorMessage=True;d.error="Ingresá un importe mayor o igual a cero."
        ws.add_data_validation(d);d.add("B6:M9");d.add("B12:M18")
    ws.freeze_panes="B5"
    ws.row_dimensions[2].height=26
    for r in range(5,24):
        if ws.cell(r,14).value is not None:
            ws.cell(r,14).font=Font(name="Calibri",size=10,bold=True,color="17365D")

# Comparación: suma cada mes cerrado por separado.
def cierre(ws,r):
    return "+".join(
      f"IF('Parámetros y uso'!$B{9+m}=\"Sí\",N({ws}!{c}{r}),0)" for m,c in enumerate(C))

r=5
for tipo,lista,base in [("Ingreso",ING,6),("Egreso",EGR,12)]:
    for i,(cat,_) in enumerate(lista):
        src=base+i
        impacto=f"=D{r}-C{r}" if tipo=="Ingreso" else f"=C{r}-D{r}"
        fila(comp,r,[tipo,cat,"="+cierre("Presupuesto",src),"="+cierre("Real",src),
             f"=D{r}-C{r}",f'=IF(C{r}=0,"n/d",E{r}/C{r})',impacto,
             f'=IF(G{r}<-0.005,"Desfavorable",IF(G{r}>0.005,"Favorable","En línea"))'],
             formatos={3:FMT_MIL,4:FMT_MIL,5:FMT_MIL,6:'+0.0%;-0.0%;0.0%',7:FMT_MIL})
        r+=1
# ingresos 5-8, egresos 9-15
fila(comp,17,["Ingreso","Total de ingresos","=SUM(C5:C8)","=SUM(D5:D8)","=D17-C17",'=IF(C17=0,"n/d",E17/C17)',"=SUM(G5:G8)",
 '=IF(G17<0,"Desfavorable",IF(G17>0,"Favorable","En línea"))'],total=True,formatos={3:FMT_MIL,4:FMT_MIL,5:FMT_MIL,6:'+0.0%;-0.0%;0.0%',7:FMT_MIL})
fila(comp,18,["Egreso","Total de egresos","=SUM(C9:C15)","=SUM(D9:D15)","=D18-C18",'=IF(C18=0,"n/d",E18/C18)',"=SUM(G9:G15)",
 '=IF(G18<0,"Desfavorable",IF(G18>0,"Favorable","En línea"))'],total=True,formatos={3:FMT_MIL,4:FMT_MIL,5:FMT_MIL,6:'+0.0%;-0.0%;0.0%',7:FMT_MIL})
fila(comp,19,["Neto","Flujo neto","=C17-C18","=D17-D18","=D19-C19",'=IF(C19=0,"n/d",E19/ABS(C19))',"=G17+G18",
 '=IF(G19<0,"Desfavorable",IF(G19>0,"Favorable","En línea"))'],total=True,formatos={3:FMT_MIL,4:FMT_MIL,5:FMT_MIL,6:'+0.0%;-0.0%;0.0%',7:FMT_MIL})
marcar(comp,"H5:H19","Favorable","C6EFCE","006100")
marcar(comp,"H5:H19","Desfavorable","FFC7CE","9C0006")

# Tablero: indicadores arriba y detalle mensual debajo.
for cel in dash[4]:
    cel.value=None;cel.fill=PatternFill(fill_type=None);cel.border=Border()
kpis=[
 (1,"Saldo final anual","='Flujo de caja'!N23"),
 (3,"Ingresos anuales","='Flujo de caja'!N10"),
 (5,"Egresos anuales","='Flujo de caja'!N19"),
 (7,"Impacto acumulado vs. presupuesto","='Presupuesto vs Real'!G19"),
]
for col,label,v in kpis:
    dash.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1)
    dash.merge_cells(start_row=5,start_column=col,end_row=5,end_column=col+1)
    for rr in (4,5):
        for cc in (col,col+1):
            cel=dash.cell(rr,cc)
            cel.fill=PatternFill("solid",fgColor=AZUL if rr==4 else AZUL_CLARO)
            cel.border=BORDE
            cel.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            cel.font=Font(name="Calibri",bold=True,size=11 if rr==4 else 18,color="FFFFFF" if rr==4 else AZUL)
    dash.cell(4,col,label);dash.cell(5,col,v).number_format=FMT_MIL
dash.row_dimensions[4].height=25;dash.row_dimensions[5].height=36

encabezado(dash,7,["Mes","Ingresos presupuesto","Egresos presupuesto","Ingresos actualizados","Egresos actualizados",
 "Flujo neto actualizado","Saldo acumulado presupuesto","Saldo acumulado actualizado"])
for m in range(12):
    c=C[m]
    fila(dash,8+m,[f"='Flujo de caja'!{c}4",
      f"=Presupuesto!{c}10",f"=Presupuesto!{c}19",
      f"='Flujo de caja'!{c}10",f"='Flujo de caja'!{c}19",f"='Flujo de caja'!{c}22",
      f"=Presupuesto!{c}23",f"='Flujo de caja'!{c}23"],
      formatos={j:FMT_MIL for j in range(2,9)})
fila(dash,20,["Total / saldo final"]+[f"=SUM({L(j)}8:{L(j)}19)" for j in range(2,7)]+["=G19","=H19"],
 total=True,formatos={j:FMT_MIL for j in range(2,9)})
dash.merge_cells("A21:H21")
dash["A21"]='="Meses cerrados: "&COUNTIF(\'Parámetros y uso\'!B9:B20,"Sí")&" de 12  |  Meses en atención: "&COUNTIF(\'Flujo de caja\'!B24:M24,"Atención")&"  |  Meses con déficit: "&COUNTIF(\'Flujo de caja\'!B24:M24,"Déficit")&"  |  Valores actualizados = reales de meses cerrados + presupuesto de meses pendientes."'
dash["A21"].alignment=Alignment(wrap_text=True,vertical="center")
dash.row_dimensions[21].height=30
dash.freeze_panes="A4"

def colores(ch,paleta):
    for s,color in zip(ch.series,paleta):
        s.graphicalProperties.solidFill=color
        s.graphicalProperties.line.solidFill=color
    ch.x_axis.delete=False;ch.y_axis.delete=False
    ch.y_axis.numFmt='#,##0'
    ch.legend.position="b"

ch=BarChart();ch.type="col";ch.grouping="clustered"
ch.title="Ingresos y egresos actualizados por mes"
ch.add_data(Reference(dash,min_col=4,max_col=5,min_row=7,max_row=19),titles_from_data=True)
ch.set_categories(Reference(dash,min_col=1,min_row=8,max_row=19))
colores(ch,["1F4E78","ED7D31"]);ch.width=22;ch.height=10.5
dash.add_chart(ch,"A23")

ln=LineChart();ln.title="Saldo acumulado: presupuesto y actualizado"
ln.add_data(Reference(dash,min_col=7,max_col=8,min_row=7,max_row=19),titles_from_data=True)
ln.set_categories(Reference(dash,min_col=1,min_row=8,max_row=19))
colores(ln,["A5A5A5","1F4E78"])
for s in ln.series:
    s.graphicalProperties.line.width=28000;s.smooth=False
ln.width=22;ln.height=10.5
dash.add_chart(ln,"E23")

bc=BarChart();bc.type="bar";bc.grouping="clustered"
bc.title="Egresos por categoría — meses cerrados"
# La orientación de datos por columnas solo toma filas contiguas: construir un bloque auxiliar visible.
encabezado(comp,23,["Categoría","Presupuesto","Real"])
for i in range(7):
    fila(comp,24+i,[f"=B{9+i}",f"=C{9+i}",f"=D{9+i}"],formatos={2:FMT_MIL,3:FMT_MIL})
bc.add_data(Reference(comp,min_col=2,max_col=3,min_row=23,max_row=30),titles_from_data=True)
bc.set_categories(Reference(comp,min_col=1,min_row=24,max_row=30))
colores(bc,["9DC3E6","1F4E78"]);bc.width=44;bc.height=11
dash.add_chart(bc,"A45")

# Distribución anual de ingresos
encabezado(dash,68,["Categoría de ingresos","Total anual actualizado"])
for i in range(4):
    fila(dash,69+i,[f"='Flujo de caja'!A{6+i}",f"='Flujo de caja'!N{6+i}"],formatos={2:FMT_MIL})
dash.column_dimensions["A"].width=32
from openpyxl.chart import PieChart
pie=PieChart();pie.title="Composición anual de ingresos actualizados"
pie.add_data(Reference(dash,min_col=2,min_row=68,max_row=72),titles_from_data=True)
pie.set_categories(Reference(dash,min_col=1,min_row=69,max_row=72))
for i,color in enumerate(["1F4E78","5B9BD5","9DC3E6","ED7D31"]):
    pt=DataPoint(idx=i);pt.graphicalProperties.solidFill=color;pie.series[0].dPt.append(pt)
pie.dataLabels=DataLabelList();pie.dataLabels.showPercent=True
pie.dataLabels.showVal=False;pie.dataLabels.showCatName=False;pie.dataLabels.showSerName=False
pie.dataLabels.showLegendKey=False
pie.width=22;pie.height=10
dash.add_chart(pie,"D68")
dash.print_area="A1:H89"
dash.print_title_rows=None
for ws in [pres,real,flow,comp,par]:
    ws.page_setup.fitToHeight=1
wb.active=0
wb.save(BASE_DIR/"09_Flujo_Caja_Dashboard.xlsx")
print("09 generado")
