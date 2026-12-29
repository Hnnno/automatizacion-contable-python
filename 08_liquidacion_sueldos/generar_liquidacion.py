"""08 · Proyecto del portafolio de Gabriel Juarez. Utiliza datos de ejemplo ficticios."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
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


from openpyxl.workbook.defined_name import DefinedName

def absolute(col, row):
    return "$"+col+"$"+str(row)

NOTA=("DATOS DE EJEMPLO ficticios. Porcentajes referenciales; plantilla simplificada, sin reglas específicas de convenios. "
      "No reemplaza un recibo oficial. Celdas amarillas con texto azul: editables.")

wb=nuevo_libro()
liq=hoja(wb,"Liquidación","Liquidación de sueldos simplificada",
 ["Legajo","Empleado","Puesto","CUIL ficticio","Sueldo básico mensual","Años de antigüedad",
  "Horas extra 50%","Horas extra 100%","¿Conserva presentismo?","Otros descuentos",
  "Básico","Antigüedad","Presentismo","Horas extra","Total bruto",
  "Jubilación","Obra social","PAMI / Ley 19.032","Total aportes","Otros descuentos aplicados","Sueldo neto"],
 [10,23,22,21,17,12,12,12,14,16,16,16,16,16,17,16,16,16,16,17,18],NOTA)
rec=hoja(wb,"Recibo","Recibo de haberes — modelo demostrativo",
 ["Código","Concepto","Unidad / referencia","Haberes","Descuentos"],
 [13,58,30,22,22],NOTA)
par=hoja(wb,"Parámetros","Parámetros de liquidación",
 ["Parámetro","Valor","Criterio utilizado"],[43,32,105],NOTA)
res=hoja(wb,"Resumen","Resumen de liquidación de sueldos",
 ["Concepto","Importe","Detalle"],[43,24,90],NOTA)

parametros=[
 ("Empresa","Comercio Horizonte Ficticio S.R.L.", "Empresa ficticia","texto"),
 ("CUIT de la empresa","XX-00000100-X","Identificador ficticio","texto"),
 ("Período","Noviembre 2026","Período mensual de ejemplo","texto"),
 ("Jubilación",.11,"Aporte del empleado. Fuente: Argentina.gob.ar, Tributos vigentes al 30/06/2026.","pct"),
 ("Obra social",.03,"Aporte del empleado, incluida la distribución al Fondo Solidario de Redistribución.","pct"),
 ("PAMI / Ley 19.032",.03,"Aporte del empleado al INSSJP.","pct"),
 ("Antigüedad por año",.01,"Supuesto de ejemplo: 1% del básico por cada año completo. Depende del convenio.","pct"),
 ("Presentismo",1/12,"Supuesto de ejemplo: un doceavo de básico + antigüedad, si se indica Sí. Depende del convenio.","pct"),
 ("Divisor de horas mensuales",200,"Supuesto editable para calcular el valor hora.","num"),
 ("Recargo horas extra normales",.5,"Valor hora × (1 + recargo). Referencial.","pct"),
 ("Recargo horas extra especiales",1,"Valor hora × (1 + recargo), por ejemplo feriados. Referencial.","pct"),
 ("Fuente oficial","https://www.argentina.gob.ar/sites/default/files/tributos_vigentes_-_periodo_al_30.06.2026.pdf",
  "Consultada el 29/12/2026. Revisar la normativa vigente antes de usar la plantilla.","texto"),
]
nombres=["Empresa","CuilEmpresa","Periodo","TasaJub","TasaOS","TasaPAMI","TasaAnt","TasaPres","Divisor","Rec50","Rec100","Fuente"]
for i,(a,b,c,t) in enumerate(parametros,5):
    fm={2:{"pct":"0.00%","num":"0","texto":"General"}[t]}
    fila(par,i,[a,b,c],entrada=(() if i==16 else (2,)),formatos=fm)
    par.row_dimensions[i].height=28
    if i<16:
        wb.defined_names.add(DefinedName(nombres[i-5],attr_text="Parámetros!"+absolute("B",i)))
par["B16"].hyperlink=par["B16"].value
par["B16"].value="Tributos vigentes al 30/06/2026"
par["B16"].font=Font(name="Calibri",size=10,color="0563C1",underline="single")
notas=[
 "Los porcentajes son referenciales. Esta plantilla es simplificada y no aplica reglas específicas de ningún convenio.",
 "Todos los haberes del ejemplo se consideran remunerativos. No incluye topes de base imponible, SAC, vacaciones, Ganancias ni contribuciones patronales.",
 "Valor hora = (básico + antigüedad) / divisor mensual. Los aportes se calculan sobre el total bruto.",
 "Cada concepto se redondea a dos decimales. Otros descuentos es un importe opcional que no puede superar el bruto menos los aportes.",
 "Para agregar un empleado, completá una de las filas disponibles en Liquidación con un legajo único. Poné cero en las horas o descuentos que no correspondan.",
 "Si dejás un legajo vacío, la fila no se calcula. No copies legajos duplicados.",
]
for i,n in enumerate(notas,18):
    par.merge_cells(start_row=i,start_column=1,end_row=i,end_column=3)
    par.cell(i,1,n).alignment=Alignment(wrap_text=True,vertical="center")
    par.row_dimensions[i].height=25

empleados=[
 (101,"Empleada Ejemplo 01","Administración",1100000,3,4,0,"Sí",15000),
 (102,"Empleado Ejemplo 02","Ventas",980000,1,8,2,"Sí",0),
 (103,"Empleada Ejemplo 03","Caja",950000,0,0,0,"No",0),
 (104,"Empleado Ejemplo 04","Depósito",1050000,6,10,4,"Sí",20000),
 (105,"Empleada Ejemplo 05","Supervisión",1450000,8,2,0,"Sí",0),
 (106,"Empleado Ejemplo 06","Ventas",990000,2,0,3,"No",0),
 (107,"Empleada Ejemplo 07","Recepción",1000000,4,3,0,"Sí",0),
 (108,"Empleado Ejemplo 08","Depósito",1020000,1,6,0,"Sí",0),
]
ini=5; fin=24; tot=25
for k,r in enumerate(range(ini,fin+1)):
    if k<len(empleados):
        leg,nom,pue,bas,ant,h50,h100,pres,otros=empleados[k]
        ent=[leg,nom,pue,f"XX-{k+1:08d}-X",bas,ant,h50,h100,pres,otros]
    else:
        ent=[None]*10
    def f(expr): return f'=IF(A{r}="","",{expr})'
    calc=[
      f(f"ROUND(E{r},2)"),
      f(f"ROUND(K{r}*F{r}*TasaAnt,2)"),
      f(f'IF(I{r}="Sí",ROUND((K{r}+L{r})*TasaPres,2),0)'),
      f(f"ROUND((K{r}+L{r})/Divisor*(G{r}*(1+Rec50)+H{r}*(1+Rec100)),2)"),
      f(f"SUM(K{r}:N{r})"),
      f(f"ROUND(O{r}*TasaJub,2)"),
      f(f"ROUND(O{r}*TasaOS,2)"),
      f(f"ROUND(O{r}*TasaPAMI,2)"),
      f(f"SUM(P{r}:R{r})"),
      f(f"ROUND(J{r},2)"),
      f(f"O{r}-S{r}-T{r}"),
    ]
    formats={j:FMT_ARS for j in [5]+list(range(10,22))}
    formats.update({1:"0",6:"0",7:"0.0",8:"0.0"})
    fila(liq,r,ent+calc,entrada=tuple(range(1,11)),formatos=formats)

totals=[None]*21
totals[1]="TOTALES"
for j in [7,8,10]+list(range(11,22)):
    L=get_column_letter(j)
    totals[j-1]=f"=SUM({L}{ini}:{L}{fin})"
fila(liq,tot,totals,total=True,formatos={**{j:FMT_ARS for j in [10]+list(range(11,22))},7:"0.0",8:"0.0"})
liq.freeze_panes="C5"
liq.auto_filter.ref=f"A4:U{fin}"
liq.row_dimensions[4].height=44
liq.row_dimensions[2].height=25
for ws in [rec,par,res]: ws.row_dimensions[2].height=36

dv=DataValidation(type="list",formula1='"Sí,No"',allow_blank=True)
dv.errorTitle="Valor no válido";dv.error="Seleccioná Sí o No.";dv.showErrorMessage=True
liq.add_data_validation(dv);dv.add(f"I{ini}:I{fin}")
for rango,tipo in [(f"E{ini}:H{fin}","decimal"),(f"J{ini}:J{fin}","decimal"),(f"A{ini}:A{fin}","whole")]:
    d=DataValidation(type=tipo,operator="greaterThanOrEqual",formula1="0",allow_blank=True)
    d.showErrorMessage=True;d.errorTitle="Valor no válido";d.error="Ingresá un número mayor o igual a cero."
    liq.add_data_validation(d);d.add(rango)
legajos="Liquidación!$A$5:$A$24"
dup=DataValidation(type="custom",formula1="COUNTIF($A$5:$A$24,A5)=1",allow_blank=True)
dup.showErrorMessage=True;dup.error="El legajo ya existe."
liq.add_data_validation(dup);dup.add(f"A{ini}:A{fin}")
liq.conditional_formatting.add(f"U{ini}:U{fin}",CellIsRule(operator="lessThan",formula=["0"],
 fill=PatternFill("solid",fgColor="FFC7CE"),font=Font(color="9C0006",bold=True)))

for c in rec[4]:
    c.value=None;c.fill=PatternFill(fill_type=None);c.border=Border()

def buscar(col):
    return '=IFERROR(INDEX(Liquidación!'+absolute(col,5)+':'+absolute(col,24)+',MATCH(Recibo!$C$4,'+legajos+',0)),"Legajo no encontrado")'

info=[
 (4,"Seleccioná el legajo →",101,"Elegí un legajo de la lista"),
 (5,"Empleador","=Empresa","=CuilEmpresa"),
 (6,"Empleado",buscar("B"),"=Periodo"),
 (7,"Puesto / CUIL ficticio",buscar("C"),buscar("D")),
 (8,"Antigüedad (años)",buscar("F"),"Modelo sin validez legal"),
]
for r,a,b,c in info:
    rec.cell(r,2,a); rec.cell(r,3,b); rec.cell(r,4,c)
    rec.merge_cells(start_row=r,start_column=4,end_row=r,end_column=5)
    for j in range(2,6):
        cel=rec.cell(r,j)
        cel.border=BORDE
        cel.alignment=Alignment(vertical="center",horizontal="left" if j!=3 else "center",wrap_text=True)
        cel.font=Font(name="Calibri",size=11,bold=(j==2))
    rec.row_dimensions[r].height=27
rec["C4"].fill=PatternFill("solid",fgColor="FFF8DC")
rec["C4"].font=Font(name="Calibri",size=12,bold=True,color="0000CC")
d=DataValidation(type="list",formula1="="+legajos,allow_blank=False)
d.showErrorMessage=True;d.errorTitle="Legajo no válido";d.error="Seleccioná un legajo de la lista."
rec.add_data_validation(d);d.add("C4")
rec.freeze_panes="A4"

encabezado(rec,10,["Código","Concepto","Unidad / referencia","Haberes","Descuentos"])
conceptos=[
 ("H01","Sueldo básico","Mensual","K",4),
 ("H02","Antigüedad",'=TEXT(TasaAnt,"0.00%")&" por año"',"L",4),
 ("H03","Presentismo",'=IF('+buscar("I")[1:]+'="Sí","Corresponde","No corresponde")',"M",4),
 ("X50","Horas extra","",None,4),
 ("X100","Horas extra","",None,4),
 ("D01","Jubilación",'=TEXT(TasaJub,"0.00%")&" del bruto"',"P",5),
 ("D02","Obra social",'=TEXT(TasaOS,"0.00%")&" del bruto"',"Q",5),
 ("D03","PAMI / Ley 19.032",'=TEXT(TasaPAMI,"0.00%")&" del bruto"',"R",5),
 ("D04","Otros descuentos","Importe informado","T",5),
]
for i,(cod,nom,uni,col,dest) in enumerate(conceptos,11):
    vals=[cod,nom,uni,None,None]
    if col:
        vals[dest-1]=buscar(col)
    elif cod=="X50":
        vals[1]='="Horas extra con recargo del "&TEXT(Rec50,"0%")'
        vals[2]=f'=IF(ISNUMBER({buscar("G")[1:]}),TEXT({buscar("G")[1:]},"0.00")&" horas","")'
        vals[3]=f'=IFERROR(ROUND(({buscar("K")[1:]}+{buscar("L")[1:]})/Divisor*{buscar("G")[1:]}*(1+Rec50),2),"")'
    else:
        vals[1]='="Horas extra con recargo del "&TEXT(Rec100,"0%")'
        vals[2]=f'=IF(ISNUMBER({buscar("H")[1:]}),TEXT({buscar("H")[1:]},"0.00")&" horas","")'
        vals[3]=f'=IFERROR({buscar("N")[1:]}-D14,"")'
    fila(rec,i,vals,formatos={4:FMT_ARS,5:FMT_ARS})
    rec.row_dimensions[i].height=27
fila(rec,20,["","Totales","", "=SUM(D11:D19)","=SUM(E11:E19)"],total=True,formatos={4:FMT_ARS,5:FMT_ARS})
rec.merge_cells("B22:C22");rec.merge_cells("D22:E22")
rec["B22"]="NETO A PERCIBIR"
rec["D22"]='=IF(COUNTIF('+legajos+',C4)=0,"Legajo no encontrado",ROUND(D20-E20,2))'
rec["D22"].number_format=FMT_ARS
for j in range(2,6):
    c=rec.cell(22,j);c.fill=PatternFill("solid",fgColor=AZUL)
    c.font=Font(name="Calibri",bold=True,size=14,color="FFFFFF")
    c.alignment=Alignment(horizontal="center",vertical="center")
rec.row_dimensions[22].height=36

rec.merge_cells("B24:E24")
rec["B24"]=f'=IF(COUNTIF({legajos},C4)=0,"",IF(ROUND(D22-{buscar("U")[1:]},2)=0,"Control: el neto coincide con la liquidación","Control: revisar diferencia con la liquidación"))'
rec.merge_cells("B26:E26")
rec["B26"]="Documento demostrativo con datos de ejemplo. No válido como recibo de sueldo."
rec["B26"].font=Font(italic=True,color="9C0006")
rec.merge_cells("B30:C30");rec.merge_cells("D30:E30")
rec["B30"]="Firma del empleador";rec["D30"]="Firma del empleado"
for addr in ["B30","D30"]:
    rec[addr].alignment=Alignment(horizontal="center",vertical="top")
for addr in ["B30","C30","D30","E30"]:
    rec[addr].border=Border(top=Side(style="thin",color="808080"))
rec.page_setup.orientation="portrait"
rec.page_setup.fitToHeight=1
rec.print_area="A1:E30"
rec.print_title_rows=None

resumen=[
 ("Cantidad de empleados",f"=COUNTA(Liquidación!A{ini}:A{fin})","=Periodo","0"),
 ("Total bruto",f"=Liquidación!O{tot}","Básico + antigüedad + presentismo + horas extra",FMT_ARS),
 ("Jubilación",f"=Liquidación!P{tot}","Aporte retenido al empleado",FMT_ARS),
 ("Obra social",f"=Liquidación!Q{tot}","Aporte retenido al empleado",FMT_ARS),
 ("PAMI / Ley 19.032",f"=Liquidación!R{tot}","Aporte retenido al empleado",FMT_ARS),
 ("Total de aportes","=SUM(B7:B9)","Suma de los tres aportes",FMT_ARS),
 ("Otros descuentos",f"=Liquidación!T{tot}","Descuentos adicionales informados",FMT_ARS),
 ("Total neto a pagar",f"=Liquidación!U{tot}","Total bruto menos aportes y otros descuentos",FMT_ARS),
 ("Control de liquidación",'=IF(AND(ROUND(B6-B10-B11-B12,2)=0,COUNTIF(Liquidación!U5:U24,"<0")=0),"OK","Revisar")',
  "Verifica el cuadre y detecta sueldos netos negativos","General"),
]
for i,(a,b,c,fm) in enumerate(resumen,5):
    fila(res,i,[a,b,c],total=(i==12),formatos={2:fm})
marcar(res,"B13","OK","C6EFCE","006100")
marcar(res,"B13","Revisar")
res.merge_cells("A15:C15")
res["A15"]="Gráfico de los primeros ocho empleados del ejemplo"
res["A15"].font=Font(bold=True,color=AZUL)
encabezado(res,16,["Empleado","Sueldo neto","Total de aportes"])
for k in range(8):
    r=17+k; src=5+k
    fila(res,r,[f"=Liquidación!B{src}",f"=Liquidación!U{src}",f"=Liquidación!S{src}"],formatos={2:FMT_ARS,3:FMT_ARS})
ch=BarChart();ch.type="bar";ch.grouping="stacked";ch.overlap=100
ch.title="Sueldo neto y aportes por empleado (datos de ejemplo)"
ch.add_data(Reference(res,min_col=2,max_col=3,min_row=16,max_row=24),titles_from_data=True)
ch.set_categories(Reference(res,min_col=1,min_row=17,max_row=24))
for serie,color in zip(ch.series,["1F4E78","9DC3E6"]):
    serie.graphicalProperties.solidFill=color
    serie.graphicalProperties.line.solidFill=color
ch.width=29;ch.height=11
res.add_chart(ch,"A27")
wb._sheets=[res,liq,rec,par]
wb.active=0
wb.save(BASE_DIR/"08_Liquidacion_Sueldos.xlsx")
print("08 generado")
