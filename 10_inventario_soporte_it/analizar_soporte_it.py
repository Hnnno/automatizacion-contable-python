"""10 · Proyecto del portafolio de Gabriel Juarez. Utiliza datos de ejemplo ficticios."""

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


import sys
import pandas as pd

PRIORIDADES=["Crítica","Alta","Media","Baja"]
SLA_HORAS={"Crítica":4,"Alta":8,"Media":24,"Baja":72}
ESTADOS_ACT=["En uso","En depósito","En reparación","Dado de baja"]
ESTADOS_TIC=["Abierto","En curso","Resuelto","Cancelado"]

def leer(ruta,columnas,clave):
    df=pd.read_csv(ruta,sep=";",dtype=str,keep_default_na=False,encoding="utf-8-sig")
    faltan=set(columnas)-set(df.columns)
    if faltan:
        raise ValueError(f"{ruta.name}: faltan columnas {sorted(faltan)}")
    for c in columnas:
        df[c]=df[c].str.strip()
    if (df[clave]=="").any() or df[clave].duplicated().any():
        raise ValueError(f"{ruta.name}: {clave} vacío o duplicado")
    return df

def cargar(entrada,corte):
    a=leer(entrada/"activos_EJEMPLO.csv",
        ["id_activo","tipo","numero_serie","ubicacion","estado","fecha_compra","vencimiento_garantia"],"id_activo")
    t=leer(entrada/"tickets_EJEMPLO.csv",
        ["id_ticket","id_activo","descripcion","prioridad","estado","responsable","creado","resuelto"],"id_ticket")
    if a.empty or t.empty:
        raise ValueError("Los archivos de activos y tickets no pueden estar vacíos.")
    for df,c,permitidos in [(a,"estado",ESTADOS_ACT),(t,"estado",ESTADOS_TIC),(t,"prioridad",PRIORIDADES)]:
        invalidos=set(df[c])-set(permitidos)
        if invalidos: raise ValueError(f"Valores no válidos en {c}: {sorted(invalidos)}")
    for c in ["tipo","ubicacion"]:
        if (a[c]=="").any(): raise ValueError(f"Hay activos sin {c}")
    try:
        a["fecha_compra"]=pd.to_datetime(a["fecha_compra"],format="%Y-%m-%d")
        a["vencimiento_garantia"]=pd.to_datetime(a["vencimiento_garantia"],format="%Y-%m-%d")
        t["creado"]=pd.to_datetime(t["creado"],format="%Y-%m-%d %H:%M")
        vacios=t["resuelto"]==""
        t["resuelto"]=pd.to_datetime(t["resuelto"].where(~vacios,None),format="%Y-%m-%d %H:%M")
    except (ValueError,TypeError) as e:
        raise ValueError(f"Fecha inválida: {e}") from e
    if a[["fecha_compra","vencimiento_garantia"]].isna().any().any() or t["creado"].isna().any():
        raise ValueError("Hay fechas obligatorias vacías.")
    if (a["vencimiento_garantia"]<a["fecha_compra"]).any():
        raise ValueError("Hay garantías anteriores a la fecha de compra.")
    desconocidos=set(t["id_activo"])-set(a["id_activo"])
    if desconocidos: raise ValueError(f"Tickets con activos inexistentes: {sorted(desconocidos)}")
    resueltos=t["estado"]=="Resuelto"
    if (resueltos & t["resuelto"].isna()).any() or (~resueltos & t["resuelto"].notna()).any():
        raise ValueError("La fecha de resolución debe existir únicamente en los tickets resueltos.")
    if (t.loc[resueltos,"resuelto"]<t.loc[resueltos,"creado"]).any():
        raise ValueError("Hay tickets resueltos antes de su creación.")
    limite=pd.Timestamp(corte)
    if (t["creado"]>limite).any() or (t["resuelto"]>limite).any():
        raise ValueError("Hay tickets creados o resueltos después de la fecha de corte.")
    if (a["fecha_compra"].dt.date>corte.date()).any():
        raise ValueError("Hay activos comprados después de la fecha de corte.")
    t=t.merge(a[["id_activo","tipo","ubicacion"]],on="id_activo",how="left",validate="many_to_one")
    return a,t

def valor(v):
    if pd.isna(v):return None
    if isinstance(v,pd.Timestamp):return v.to_pydatetime()
    if hasattr(v,"item"):return v.item()
    return v

def tabla(ws,registros,formatos=None,inicio=5):
    for i,r in enumerate(registros,inicio):
        fila(ws,i,[valor(v) for v in r],formatos=formatos)
    fin=inicio+len(registros)-1
    ws.auto_filter.ref=f"A{inicio-1}:{get_column_letter(ws.max_column)}{fin}"
    ws.freeze_panes=f"A{inicio}"
    return fin

def grafico(ch,ws,datos_col_min,datos_col_max,fila_ini,fila_fin,cat_col,colores):
    ch.x_axis.delete=False;ch.y_axis.delete=False
    ch.add_data(Reference(ws,min_col=datos_col_min,max_col=datos_col_max,min_row=fila_ini-1,max_row=fila_fin),titles_from_data=True)
    ch.set_categories(Reference(ws,min_col=cat_col,min_row=fila_ini,max_row=fila_fin))
    for s,c in zip(ch.series,colores):
        s.graphicalProperties.solidFill=c;s.graphicalProperties.line.solidFill=c
    ch.legend.position="b";ch.width=23;ch.height=11
    return ch

def main():
    ap=argparse.ArgumentParser(description="Analiza inventario IT y tickets de soporte (datos de ejemplo).")
    ap.add_argument("--entrada",type=Path,default=BASE_DIR/"datos_entrada")
    ap.add_argument("--salida",type=Path,default=BASE_DIR/"Reporte_Inventario_Soporte_IT.xlsx")
    ap.add_argument("--corte",default="2026-11-30 18:00",help="Fecha y hora de corte local: AAAA-MM-DD HH:MM")
    args=ap.parse_args()
    try:
        corte=datetime.strptime(args.corte,"%Y-%m-%d %H:%M")
        a,t=cargar(args.entrada,corte)
    except (ValueError,FileNotFoundError) as e:
        print(f"Error: {e}",file=sys.stderr)
        return 1

    wb=nuevo_libro()
    nota=f"DATOS DE EJEMPLO ficticios · Comercio Horizonte Ficticio S.R.L. · Corte: {corte:%d/%m/%Y %H:%M} (hora de Argentina) · Portafolio de Gabriel Juarez"
    res=hoja(wb,"Resumen","Inventario IT y soporte técnico — Resumen",
        ["Indicador","Valor","Criterio"],[49,22,95],nota)
    af=hoja(wb,"Activos por ubicación","Activos por ubicación y estado",
        ["Ubicación"]+ESTADOS_ACT+["Total"],[30,18,18,18,18,18],nota)
    ga=hoja(wb,"Garantías","Control de garantías",
        ["Activo","Tipo","Ubicación","Estado del activo","Vencimiento garantía","Días hasta vencimiento","Situación"],
        [15,29,24,23,24,23,28],nota)
    sl=hoja(wb,"SLA por prioridad","Métricas de tickets por prioridad",
        ["Prioridad","SLA (horas corridas)","Tickets totales","Resueltos","Resueltos en plazo","Resueltos fuera de plazo",
         "Pendientes","Pendientes vencidos","Cancelados","Tiempo medio de resolución (h)","Mediana de resolución (h)","Cumplimiento SLA"],
        [17,18,15,15,17,18,15,18,15,22,22,19],nota)
    ti=hoja(wb,"Tickets","Detalle de tickets de soporte",
        ["Ticket","Activo","Tipo de activo","Ubicación","Descripción","Prioridad","Estado","Responsable","Creado","Resuelto",
         "Horas transcurridas","SLA (h)","Estado SLA"],
        [14,13,25,21,45,14,15,23,21,21,18,12,24],nota)
    inv=hoja(wb,"Inventario","Inventario completo de activos",
        ["Activo","Tipo","Número de serie","Ubicación","Estado","Fecha de compra","Vencimiento garantía","Tickets asociados"],
        [14,27,29,24,20,20,23,20],nota)

    nt=len(t)+4;na=len(a)+4
    t=t.sort_values(["creado","id_ticket"]).reset_index(drop=True)
    res["B19"]=corte
    registros=[]
    for i,r in t.iterrows():
        n=i+5
        registros.append([r.id_ticket,r.id_activo,r.tipo,r.ubicacion,r.descripcion,r.prioridad,r.estado,r.responsable,
          r.creado,r.resuelto,
          f'=IF(G{n}="Cancelado","",ROUND((IF(G{n}="Resuelto",J{n},Resumen!$B$30)-I{n})*24,2))',
          f"=INDEX('SLA por prioridad'!$B$5:$B$8,MATCH(F{n},'SLA por prioridad'!$A$5:$A$8,0))",
          f'=IF(G{n}="Cancelado","Excluido",IF(G{n}="Resuelto",IF(K{n}<=L{n},"Cumplido","Incumplido"),IF(K{n}>L{n},"Pendiente vencido","Pendiente en plazo")))'])
    tabla(ti,registros,{11:"#,##0.00",12:"0"})

    rng=lambda c:f"Tickets!${c}$5:${c}${nt}"
    filas=[]
    for i,p in enumerate(PRIORIDADES):
        n=5+i
        g=t[(t.prioridad==p)&(t.estado=="Resuelto")]
        med=round(float(((g["resuelto"]-g["creado"]).dt.total_seconds()/3600).round(2).median()),2) if len(g) else None
        cuenta=lambda estado:f'COUNTIFS({rng("F")},A{n},{rng("M")},"{estado}")'
        cuenta_t=lambda estado:f'COUNTIFS({rng("F")},A{n},{rng("G")},"{estado}")'
        filas.append([p,SLA_HORAS[p],f"=COUNTIF({rng('F')},A{n})",f"={cuenta_t('Resuelto')}",
          f"={cuenta('Cumplido')}",f"={cuenta('Incumplido')}",
          f"={cuenta_t('Abierto')}+{cuenta_t('En curso')}",f"={cuenta('Pendiente vencido')}",f"={cuenta_t('Cancelado')}",
          f'=IF(D{n}=0,"n/d",SUMIFS({rng("K")},{rng("F")},A{n},{rng("G")},"Resuelto")/D{n})',
          med,f'=IF(D{n}=0,"n/d",E{n}/D{n})'])
    tabla(sl,filas,{2:"0",10:"#,##0.00",11:"#,##0.00",12:"0.0%"})
    todos=((t.loc[t.estado=="Resuelto","resuelto"]-t.loc[t.estado=="Resuelto","creado"]).dt.total_seconds()/3600).round(2)
    fila(sl,9,["Total","—"]+[f"=SUM({get_column_letter(j)}5:{get_column_letter(j)}8)" for j in range(3,10)]+[
      f'=IF(D9=0,"n/d",SUMIF({rng("G")},"Resuelto",{rng("K")})/D9)',
      round(float(todos.median()),2) if len(todos) else None,
      '=IF(D9=0,"n/d",E9/D9)'],total=True,formatos={10:"#,##0.00",11:"#,##0.00",12:"0.0%"})
    sl.auto_filter.ref="A4:L8"
    sl.merge_cells("A11:L11")
    sl["A11"]="SLA de ejemplo medido en horas corridas (24×7). Cumplimiento SLA = resueltos en plazo / total resueltos. Los cancelados se excluyen de tiempos y SLA."
    sl.merge_cells("A12:L12")
    sl["A12"]="Los promedios se calculan en Excel; las medianas las calcula Pandas al generar el reporte. Editá el SLA esperado en la columna B para recalcular el cumplimiento."
    for n in range(5,9):
        sl.cell(n,2).fill=PatternFill("solid",fgColor="FFF8DC")
        sl.cell(n,2).font=Font(name="Calibri",color="0000CC",size=10)

    ins=[]
    for i,r in a.iterrows():
        n=i+5
        ins.append([r.id_activo,r.tipo,r.numero_serie,r.ubicacion,r.estado,r.fecha_compra.date(),r.vencimiento_garantia.date(),
                    f"=COUNTIF({rng('B')},A{n})"])
    tabla(inv,ins,{8:"0"})
    locs=sorted(a.ubicacion.unique())
    for i,loc in enumerate(locs,5):
        vals=[loc]
        for j in range(2,6):
            col=get_column_letter(j)
            vals.append(f'=COUNTIFS(Inventario!$D$5:$D${na},$A{i},Inventario!$E$5:$E${na},{col}$4)')
        vals.append(f"=SUM(B{i}:E{i})")
        fila(af,i,vals,formatos={j:"0" for j in range(2,7)})
    fin_loc=4+len(locs)
    fila(af,fin_loc+1,["Total"]+[f"=SUM({get_column_letter(j)}5:{get_column_letter(j)}{fin_loc})" for j in range(2,7)],
         total=True,formatos={j:"0" for j in range(2,7)})
    af.freeze_panes="B5"

    gs=[]
    for n,r in a.sort_values(["vencimiento_garantia","id_activo"]).reset_index(drop=True).iterrows():
        k=n+5
        gs.append([r.id_activo,r.tipo,r.ubicacion,r.estado,r.vencimiento_garantia.date(),
          f'=IF(D{k}="Dado de baja","",E{k}-INT(Resumen!$B$30))',
          f'=IF(D{k}="Dado de baja","No aplica (baja)",IF(F{k}<0,"Vencida",IF(F{k}<=30,"Vence en 0 a 30 días",IF(F{k}<=90,"Vence en 31 a 90 días","Vigente"))))'])
    tabla(ga,gs,{6:"0;[Red]-0;0"})
    for texto,fondo,fuente in [
      ("Vencida","FFC7CE","9C0006"),("Vence en 0 a 30 días","FCD5B4","974706"),
      ("Vence en 31 a 90 días","FFEB9C","9C5700"),("Vigente","C6EFCE","006100")]:
        marcar(ga,f"G5:G{na}",texto,fondo,fuente)
    for texto,fondo,fuente in [
      ("Cumplido","C6EFCE","006100"),("Incumplido","FFC7CE","9C0006"),
      ("Pendiente vencido","FFC7CE","9C0006"),("Pendiente en plazo","FFEB9C","9C5700")]:
        marcar(ti,f"M5:M{nt}",texto,fondo,fuente)

    kpis=[
      ("Activos registrados",f"=COUNTA(Inventario!A5:A{na})","Incluye equipos en uso, en depósito, en reparación y dados de baja.","0"),
      ("Activos en uso",f'=COUNTIF(Inventario!E5:E{na},"En uso")',"Equipos actualmente en funcionamiento.","0"),
      ("Activos en reparación",f'=COUNTIF(Inventario!E5:E{na},"En reparación")',"Equipos temporalmente fuera de servicio.","0"),
      ("Terminales POS e impresoras fiscales",f'=COUNTIF(Inventario!B5:B{na},"Terminal POS")+COUNTIF(Inventario!B5:B{na},"Impresora fiscal")',"Equipos vinculados con puntos de venta.","0"),
      ("Garantías vencidas",f'=COUNTIF(Garantías!G5:G{na},"Vencida")',"Excluye activos dados de baja.","0"),
      ("Garantías que vencen en 30 días",f'=COUNTIF(Garantías!G5:G{na},"Vence en 0 a 30 días")',"Incluye las que vencen el mismo día del corte.","0"),
      ("Garantías que vencen en 31 a 90 días",f'=COUNTIF(Garantías!G5:G{na},"Vence en 31 a 90 días")',"Permite planificar renovaciones o reemplazos.","0"),
      ("Tickets registrados","='SLA por prioridad'!C9","Incluye todos los estados.","0"),
      ("Tickets resueltos","='SLA por prioridad'!D9","Tickets con fecha de resolución.","0"),
      ("Tickets pendientes","='SLA por prioridad'!G9","Tickets abiertos o en curso.","0"),
      ("Pendientes fuera de SLA",f'=COUNTIF({rng("M")},"Pendiente vencido")',"Tickets abiertos o en curso que superaron su SLA.","0"),
      ("Cumplimiento de SLA","='SLA por prioridad'!L9","Porcentaje de tickets resueltos dentro del SLA.","0.0%"),
      ("Tiempo medio de resolución (horas)","='SLA por prioridad'!J9","Horas corridas desde la creación hasta la resolución.","#,##0.00"),
      ("Mediana de resolución (horas)","='SLA por prioridad'!K9","Valor central de los tiempos de resolución de todos los tickets resueltos.","#,##0.00"),
    ]
    for i,(nom,v,d,fm) in enumerate(kpis,5):
        fila(res,i,[nom,v,d],formatos={2:fm})
    res["B19"].number_format="DD/MM/YYYY HH:MM"
    res["A19"]="Fecha y hora de corte"
    res["C19"]="Referencia fija para que el reporte sea reproducible. Regenerá el reporte para analizar otro corte."
    for c in res[19][:3]:
        c.fill=PatternFill("solid",fgColor=AZUL_CLARO);c.border=BORDE
        c.alignment=Alignment(wrap_text=True,vertical="center")

    b1=BarChart();b1.type="col";b1.grouping="stacked";b1.overlap=100
    b1.title="Activos por ubicación y estado (datos de ejemplo)"
    res.add_chart(grafico(b1,af,2,5,5,fin_loc,1,["1F4E78","9DC3E6","ED7D31","A6A6A6"]),"A21")
    b2=BarChart();b2.type="col";b2.grouping="clustered"
    b2.title="Tickets resueltos y pendientes por prioridad"
    b2.add_data(Reference(sl,min_col=4,min_row=4,max_row=8),titles_from_data=True)
    b2.add_data(Reference(sl,min_col=7,min_row=4,max_row=8),titles_from_data=True)
    b2.set_categories(Reference(sl,min_col=1,min_row=5,max_row=8))
    for s,c in zip(b2.series,["1F4E78","ED7D31"]):
        s.graphicalProperties.solidFill=c;s.graphicalProperties.line.solidFill=c
    b2.x_axis.delete=False;b2.y_axis.delete=False
    b2.legend.position="b";b2.width=15;b2.height=11
    # Los dos gráficos comparten el espacio debajo del resumen.
    b1.width=15
    res.add_chart(b2,"C21")
    args.salida.parent.mkdir(parents=True,exist_ok=True)
    wb.save(args.salida)
    print(f"Reporte generado: {args.salida} ({len(a)} activos, {len(t)} tickets)")
    return 0

if __name__=="__main__":
    sys.exit(main())
