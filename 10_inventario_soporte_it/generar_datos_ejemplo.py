"""Genera inventarios y tickets ficticios para el proyecto 10."""
import csv
import random
from datetime import date, datetime, timedelta
from pathlib import Path

BASE=Path(__file__).resolve().parent
rnd=random.Random(42)

def escribir(nombre,datos):
    ruta=BASE/"datos_entrada"/nombre
    ruta.parent.mkdir(exist_ok=True)
    with ruta.open("w",encoding="utf-8-sig",newline="") as f:
        w=csv.DictWriter(f,fieldnames=list(datos[0]),delimiter=";")
        w.writeheader();w.writerows(datos)

tipos=["PC de escritorio","Notebook","Terminal POS","Impresora fiscal","Router","Impresora de etiquetas","Monitor","Lector de códigos"]
ubicaciones=["Casa Central","Sucursal Norte","Sucursal Sur","Depósito","Administración"]
corte=date(2026,11,30)
activos=[]
for i in range(40):
    tipo=tipos[i%len(tipos)]
    compra=date(2024,1,1)+timedelta(days=rnd.randint(0,900))
    if i%10==0: venc=corte-timedelta(days=rnd.randint(5,120))
    elif i%10 in (1,2): venc=corte+timedelta(days=rnd.randint(0,30))
    elif i%10==3: venc=corte+timedelta(days=rnd.randint(31,90))
    else: venc=corte+timedelta(days=rnd.randint(91,700))
    estado=rnd.choices(["En uso","En depósito","En reparación","Dado de baja"],weights=[70,10,12,8])[0]
    loc="Depósito" if estado=="En depósito" else ubicaciones[i%5]
    activos.append(dict(id_activo=f"IT-{i+1:03d}",tipo=tipo,numero_serie=f"SERIE-EJEMPLO-{i+1:04d}",
        ubicacion=loc,estado=estado,fecha_compra=compra.isoformat(),vencimiento_garantia=venc.isoformat(),
        origen="datos de ejemplo"))
escribir("activos_EJEMPLO.csv",activos)

sla={"Crítica":4,"Alta":8,"Media":24,"Baja":72}
problemas={
 "Terminal POS":"Terminal POS no procesa cobros",
 "Impresora fiscal":"Impresora fiscal con error de impresión",
 "Router":"Pérdida de conexión a internet",
 "PC de escritorio":"Equipo con funcionamiento lento",
 "Notebook":"Falla de acceso al sistema",
 "Impresora de etiquetas":"Impresora de etiquetas desconfigurada",
 "Monitor":"Monitor sin señal de video",
 "Lector de códigos":"Lector de códigos no responde",
}
tickets=[]
fin=datetime(2026,11,30,18,0)
for i in range(60):
    a=activos[(i*7)%len(activos)]
    pr=rnd.choices(list(sla),weights=[10,25,45,20])[0]
    creado=datetime(2026,10,1,8,0)+timedelta(days=rnd.randint(0,57),hours=rnd.randint(0,9),minutes=rnd.choice([0,15,30,45]))
    dur=round(sla[pr]*rnd.choice([.2,.35,.5,.7,.85,.95,1.1,1.4,1.8]),1)
    resuelto=creado+timedelta(hours=dur)
    if resuelto<=fin and i%12!=0:
        estado="Resuelto"
    elif i%3==0:
        estado="Abierto";resuelto=None
    else:
        estado="En curso";resuelto=None
    if i==59:
        estado="Cancelado";resuelto=None
    tickets.append(dict(id_ticket=f"SOP-{i+1:04d}",id_activo=a["id_activo"],descripcion=problemas[a["tipo"]],
        prioridad=pr,estado=estado,responsable=f"Técnico Ejemplo {i%3+1}",
        creado=creado.strftime("%Y-%m-%d %H:%M"),resuelto=resuelto.strftime("%Y-%m-%d %H:%M") if resuelto else "",
        origen="datos de ejemplo"))
escribir("tickets_EJEMPLO.csv",tickets)
print(f"Generados {len(activos)} activos y {len(tickets)} tickets de ejemplo.")
