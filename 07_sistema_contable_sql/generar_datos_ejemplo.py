"""Genera los datos de ejemplo del sistema contable. Empresa, terceros e importes ficticios."""
from pathlib import Path

BASE = Path(__file__).resolve().parent
CUENTAS = [
 ("1.1.01","Caja","Activo","Deudora"),
 ("1.1.02","Banco cuenta corriente","Activo","Deudora"),
 ("1.1.03","Deudores por ventas","Activo","Deudora"),
 ("1.1.04","IVA crédito fiscal","Activo","Deudora"),
 ("1.1.05","Mercaderías","Activo","Deudora"),
 ("1.2.01","Equipamiento","Activo","Deudora"),
 ("2.1.01","Proveedores","Pasivo","Acreedora"),
 ("2.1.02","IVA débito fiscal","Pasivo","Acreedora"),
 ("3.1.01","Capital","Patrimonio neto","Acreedora"),
 ("4.1.01","Ventas","Ingreso","Acreedora"),
 ("5.1.01","Costo de mercaderías vendidas","Egreso","Deudora"),
 ("5.2.01","Alquileres","Egreso","Deudora"),
 ("5.2.02","Servicios","Egreso","Deudora"),
]
TERCEROS = [
 (1,"Cliente Alfa Ficticio","Cliente","XX-00000001-X"),
 (2,"Cliente Beta Ficticio","Cliente","XX-00000002-X"),
 (3,"Cliente Gamma Ficticio","Cliente","XX-00000003-X"),
 (4,"Proveedor Delta Ficticio","Proveedor","XX-00000004-X"),
 (5,"Proveedor Épsilon Ficticio","Proveedor","XX-00000005-X"),
 (6,"Cliente Zeta Ficticio","Cliente","XX-00000006-X"),
]

def q(v):
    if v is None: return "NULL"
    if isinstance(v,int): return str(v)
    return "'" + str(v).replace("'","''") + "'"

def main():
    asientos=[]
    def add(fecha,desc,*lineas):
        rs=[]
        for cuenta,debe,haber,*t in lineas:
            rs.append((cuenta,int(round(debe*100)),int(round(haber*100)),t[0] if t else None))
        assert sum(r[1] for r in rs)==sum(r[2] for r in rs),desc
        asientos.append((fecha,desc,rs))
    add("2026-10-01","Aporte inicial de capital",("1.1.02",8000000,0),("1.1.01",400000,0),("3.1.01",0,8400000))
    add("2026-10-02","Compra de equipamiento",("1.2.01",900000,0),("1.1.04",189000,0),("1.1.02",0,1089000))
    datos=[
      ("2026-10",2400000,1500000,[1800000,1200000,950000],[1500000,800000,950000],1700000),
      ("2026-11",2900000,1900000,[2100000,1650000,1100000],[2000000,1800000,600000],2400000),
    ]
    for mes,c1,c2,ventas,cobros,pagos in datos:
        for prov,neto,dia in [(4,c1,"03"),(5,c2,"05")]:
            iva=neto*.21
            add(f"{mes}-{dia}","Compra de mercaderías en cuenta corriente",
                ("1.1.05",neto,0),("1.1.04",iva,0),("2.1.01",0,neto+iva,prov))
        add(f"{mes}-06","Pago de alquiler",("5.2.01",420000,0),("1.1.02",0,420000))
        for i,(neto,cobro) in enumerate(zip(ventas,cobros),1):
            iva=neto*.21
            add(f"{mes}-{8+i*3:02d}","Venta en cuenta corriente",
                ("1.1.03",neto+iva,0,i),("4.1.01",0,neto),("2.1.02",0,iva))
            costo=round(neto*.62,2)
            add(f"{mes}-{8+i*3:02d}","Costo de la mercadería vendida",
                ("5.1.01",costo,0),("1.1.05",0,costo))
            add(f"{mes}-{20+i:02d}","Cobranza de cliente",
                ("1.1.02",cobro,0),("1.1.03",0,cobro,i))
        add(f"{mes}-25","Pago a proveedor Delta",("2.1.01",pagos,0,4),("1.1.02",0,pagos))
        add(f"{mes}-26","Pago a proveedor Épsilon",("2.1.01",800000,0,5),("1.1.02",0,800000))
        add(f"{mes}-27","Venta al contado",("1.1.01",302500,0),("4.1.01",0,250000),("2.1.02",0,52500))
        add(f"{mes}-27","Costo de la venta al contado",("5.1.01",155000,0),("1.1.05",0,155000))
        add(f"{mes}-28","Pago de servicios",("5.2.02",80000,0),("1.1.04",16800,0),("1.1.01",0,96800))
    add("2026-11-29","Depósito de efectivo",("1.1.02",300000,0),("1.1.01",0,300000))
    add("2026-11-30","Nota de crédito a cliente",("4.1.01",100000,0),("2.1.02",21000,0),("1.1.03",0,121000,2))

    out=["-- DATOS DE EJEMPLO: empresa, clientes, proveedores, CUIT e importes ficticios.",
         "-- Distribuidora Horizonte Ficticia. October-noviembre de 2026.".replace("October","Octubre")]
    for c in CUENTAS:
        out.append("INSERT INTO plan_cuentas(codigo,nombre,rubro,naturaleza) VALUES ("+",".join(map(q,c))+");")
    for t in TERCEROS:
        out.append("INSERT INTO terceros(id,nombre,tipo,cuit) VALUES ("+",".join(map(q,t))+");")
    for i,(fecha,desc,rs) in enumerate(asientos,1):
        out.append(f"INSERT INTO asientos(id,fecha,descripcion) VALUES ({i},{q(fecha)},{q(desc)});")
        for c,d,h,t in rs:
            out.append("INSERT INTO renglones(asiento_id,cuenta,tercero_id,debe_centavos,haber_centavos) VALUES ("+
                       ",".join(map(q,[i,c,t,d,h]))+");")
    (BASE/"datos_ejemplo.sql").write_text("\n".join(out)+"\n",encoding="utf-8")
    print(f"Generados {len(asientos)} asientos de ejemplo.")

if __name__=="__main__":
    main()
