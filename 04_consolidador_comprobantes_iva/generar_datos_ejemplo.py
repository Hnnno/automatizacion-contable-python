
import csv, random, os
random.seed(2026)
BASE = "/workspace/freelance-portfolio/python-contable"

def cuit_dv(base10):
    pesos = [5,4,3,2,7,6,5,4,3,2]
    s = sum(int(d)*p for d,p in zip(base10, pesos))
    dv = 11 - s % 11
    if dv == 11: dv = 0
    if dv == 10: dv = 9
    return str(dv)

def mk_cuit(prefix, num):
    b = f"{prefix}{num:08d}"
    return b + cuit_dv(b)

proveedores = [
    (mk_cuit(30, 71234567), "Distribuidora del Oeste S.R.L."),
    (mk_cuit(30, 68901234), "Papelera Merlo S.A."),
    (mk_cuit(27, 28456789), "Gómez, Laura Beatriz"),
    (mk_cuit(20, 25123456), "Fernández, Carlos Alberto"),
    (mk_cuit(33, 70987654), "Servicios Informáticos Castelar S.A.S."),
    (mk_cuit(30, 65432109), "Logística Haedo S.R.L."),
    (mk_cuit(23, 31222333), "Pérez, Mariana Soledad"),
    (mk_cuit(30, 69876543), "Energía y Servicios Morón S.A."),
]
clientes = [
    (mk_cuit(30, 71555111), "Almacén Don Pedro S.R.L."),
    (mk_cuit(27, 30555666), "Rodríguez, Ana Paula"),
    (mk_cuit(20, 27777888), "López, Diego Martín"),
    (mk_cuit(30, 66222333), "Ferretería Ituzaingó S.A."),
    (mk_cuit(33, 71444555), "Estudio Creativo Ramos S.A.S."),
    (mk_cuit(27, 26333444), "Sosa, Verónica Andrea"),
]
print("proveedores", proveedores)
print("clientes", clientes)

def fmt_cuit(c, style):
    if style == 0: return c
    if style == 1: return f"{c[:2]}-{c[2:10]}-{c[10]}"
    if style == 2: return f" {c[:2]}-{c[2:10]}-{c[10]} "
    return f"{c[:2]} {c[2:10]} {c[10]}"

def fmt_fecha(d, m, y, style):
    if style == 0: return f"{d:02d}/{m:02d}/{y}"
    if style == 1: return f"{y}-{m:02d}-{d:02d}"
    if style == 2: return f"{d}/{m}/{y}"
    return f" {d:02d}/{m:02d}/{y} "

def fmt_monto(v, style):
    if style == 0:  # argentino 1.234,56
        s = f"{v:,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    if style == 1:  # punto decimal
        return f"{v:.2f}"
    if style == 2:  # coma decimal sin miles
        return f"{v:.2f}".replace(".", ",")
    if style == 3:  # con signo $ y espacios
        s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f" $ {s} "
    return f"{v:,.2f}"  # anglosajón 1,234.56

def fmt_alic(a, style):
    if a == 0: return "0%" if style else "0,00%"
    txt = {0.105: "10,5", 0.21: "21", 0.27: "27"}[a]
    if style == 0: return txt + "%"
    if style == 1: return txt.replace(",", ".") + "%"
    if style == 2: return txt
    return " " + txt + "% "

HEADERS = ["Fecha de Emisión","Tipo de Comprobante","Punto de Venta","Número Desde","Número Hasta",
           "Cód. Autorización","Tipo Doc. Emisor","Nro. Doc. Emisor","Denominación Emisor",
           "Tipo Doc. Receptor","Nro. Doc. Receptor","Denominación Receptor",
           "Tipo Cambio","Moneda","Imp. Neto Gravado","Imp. Neto No Gravado","Imp. Op. Exentas",
           "Otros Tributos","IVA","Imp. Total"]

TIPO_COD = {"Factura A": 1, "Nota de Débito A": 2, "Nota de Crédito A": 3, "Factura B": 6, "Nota de Crédito B": 8}

def build_rows(kind, month, n, start_num, parties):
    rows = []
    for i in range(n):
        day = random.randint(1, 28)
        cuit, nombre = random.choice(parties)
        tipo = random.choices(["Factura A", "Nota de Crédito A", "Nota de Débito A"], [0.82, 0.12, 0.06])[0]
        alic = random.choices([0.21, 0.105, 0.27, 0.0], [0.7, 0.15, 0.08, 0.07])[0]
        neto = round(random.uniform(15000, 480000), 2)
        exento = 0.0
        if alic == 0.0:
            exento, neto = neto, 0.0
        iva = round(neto * alic, 2)
        otros = round(random.choice([0, 0, 0, random.uniform(500, 6000)]), 2)
        total = round(neto + exento + iva + otros, 2)
        pv = random.choice([1, 2, 3, 5])
        num = start_num + i
        rows.append(dict(day=day, month=month, tipo=tipo, pv=pv, num=num, cuit=cuit, nombre=nombre,
                         neto=neto, exento=exento, otros=otros, iva=iva, total=total, alic=alic))
    return rows

def render(r, kind, dup_variant=False):
    st = lambda: random.randint(0, 3)
    fecha = fmt_fecha(r["day"], r["month"], 2026, random.randint(0, 3))
    cuit = fmt_cuit(r["cuit"], random.randint(0, 3))
    nombre = r["nombre"]
    if random.random() < 0.3: nombre = "  " + nombre.replace(" ", "  ") + " "
    if dup_variant:
        # el duplicado viene con otro formato (otra exportación)
        fecha = fmt_fecha(r["day"], r["month"], 2026, 1)
        cuit = fmt_cuit(r["cuit"], 0)
    ms = lambda v: fmt_monto(v, random.randint(0, 4))
    tipo_txt = r["tipo"] if random.random() < 0.6 else f'{TIPO_COD[r["tipo"]]} - {r["tipo"]}'
    if kind == "recibidos":
        emisor_cuit, emisor_nom = cuit, nombre
        recep_cuit, recep_nom = "30-71555999-0" , "Comercio Ejemplo Zona Oeste S.R.L."
    else:
        emisor_cuit, emisor_nom = "30715559990", "Comercio Ejemplo Zona Oeste S.R.L."
        recep_cuit, recep_nom = cuit, nombre
    return [fecha, tipo_txt, f'{r["pv"]:04d}' if random.random()<0.5 else str(r["pv"]),
            f'{r["num"]:08d}', f'{r["num"]:08d}', str(random.randint(10**13, 10**14-1)),
            "80", emisor_cuit, emisor_nom, "80", recep_cuit, recep_nom,
            "1,00" if random.random()<0.5 else "1.00", "$" if random.random()<0.5 else "PES",
            ms(r["neto"]), "0,00", ms(r["exento"]) if r["exento"] else "0,00",
            ms(r["otros"]) if r["otros"] else "0,00", ms(r["iva"]), ms(r["total"])]

out = f"{BASE}/04_consolidador_comprobantes_iva/datos_entrada"
rec1 = build_rows("recibidos", 10, 22, 1201, proveedores)
rec2 = build_rows("recibidos", 11, 18, 1501, proveedores)
emi1 = build_rows("emitidos", 10, 16, 3401, clientes)
emi2 = build_rows("emitidos", 11, 14, 3601, clientes)

# duplicados intencionales
dups_rec1 = random.sample(rec1, 2)            # duplicado dentro del mismo archivo
dups_cross = random.sample(rec1, 2)           # reaparece en el archivo del mes siguiente
dups_emi = random.sample(emi1, 2) + random.sample(emi2, 1)

def write(path, kind, rows_main, rows_dup):
    lines = [render(r, kind) for r in rows_main] + [render(r, kind, dup_variant=True) for r in rows_dup]
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(HEADERS)
        w.writerows(lines)
    print(path, len(lines))

write(f"{out}/mis_comprobantes_recibidos_2026-10_EJEMPLO.csv", "recibidos", rec1, dups_rec1)
write(f"{out}/mis_comprobantes_recibidos_2026-11_EJEMPLO.csv", "recibidos", rec2, dups_cross)
write(f"{out}/mis_comprobantes_emitidos_2026-10_a_11_EJEMPLO.csv", "emitidos", emi1 + emi2, dups_emi)
