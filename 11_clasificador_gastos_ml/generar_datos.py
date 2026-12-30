#!/usr/bin/env python3
"""Genera un dataset SINTETICO de gastos y comprobantes argentinos.

Portafolio de Gabriel Juarez.
AVISO: todos los registros son DATOS SINTETICOS DE EJEMPLO. No hay
proveedores, CUIT, facturas ni importes reales. El archivo sirve solo
para demostrar el clasificador de categorias contables.
"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from gastos_ml import (  # noqa: E402
    CATEGORIAS,
    COLUMNAS_DATOS,
    N_FILAS_DEFAULT,
    RUTA_DATOS,
    RUTA_MUESTRA,
    SEMILLA,
    TIPOS_COMPROBANTE,
)

# Proveedores que aparecen en varias categorias, como en un extracto real.
PROVEEDORES_COMPARTIDOS = [
    "Mercado Pago",
    "Mercado Libre SRL",
    "Banco Galicia",
    "Banco Nacion",
    "Telecom Argentina SA",
    "Administracion Lopez Propiedades",
    "Estudio Contable Perez y Asoc",
    "Pago Mis Cuentas",
    "Debito automatico",
    "Prisma Medios de Pago",
    "Municipalidad de Moron",
]

# Marcas de estación de servicio: en un extracto real casi siempre son combustible.
# La ambigüedad genuina queda en el shop (YPF Full / Shell Select), no en "playa".
ESTACIONES_SERVICIO = ("YPF SA", "Shell CAPSA", "Axion Energy", "Puma Energy")

CATALOGO = {
    "Alquiler": {
        "proveedores": [
            "Inmobiliaria del Plata SRL",
            "Administracion Lopez Propiedades",
            "Fideicomiso Torre Catalinas",
            "Alquileres Centro CABA",
            "Consorcio Av. Rivadavia 2450",
            "Mercado Pago",
        ],
        "conceptos": [
            "alquiler mensual oficina",
            "canon locativo local",
            "ALQ deposito zona norte",
            "renta inmueble periodo",
            "expensas y alquiler sede",
            "locacion mensual",
            "pago propietario",
            "cuota contrato locacion",
        ],
        "tipos": ["Factura C", "Recibo", "Factura B"],
        "monto": (80_000, 1_800_000),
    },
    "Servicios": {
        "proveedores": [
            "Edenor SA",
            "Metrogas SA",
            "AySA",
            "Telecom Argentina SA",
            "Personal Flow",
            "Telecentro SA",
            "Pago Mis Cuentas",
            "Debito automatico",
        ],
        "conceptos": [
            "factura de luz periodo",
            "servicio de gas natural",
            "agua y cloacas",
            "abono internet fibra",
            "telefonia movil",
            "energia electrica",
            "abono telefono y datos",
            "servicio publico periodo",
        ],
        "tipos": ["Factura A", "Factura B", "Ticket"],
        "monto": (8_000, 280_000),
    },
    "Insumos de oficina": {
        "proveedores": [
            "Papelera del Once SRL",
            "Libreria Hernandez",
            "Office Depot Argentina",
            "Distribuidora Grafica Sur",
            "Mercado Libre SRL",
            "Mercado Pago",
        ],
        "conceptos": [
            "resma A4 75 gr",
            "toner impresora laser",
            "articulos de libreria",
            "carpetas y folios",
            "tinta y papeleria",
            "insumos oficina",
            "compra utiles escritorio",
            "biblioratos",
        ],
        "tipos": ["Factura A", "Factura B", "Ticket"],
        "monto": (3_500, 120_000),
    },
    "Honorarios profesionales": {
        "proveedores": [
            "Estudio Contable Perez y Asoc",
            "Dra. Marina Suarez Abogada",
            "Consultora HR Baires",
            "Escribania Gutierrez",
            "Lic. Pablo Romero Auditor",
            "Mercado Pago",
        ],
        "conceptos": [
            "honorarios liquidacion sueldos",
            "HON PROF asesoria impositiva",
            "certificacion contable",
            "consulta legal contrato",
            "servicio profesional auditoria",
            "honorarios escribania",
            "iguala mensual estudio",
            "asesoramiento profesional",
        ],
        "tipos": ["Factura C", "Recibo", "Factura A"],
        "monto": (35_000, 650_000),
    },
    "Impuestos y tasas": {
        "proveedores": [
            "ARCA",
            "AFIP",
            "ARBA",
            "AGIP CABA",
            "Municipalidad de Moron",
            "Banco Galicia",
            "Pago Mis Cuentas",
            "Debito automatico",
        ],
        "conceptos": [
            "pago VEP IVA",
            "IIBB anticipo ARBA",
            "tasa municipal ABL",
            "monotributo ARCA",
            "retencion ganancias",
            "impuesto debitos creditos",
            "plan facilidades AFIP",
            "obligacion fiscal periodo",
        ],
        "tipos": ["Ticket", "Recibo", "Factura B"],
        "monto": (6_000, 920_000),
    },
    "Combustible y movilidad": {
        "proveedores": [
            "YPF SA",
            "Shell CAPSA",
            "Axion Energy",
            "Puma Energy",
            "Cabify Argentina",
            "Uber BV",
            "Autopistas del Sol",
            "Mercado Pago",
            "Prisma Medios de Pago",
        ],
        "conceptos": [
            "carga nafta super",
            "carga nafta en playa",
            "ticket playa carga combustible",
            "gasoil flota",
            "peaje autopista",
            "viaje Cabify reunion",
            "COMB YPF INFINIA",
            "estacionamiento cochera",
            "carga SUBE",
            "movilidad comercial",
        ],
        "tipos": ["Ticket", "Factura B", "Factura A"],
        "monto": (2_000, 95_000),
    },
    "Comidas y viaticos": {
        "proveedores": [
            "Mostaza y Cia",
            "Starbucks Coffee Argentina",
            "PedidosYa",
            "Hotel NH Buenos Aires",
            "YPF Full",
            "Shell Select",
            "Mercado Pago",
            "Cabify Argentina",
        ],
        "conceptos": [
            "almuerzo reunion trabajo",
            "viaticos viaje Rosario",
            "desayuno cafeteria",
            "cena con cliente",
            "hospedaje hotel",
            "pedido comida equipo",
            "sandwich y cafe en shop",
            "refrigerio capacitacion",
        ],
        "tipos": ["Ticket", "Factura B", "Factura A"],
        "monto": (2_500, 180_000),
    },
    "Software y suscripciones": {
        "proveedores": [
            "Microsoft Argentina",
            "Google Cloud EMEA",
            "Xubio SaaS",
            "Adobe Systems",
            "Amazon Web Services",
            "Tango Software",
            "Mercado Libre SRL",
            "Debito automatico",
        ],
        "conceptos": [
            "suscripcion Microsoft 365",
            "licencia software contable",
            "plan Google Workspace",
            "hosting y dominio",
            "suscripcion Adobe",
            "creditos AWS",
            "abono sistema facturacion",
            "renovacion licencia anual",
        ],
        "tipos": ["Factura A", "Factura B", "Factura C"],
        "monto": (5_000, 240_000),
    },
    "Mantenimiento y reparaciones": {
        "proveedores": [
            "Service PC Moron",
            "Climatizacion Sur SRL",
            "Electricista Gomez",
            "Mantenimiento Integral CABA",
            "Telecom Argentina SA",
            "Administracion Lopez Propiedades",
            "Mercado Pago",
        ],
        "conceptos": [
            "reparacion aire acondicionado",
            "service notebook",
            "mantenimiento electrico",
            "arreglo cerradura oficina",
            "service impresora",
            "reparacion perdida de agua",
            "mano de obra tecnica",
            "service equipos",
        ],
        "tipos": ["Factura A", "Factura B", "Factura C", "Ticket"],
        "monto": (7_000, 310_000),
    },
    "Bancarios y comisiones": {
        "proveedores": [
            "Banco Galicia",
            "Banco Nacion",
            "Banco Santander Rio",
            "BBVA Argentina",
            "Mercado Pago",
            "Prisma Medios de Pago",
            "Banco Macro",
        ],
        "conceptos": [
            "comision mantenimiento cuenta",
            "comision transferencia",
            "interes descubierto",
            "cargo resumen tarjeta",
            "comision cobro QR",
            "gasto chequera clearing",
            "iva sobre comisiones",
            "cargo administrativo banco",
        ],
        "tipos": ["Ticket", "Recibo", "Factura B"],
        "monto": (600, 85_000),
    },
}

# Texto ambiguo: el mismo proveedor o palabras parecidas, etiqueta verdadera distinta.
CASOS_DIFICILES = [
    ("YPF SA", "CARGA PLAYA 28L", "Ticket", "Combustible y movilidad", (16000, 70000)),
    ("YPF SA", "TICKET PLAYA NAFTA", "Ticket", "Combustible y movilidad", (14000, 65000)),
    ("YPF SA", "CARGA COMBUSTIBLE", "Ticket", "Combustible y movilidad", (15000, 72000)),
    ("YPF Full", "SANDWICH Y CAFE", "Ticket", "Comidas y viaticos", (4500, 20000)),
    ("YPF Full", "ALMUERZO EN SHOP", "Ticket", "Comidas y viaticos", (5000, 22000)),
    ("Shell Select", "CAFE Y MEDIALUNAS", "Ticket", "Comidas y viaticos", (3000, 14000)),
    ("Shell CAPSA", "CARGA COMBUSTIBLE", "Ticket", "Combustible y movilidad", (15000, 72000)),
    ("Axion Energy", "CARGA NAFTA", "Ticket", "Combustible y movilidad", (14000, 68000)),
    ("Puma Energy", "GASOIL FLOTA", "Ticket", "Combustible y movilidad", (16000, 75000)),
    ("Mercado Libre SRL", "COMPRA ML 44921", "Factura B", "Insumos de oficina", (8000, 80000)),
    ("Mercado Libre SRL", "COMPRA ML 88310", "Factura B", "Software y suscripciones", (9000, 95000)),
    ("Mercado Libre SRL", "PAGO ORDEN", "Factura B", "Insumos de oficina", (5000, 60000)),
    ("Mercado Libre SRL", "PAGO ORDEN DIGITAL", "Factura B", "Software y suscripciones", (7000, 70000)),
    ("Telecom Argentina SA", "ABONO MENSUAL", "Factura A", "Servicios", (14000, 80000)),
    ("Telecom Argentina SA", "SERVICIO TECNICO", "Factura A", "Mantenimiento y reparaciones", (18000, 140000)),
    ("Telecom Argentina SA", "FC PERIODO", "Factura A", "Servicios", (12000, 75000)),
    ("Banco Galicia", "DEBITO AUTOMATICO", "Ticket", "Bancarios y comisiones", (1500, 18000)),
    ("Banco Galicia", "DEBITO AUTOMATICO", "Ticket", "Impuestos y tasas", (12000, 180000)),
    ("Banco Galicia", "DEBITO AUTOMATICO", "Ticket", "Servicios", (10000, 90000)),
    ("Banco Nacion", "PAGO SERVICIO", "Ticket", "Servicios", (9000, 70000)),
    ("Banco Nacion", "PAGO SERVICIO", "Ticket", "Bancarios y comisiones", (800, 9000)),
    ("ARCA", "PAGO VEP", "Ticket", "Impuestos y tasas", (15000, 400000)),
    ("ARCA", "TRANSFERENCIA", "Ticket", "Impuestos y tasas", (10000, 120000)),
    ("Personal Flow", "ABONO", "Factura A", "Servicios", (12000, 88000)),
    ("Personal Flow", "SERVICIO", "Factura B", "Mantenimiento y reparaciones", (8000, 50000)),
    ("Estudio Contable Perez y Asoc", "FC C MENSUAL", "Factura C", "Honorarios profesionales", (60000, 420000)),
    ("Estudio Contable Perez y Asoc", "FC C COMPRA", "Factura C", "Insumos de oficina", (5000, 28000)),
    ("Administracion Lopez Propiedades", "PAGO MENSUAL", "Recibo", "Alquiler", (180000, 980000)),
    ("Administracion Lopez Propiedades", "PAGO MENSUAL", "Factura C", "Mantenimiento y reparaciones", (18000, 110000)),
    ("Cabify Argentina", "VIAJE", "Ticket", "Combustible y movilidad", (3500, 28000)),
    ("Cabify Argentina", "PEDIDO", "Ticket", "Comidas y viaticos", (5000, 24000)),
    ("Hotel NH Buenos Aires", "ESTADIA", "Factura A", "Comidas y viaticos", (40000, 160000)),
    ("Hotel NH Buenos Aires", "SALON", "Factura A", "Alquiler", (80000, 350000)),
    ("Mercado Pago", "COMISION", "Ticket", "Bancarios y comisiones", (700, 14000)),
    ("Mercado Pago", "PAGO", "Ticket", "Servicios", (8000, 55000)),
    ("Mercado Pago", "PAGO", "Ticket", "Alquiler", (90000, 400000)),
    ("Mercado Pago", "PAGO", "Ticket", "Honorarios profesionales", (40000, 220000)),
    ("Google Cloud EMEA", "CARGO TARJETA", "Factura B", "Software y suscripciones", (7000, 60000)),
    ("Google Cloud EMEA", "CARGO TARJETA", "Ticket", "Bancarios y comisiones", (600, 4500)),
    ("Municipalidad de Moron", "TASA", "Ticket", "Impuestos y tasas", (7000, 70000)),
    ("Municipalidad de Moron", "CANON", "Recibo", "Alquiler", (35000, 180000)),
    ("Office Depot Argentina", "COMPRA", "Factura A", "Insumos de oficina", (8000, 180000)),
    ("Office Depot Argentina", "COMPRA", "Factura A", "Software y suscripciones", (12000, 70000)),
    ("Edenor SA", "FACTURA", "Factura B", "Servicios", (15000, 120000)),
    ("Edenor SA", "TRABAJO EN TABLERO", "Factura B", "Mantenimiento y reparaciones", (18000, 130000)),
    ("Pago Mis Cuentas", "PAGO", "Ticket", "Servicios", (9000, 80000)),
    ("Pago Mis Cuentas", "PAGO", "Ticket", "Impuestos y tasas", (8000, 150000)),
    ("Debito automatico", "DEB AUT", "Ticket", "Servicios", (8000, 70000)),
    ("Debito automatico", "DEB AUT", "Ticket", "Software y suscripciones", (5000, 40000)),
    ("Debito automatico", "DEB AUT", "Ticket", "Bancarios y comisiones", (700, 8000)),
    ("Debito automatico", "DEB AUT", "Ticket", "Impuestos y tasas", (9000, 160000)),
    ("Prisma Medios de Pago", "CUPON", "Ticket", "Combustible y movilidad", (4000, 35000)),
    ("Prisma Medios de Pago", "CUPON", "Ticket", "Comidas y viaticos", (3500, 28000)),
    ("Prisma Medios de Pago", "CUPON", "Ticket", "Bancarios y comisiones", (500, 6000)),
]

GENERICOS = [
    "pago",
    "pago factura",
    "debito automatico",
    "transferencia",
    "varios",
    "gasto operativo",
    "fc periodo",
    "compra",
    "abono",
    "servicio",
    "cargo",
    "liquidacion",
]

ABREVIATURAS = {
    "factura": ["fc", "fact", "fac"],
    "honorarios": ["hon", "honor", "hons"],
    "alquiler": ["alq", "alqui"],
    "combustible": ["comb", "combust"],
    "servicio": ["serv", "svc"],
    "mantenimiento": ["mant", "mto"],
    "comision": ["comis", "com"],
    "suscripcion": ["suscrip", "abono"],
    "periodo": ["per", "p/"],
    "mensual": ["mens", "m/"],
    "transferencia": ["transf", "trf"],
    "automatico": ["aut", "autom"],
}

CODIGOS_FC = ["FC A", "FC-B", "FAC.C", "TK", "REC", "COMP", "NRO", "DEB AUT", "PAGO"]


def _typo(texto: str, rng: np.random.Generator) -> str:
    if len(texto) < 6:
        return texto
    chars = list(texto)
    i = int(rng.integers(1, len(chars) - 1))
    op = rng.choice(["swap", "drop", "dup", "sub"])
    if op == "swap" and i + 1 < len(chars):
        chars[i], chars[i + 1] = chars[i + 1], chars[i]
    elif op == "drop":
        chars.pop(i)
    elif op == "dup":
        chars.insert(i, chars[i])
    else:
        letras = "aeiou"
        if chars[i].lower() in letras:
            chars[i] = str(rng.choice(list(letras)))
    return "".join(chars)


def _abreviar(texto: str, rng: np.random.Generator) -> str:
    out = texto
    for palabra, opciones in ABREVIATURAS.items():
        if palabra in out.lower() and rng.random() < 0.60:
            reemplazo = str(rng.choice(opciones))
            out = re.sub(rf"\b{re.escape(palabra)}\b", reemplazo, out, flags=re.IGNORECASE)
    return out


def _estilo(texto: str, rng: np.random.Generator) -> str:
    estilo = rng.choice(["upper", "lower", "title", "keep"], p=[0.30, 0.18, 0.22, 0.30])
    if estilo == "upper":
        return texto.upper()
    if estilo == "lower":
        return texto.lower()
    if estilo == "title":
        return texto.title()
    return texto


def _ruido_descripcion(texto: str, rng: np.random.Generator) -> str:
    t = texto
    if rng.random() < 0.32:
        t = _abreviar(t, rng)
    if rng.random() < 0.28:
        t = _typo(t, rng)
    t = _estilo(t, rng)
    if rng.random() < 0.30:
        codigo = str(rng.choice(CODIGOS_FC))
        nro = f"{int(rng.integers(1, 20)):04d}-{int(rng.integers(1, 99999)):08d}"
        t = f"{codigo} {nro} {t}"
    if rng.random() < 0.12:
        t = f"  {t}  "
    if rng.random() < 0.10:
        t = t.replace(" ", "  ")
    return t


def _ruido_proveedor(texto: str, rng: np.random.Generator) -> str:
    t = texto
    if rng.random() < 0.25:
        t = _typo(t, rng)
    if rng.random() < 0.20:
        t = t.replace(" SA", "").replace(" SRL", "").replace(" Argentina", "")
    return _estilo(t, rng)


def _monto(rango: tuple[float, float], rng: np.random.Generator) -> float:
    bajo, alto = rango
    valor = float(np.exp(rng.uniform(np.log(bajo), np.log(alto))))
    return round(valor, 2)


def _fecha(rng: np.random.Generator) -> str:
    inicio = date(2025, 12, 1)
    delta = int(rng.integers(0, 365))
    f = inicio + timedelta(days=delta)
    if rng.random() < 0.55:
        return f.strftime("%d/%m/%Y")
    return f.isoformat()


def _fila_catalogo(categoria: str, rng: np.random.Generator) -> dict:
    info = CATALOGO[categoria]
    # Las estaciones no se usan como proveedor genérico de otras categorías.
    if categoria != "Combustible y movilidad" and rng.random() < 0.38:
        candidatos = [p for p in PROVEEDORES_COMPARTIDOS if p not in ESTACIONES_SERVICIO]
        proveedor = str(rng.choice(candidatos))
    else:
        proveedor = str(rng.choice(info["proveedores"]))
    concepto = str(rng.choice(GENERICOS)) if rng.random() < 0.30 else str(rng.choice(info["conceptos"]))
    tipo = str(rng.choice(info["tipos"] if rng.random() > 0.12 else TIPOS_COMPROBANTE))
    return {
        "fecha": _fecha(rng),
        "proveedor": _ruido_proveedor(proveedor, rng),
        "descripcion": _ruido_descripcion(concepto, rng),
        "tipo_comprobante": tipo,
        "monto": _monto(info["monto"], rng),
        "categoria": categoria,
    }


def _fila_dificil(rng: np.random.Generator) -> dict:
    proveedor, concepto, tipo, categoria, rango = CASOS_DIFICILES[int(rng.integers(0, len(CASOS_DIFICILES)))]
    if rng.random() < 0.18:
        concepto = str(rng.choice(GENERICOS + [concepto]))
    return {
        "fecha": _fecha(rng),
        "proveedor": _ruido_proveedor(proveedor, rng),
        "descripcion": _ruido_descripcion(concepto, rng),
        "tipo_comprobante": tipo if rng.random() > 0.20 else str(rng.choice(TIPOS_COMPROBANTE)),
        "monto": _monto(rango, rng),
        "categoria": categoria,
    }


def generar_dataset(
    n_filas: int = N_FILAS_DEFAULT,
    semilla: int = SEMILLA,
    proporcion_dificil: float = 0.34,
) -> pd.DataFrame:
    """Devuelve un DataFrame reproducible de gastos sinteticos etiquetados."""
    if n_filas < len(CATEGORIAS):
        raise ValueError("n_filas debe alcanzar para cubrir todas las categorias")
    rng = np.random.default_rng(semilla)
    n_dificil = int(round(n_filas * proporcion_dificil))
    n_normal = n_filas - n_dificil

    filas = []
    for categoria in CATEGORIAS:
        filas.append(_fila_catalogo(categoria, rng))
    restantes = n_normal - len(CATEGORIAS)
    for _ in range(max(restantes, 0)):
        categoria = str(rng.choice(CATEGORIAS))
        filas.append(_fila_catalogo(categoria, rng))
    for _ in range(n_dificil):
        filas.append(_fila_dificil(rng))

    df = pd.DataFrame(filas, columns=COLUMNAS_DATOS)
    df = df.sample(frac=1.0, random_state=semilla).reset_index(drop=True)
    return df


def generar_muestra_clasificacion(semilla: int = SEMILLA, n: int = 18) -> pd.DataFrame:
    """Muestra chica SIN etiqueta, para probar clasificar.py."""
    rng = np.random.default_rng(semilla + 7)
    filas = []
    for i in range(n):
        base = _fila_dificil(rng) if i % 3 == 0 else _fila_catalogo(str(rng.choice(CATEGORIAS)), rng)
        fila = {k: base[k] for k in COLUMNAS_DATOS if k != "categoria"}
        if i % 4 == 0:
            entero, dec = f"{fila['monto']:.2f}".split(".")
            miles = f"{int(entero):,}".replace(",", ".")
            fila["monto"] = f"{miles},{dec}"
        filas.append(fila)
    return pd.DataFrame(filas)


def guardar_csv(df: pd.DataFrame, ruta: Path) -> Path:
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(ruta, index=False, sep=";", encoding="utf-8-sig")
    return ruta


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Genera datos SINTETICOS de gastos (ejemplo, no reales).")
    parser.add_argument("--salida", type=Path, default=RUTA_DATOS)
    parser.add_argument("--muestra", type=Path, default=RUTA_MUESTRA)
    parser.add_argument("--filas", type=int, default=N_FILAS_DEFAULT)
    parser.add_argument("--semilla", type=int, default=SEMILLA)
    args = parser.parse_args(argv)

    df = generar_dataset(n_filas=args.filas, semilla=args.semilla)
    guardar_csv(df, args.salida)
    muestra = generar_muestra_clasificacion(semilla=args.semilla)
    guardar_csv(muestra, args.muestra)
    print("DATOS SINTETICOS DE EJEMPLO (no son comprobantes reales).")
    print(f"Dataset etiquetado: {args.salida} ({len(df)} filas)")
    print(f"Muestra a clasificar: {args.muestra} ({len(muestra)} filas)")
    print(df["categoria"].value_counts().sort_index().to_string())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
