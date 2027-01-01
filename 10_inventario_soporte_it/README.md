# 10 · Inventario IT y soporte técnico

**Portafolio de Gabriel Juarez**

## Descripción

Automatiza el control de activos informáticos y de tickets de soporte de un comercio ficticio con varias sucursales. Incluye terminales POS, impresoras fiscales, computadoras y equipos de red. **Todos los registros son datos de ejemplo ficticios.** Es un análisis de archivos CSV; no se conecta a Jira ni a otros sistemas.

## Qué hace

1. Lee `datos_entrada/activos_EJEMPLO.csv` y `datos_entrada/tickets_EJEMPLO.csv`.
2. Valida identificadores duplicados, fechas, estados y la relación entre tickets y activos.
3. Genera `Reporte_Inventario_Soporte_IT.xlsx` con:
   - resumen de indicadores y gráficos nativos;
   - activos por ubicación y estado;
   - garantías vencidas y próximas a vencer en 30 o 90 días, excluyendo equipos dados de baja;
   - tickets resueltos, pendientes y cancelados;
   - cumplimiento de SLA, promedio y mediana del tiempo de resolución por prioridad;
   - detalle completo del inventario y de los tickets.

Los SLA son supuestos de ejemplo, medidos en horas corridas: Crítica 4 h, Alta 8 h, Media 24 h y Baja 72 h. El cumplimiento se calcula sobre los tickets resueltos; los pendientes vencidos se informan por separado. Los tickets cancelados no intervienen en los tiempos ni en el SLA.

## Demostración

Indicadores del corte al 30/11/2026: activos, tickets, SLA y tiempos de resolución.

![Resumen de inventario IT y soporte](../docs/img/10_it_resumen.webp)

Activos por ubicación y estado.

![Activos por ubicación y estado](../docs/img/10_it_activos.webp)

Tickets resueltos y pendientes por prioridad.

![Tickets por prioridad](../docs/img/10_it_tickets.webp)

## Ejecución

Requiere Python 3.10 o superior.

```bash
pip install pandas openpyxl
cd 10_inventario_soporte_it
python3 analizar_soporte_it.py
```

La fecha de corte predeterminada es **30/11/2026 18:00 (hora de Argentina)**, para que el resultado sea reproducible. Podés indicar otra fecha:

```bash
python3 analizar_soporte_it.py --corte "2026-12-05 18:00" --salida Reporte_Inventario_Soporte_IT.xlsx
```

Usá `--entrada` para leer otra carpeta con archivos del mismo nombre y formato (CSV en UTF-8, separados por punto y coma). `python3 generar_datos_ejemplo.py` vuelve a crear los datos ficticios.
