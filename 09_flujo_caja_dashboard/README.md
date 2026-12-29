# 09 · Tablero de flujo de caja a 12 meses

**Portafolio de Gabriel Juarez**

Planilla de Excel para seguir y proyectar la caja de un comercio ficticio durante 2026. **Todos los importes son datos de ejemplo ficticios.** El escenario demostrativo considera enero a septiembre como meses cerrados y octubre a diciembre como proyectados.

## Contenido de `09_Flujo_Caja_Dashboard.xlsx`

- **Tablero:** indicadores y cuatro gráficos nativos de Excel: ingresos y egresos mensuales, saldo acumulado, egresos presupuestados contra reales y composición de ingresos.
- **Flujo de caja:** ingresos y egresos por categoría, flujo neto, saldo acumulado y alertas de liquidez.
- **Presupuesto:** valores previstos para los 12 meses.
- **Real:** valores efectivos de los meses cerrados.
- **Presupuesto vs Real:** desvíos por categoría, considerando únicamente los meses cerrados. Un impacto positivo es favorable para la caja.
- **Parámetros y uso:** saldo inicial, saldo mínimo deseado y estado de cada mes.

## Uso

Editá las celdas amarillas e ingresá los egresos como importes positivos. Cerrá los meses en orden, marcándolos como **Sí** en **Parámetros y uso** después de cargar sus valores reales. La planilla recalcula los totales y los gráficos automáticamente.

## Regenerar la planilla

```bash
pip install openpyxl
python3 generar_flujo_caja.py
```

Al regenerarla se sobrescribe el archivo con los datos de ejemplo.
