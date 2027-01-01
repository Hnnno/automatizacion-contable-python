# 08 · Liquidación de sueldos simplificada

**Portafolio de Gabriel Juarez**

Plantilla de Excel con fórmulas para calcular la liquidación mensual de hasta 20 empleados. Incluye ocho empleados ficticios. **Todos los registros son datos de ejemplo ficticios.**

## Contenido de `08_Liquidacion_Sueldos.xlsx`

- **Resumen:** totales de sueldos brutos, aportes y netos, control de cuadre y gráfico.
- **Liquidación:** básico, antigüedad, presentismo, horas extra con recargos del 50% y 100%, aportes del empleado y neto.
- **Recibo:** modelo demostrativo que se actualiza al elegir el legajo en la celda C4.
- **Parámetros:** porcentajes y criterios editables.

Las celdas amarillas con texto azul son editables. No hace falta ejecutar código para usar el archivo.

## Demostración

Totales de noviembre 2026 para los 8 empleados de ejemplo, con control de liquidación en OK.

![Resumen de la liquidación de sueldos](../docs/img/08_sueldos_resumen.webp)

Sueldo neto y aportes por empleado.

![Gráfico de sueldo neto y aportes](../docs/img/08_sueldos_grafico.webp)

## Criterios

Aportes del empleado: jubilación **11%**, obra social **3%** y PAMI/INSSJP (Ley 19.032) **3%**. Se contrastaron con la publicación oficial [Tributos vigentes al 30/06/2026](https://www.argentina.gob.ar/sites/default/files/tributos_vigentes_-_periodo_al_30.06.2026.pdf), consultada el 29/12/2026.

**Los porcentajes son referenciales y la plantilla es simplificada: no aplica reglas específicas de convenios.** La antigüedad (1% por año), el presentismo (un doceavo de básico más antigüedad) y el divisor de 200 horas son supuestos editables del ejemplo. No incluye topes de base imponible, SAC, Ganancias ni contribuciones patronales. El recibo no tiene validez legal.

## Regenerar la planilla

```bash
pip install openpyxl
python3 generar_liquidacion.py
```

Al regenerarla se sobrescribe el archivo con los datos de ejemplo.
