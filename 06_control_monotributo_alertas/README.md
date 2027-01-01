# 06 · Control de Monotributo con alertas

**Portafolio de Gabriel Juarez – Asistente Contable / Administrativo-Contable**

## Problema que resuelve

Un estudio contable con muchos clientes monotributistas necesita saber, todos los meses, quién se está acercando al tope de su categoría para anticipar la recategorización o un riesgo de exclusión. Hacerlo cliente por cliente en planillas es lento.

## Qué hace el script

1. Lee `datos_entrada/facturacion_clientes.csv` (facturación mensual) y `datos_entrada/topes_monotributo_EJEMPLO.csv`.
2. Carga los datos en una base **SQLite** local (`control_monotributo.db`) con tablas `clientes`, `facturacion` y `topes`.
3. Con consultas SQL calcula, por cliente, la facturación acumulada de los **últimos 12 meses** (ventana móvil hasta el último período cargado) y el **% utilizado del tope** de su categoría.
4. Asigna el semáforo: `OK` (hasta 80 %), `Atención (>80%)`, `Recategorizar (>95%)`, `Riesgo Exclusión (>100%)`.
5. Exporta `Reporte_Control_Monotributo.xlsx`, donde el % del tope y el semáforo también se recalculan con fórmulas de Excel.

## Cómo ejecutarlo

```bash
pip install -r ../requirements.txt
python3 control_monotributo.py
```

## Qué genera

- **Resumen Ejecutivo**: clientes por semáforo (`COUNTIF`), alertas disparadas, lista de clientes con alerta y gráfico.
- **Control por cliente**: acumulado 12 meses, tope, % utilizado con barra de datos, margen hasta el tope y semáforo con formato condicional.
- **Facturación mensual**: matriz cliente × mes con acumulado (`SUM`).
- **Topes de referencia**: tabla de topes usada.

## Demostración

Semáforo de la cartera ficticia y clientes con alerta.

![Resumen del control de Monotributo](../docs/img/06_monotributo_resumen.webp)

Detalle por cliente, con acumulado de 12 meses, % del tope y semáforo.

![Control de Monotributo por cliente](../docs/img/06_monotributo_clientes.webp)

## Datos de ejemplo

La facturación es **ficticia**: 15 clientes monotributistas × 12 meses (12/2025 a 11/2026). Los topes son **Topes de referencia de ejemplo — actualizables según tabla vigente ARCA**; para usar datos reales alcanza con reemplazar el CSV de topes.

Resultado de la corrida de prueba: 180 registros cargados, 15 clientes → 7 OK, 4 Atención (>80%), 2 Recategorizar (>95%), 2 Riesgo Exclusión (>100%): **8 alertas**.
