# Proyectos Python de automatización contable – Gabriel Juarez

Proyectos en Python + Pandas / SQLite + Excel (openpyxl) y un clasificador de gastos con machine learning, para tareas contables y de soporte IT en Argentina. Todos usan **datos ficticios de ejemplo**.

| Carpeta | Proyecto | Tecnologías |
|---|---|---|
| `04_consolidador_comprobantes_iva/` | Consolida exportaciones de Mis Comprobantes, limpia datos, elimina duplicados y arma el resumen de IVA por alícuota | Python, Pandas, openpyxl |
| `05_conciliador_extracto_bancario/` | Concilia el extracto bancario con el libro banco interno y separa pendientes y diferencias | Python, Pandas, openpyxl |
| `06_control_monotributo_alertas/` | Controla la facturación acumulada de 12 meses contra los topes de Monotributo y genera alertas | Python, SQLite, Pandas, openpyxl |
| `07_sistema_contable_sql/` | Registra asientos de partida doble en SQLite y genera libro diario, mayor, sumas y saldos y cuentas corrientes | Python, SQLite, SQL, Pandas, openpyxl |
| `08_liquidacion_sueldos/` | Liquidación simplificada de sueldos con aportes, neto y recibo demostrativo | Excel, openpyxl |
| `09_flujo_caja_dashboard/` | Tablero de flujo de caja a 12 meses con presupuesto vs. real y gráficos | Excel, openpyxl |
| `10_inventario_soporte_it/` | Inventario de activos IT, garantías y métricas de tickets de soporte | Python, Pandas, openpyxl |
| `11_clasificador_gastos_ml/` | Clasifica gastos y comprobantes sintéticos en categorías contables, con confianza y revisión manual | Python, Pandas, scikit-learn, Streamlit |

## Demostración

Las imágenes salen de corridas reales con los datos ficticios de cada carpeta. No hay datos personales.

### 11 · Clasificador de gastos

Pantalla de carga en modo oscuro, con el archivo de ejemplo y el umbral de confianza.

![Pantalla inicial del clasificador en modo oscuro](docs/img/11_clasificador_inicio_oscuro.webp)

Resultados de la corrida de ejemplo: 18 comprobantes, 5 para revisar, categoría sugerida y barras de confianza verdes, ámbar y rojas.

![Resultados clasificados en modo oscuro, con barras de confianza](docs/img/11_clasificador_resultados_oscuro.webp)

La misma grilla en modo claro.

![Resultados clasificados en modo claro](docs/img/11_clasificador_resultados_claro.webp)

Explicación de un ticket de YPF: el modelo sugiere Combustible y movilidad con 97 % de confianza.

![Explicación de la categoría sugerida](docs/img/11_clasificador_explicacion_oscuro.webp)

Resumen por categoría y gráfico de montos en pesos.

![Resumen y gráfico por categoría en modo oscuro](docs/img/11_clasificador_resumen_oscuro.webp)

Matriz de confusión del entrenamiento con datos sintéticos (exactitud 0,821).

![Matriz de confusión del clasificador](docs/img/11_matriz_confusion.webp)

### 04 · Consolidador de comprobantes IVA

Resumen de la corrida: 3 archivos, 77 filas leídas, 7 duplicados eliminados y 70 comprobantes limpios.

![Resumen del consolidador de IVA](docs/img/04_iva_resumen.webp)

Neto e IVA por alícuota, y posición de IVA del período.

![Resumen de IVA por alícuota](docs/img/04_iva_alicuotas.webp)

### 05 · Conciliador de extracto bancario

Conciliación de ejemplo: 10 movimientos exactos, pendientes, una diferencia de $ 500 y estado CONCILIADA.

![Resumen de la conciliación bancaria](docs/img/05_conciliacion_resumen.webp)

### 06 · Control de Monotributo

Semáforo de la cartera ficticia: 7 OK, 4 en atención, 2 para recategorizar y 2 con riesgo de exclusión.

![Resumen del control de Monotributo](docs/img/06_monotributo_resumen.webp)

Detalle por cliente, con % del tope y semáforo.

![Control de Monotributo por cliente](docs/img/06_monotributo_clientes.webp)

### 07 · Sistema contable SQL

Resumen ejecutivo: 38 asientos, Debe y Haber cuadrados, y resultado del período.

![Resumen del sistema contable SQL](docs/img/07_sql_resumen.webp)

Ingresos y costos de octubre y noviembre de 2026.

![Gráfico de ingresos y costos por mes](docs/img/07_sql_grafico.webp)

### 08 · Liquidación de sueldos

Totales de noviembre 2026 para 8 empleados de ejemplo, con control OK.

![Resumen de la liquidación de sueldos](docs/img/08_sueldos_resumen.webp)

Sueldo neto y aportes por empleado.

![Gráfico de sueldo neto y aportes](docs/img/08_sueldos_grafico.webp)

### 09 · Flujo de caja

Tablero 2026 con saldo final, ingresos, egresos y los gráficos mensuales.

![Tablero de flujo de caja 2026](docs/img/09_caja_tablero.webp)

Ingresos y egresos actualizados por mes.

![Ingresos y egresos por mes](docs/img/09_caja_ingresos_egresos.webp)

Saldo acumulado: presupuesto contra actualizado.

![Saldo acumulado de caja](docs/img/09_caja_saldo.webp)

Egresos por categoría en los meses cerrados.

![Egresos por categoría](docs/img/09_caja_egresos.webp)

Composición anual de los ingresos.

![Composición de ingresos](docs/img/09_caja_composicion.webp)

### 10 · Inventario y soporte IT

Indicadores del corte al 30/11/2026: 40 activos, 60 tickets y 73,6 % de SLA.

![Resumen de inventario IT y soporte](docs/img/10_it_resumen.webp)

Activos por ubicación y estado.

![Activos por ubicación y estado](docs/img/10_it_activos.webp)

Tickets resueltos y pendientes por prioridad.

![Tickets por prioridad](docs/img/10_it_tickets.webp)

## Instalación y ejecución

```bash
pip install -r requirements.txt
cd 04_consolidador_comprobantes_iva && python3 consolidar_comprobantes.py
cd ../05_conciliador_extracto_bancario && python3 conciliar_banco.py
cd ../06_control_monotributo_alertas && python3 control_monotributo.py
```

Cada carpeta tiene su propio README con el detalle.

## Proyectos ampliados

Desde la raíz del repositorio:

```bash
python3 07_sistema_contable_sql/ejecutar_contabilidad.py
python3 10_inventario_soporte_it/analizar_soporte_it.py
python3 11_clasificador_gastos_ml/entrenar.py
python3 11_clasificador_gastos_ml/clasificar.py
streamlit run 11_clasificador_gastos_ml/app.py
```

Las planillas `08_liquidacion_sueldos/08_Liquidacion_Sueldos.xlsx` y `09_flujo_caja_dashboard/09_Flujo_Caja_Dashboard.xlsx` se pueden abrir directamente en Excel o LibreOffice. Cada carpeta incluye el script para regenerarlas.

## Tests

```bash
pip install -r requirements-dev.txt
ruff check .
python -m pytest
```

La suite cubre `parse_monto` (formatos argentinos y anglosajones, miles sin decimales, negativos y espacios), `parse_fecha`, una corrida de la conciliación bancaria de ejemplo y el clasificador de gastos (dataset sintético, pipeline, validación de CSV, fechas, explicación de una predicción y un smoke test de la app). El workflow de GitHub Actions corre `ruff` y `pytest`. Los reportes de esa corrida se escriben en un directorio temporal, no en el repositorio.
