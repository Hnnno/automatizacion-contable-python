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
