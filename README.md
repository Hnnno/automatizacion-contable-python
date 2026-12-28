# Proyectos Python de automatización contable – Gabriel Juarez

Tres proyectos en Python + Pandas / SQLite + Excel (openpyxl) orientados al trabajo de un asistente contable en Argentina. Todos usan **datos ficticios de ejemplo**.

| Carpeta | Proyecto | Tecnologías |
|---|---|---|
| `04_consolidador_comprobantes_iva/` | Consolida exportaciones de Mis Comprobantes, limpia datos, elimina duplicados y arma el resumen de IVA por alícuota | Python, Pandas, openpyxl |
| `05_conciliador_extracto_bancario/` | Concilia el extracto bancario con el libro banco interno y separa pendientes y diferencias | Python, Pandas, openpyxl |
| `06_control_monotributo_alertas/` | Controla la facturación acumulada de 12 meses contra los topes de Monotributo y genera alertas | Python, SQLite, Pandas, openpyxl |

## Instalación y ejecución

```bash
pip install -r requirements.txt
cd 04_consolidador_comprobantes_iva && python3 consolidar_comprobantes.py
cd ../05_conciliador_extracto_bancario && python3 conciliar_banco.py
cd ../06_control_monotributo_alertas && python3 control_monotributo.py
```

Cada carpeta tiene su propio README con el detalle.

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest
```

La suite cubre `parse_monto` (formatos argentinos y anglosajones, miles sin decimales, negativos y espacios), `parse_fecha` y una corrida de la conciliación bancaria de ejemplo. Los reportes de esa corrida se escriben en un directorio temporal, no en el repositorio.
