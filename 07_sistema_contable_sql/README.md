# 07 · Sistema contable en SQLite

**Portafolio de Gabriel Juarez**

## Descripción

Base de datos contable de partida doble para una distribuidora ficticia. Carga asientos de octubre y noviembre de 2026 y genera libros e informes en Excel. **Todos los registros son datos de ejemplo ficticios.**

## Qué hace

1. Crea una base SQLite a partir de `esquema.sql` y carga `datos_ejemplo.sql`.
2. Verifica la integridad referencial y que cada asiento tenga al menos dos renglones y el mismo total en Debe y Haber.
3. Ejecuta con Pandas las consultas de `consultas.sql`.
4. Exporta `Reporte_Sistema_Contable_SQL.xlsx`.

Las tablas principales son `plan_cuentas`, `asientos` y `renglones`, complementadas por `terceros` (clientes y proveedores). Los importes se almacenan en centavos enteros para evitar errores de redondeo. Las restricciones impiden registrar renglones inválidos y exigen identificar el cliente o proveedor en las cuentas correspondientes.

## Informes

- **Resumen ejecutivo:** controles de cuadre, disponibilidades, deudas y resultado del período.
- **Libro diario:** renglones en orden cronológico.
- **Libro mayor:** movimientos y saldo acumulado por cuenta, calculado con funciones de ventana de SQL.
- **Sumas y saldos:** sumas del Debe y del Haber y saldos deudores o acreedores.
- **Clientes y proveedores:** saldo pendiente por tercero, incluido uno sin movimientos.
- **Resultado mensual:** ingresos, costos y gastos de cada mes.
- **Plan de cuentas:** código, nombre, rubro y naturaleza.

## Ejecución

Requiere Python 3.10 o superior.

```bash
pip install pandas openpyxl
cd 07_sistema_contable_sql
python3 ejecutar_contabilidad.py
```

La base se trabaja en memoria. Para guardar una copia opcional:

```bash
python3 ejecutar_contabilidad.py --db contabilidad.db --salida Reporte_Sistema_Contable_SQL.xlsx
```

El archivo `datos_ejemplo.sql` ya viene incluido; `python3 generar_datos_ejemplo.py` permite regenerarlo.

## Demostración

Resumen ejecutivo de la corrida de ejemplo: asientos, cuadre de Debe y Haber, disponibilidades y resultado del período.

![Resumen del sistema contable SQL](../docs/img/07_sql_resumen.webp)

Ingresos y costos de octubre y noviembre de 2026.

![Gráfico de ingresos y costos por mes](../docs/img/07_sql_grafico.webp)

## Alcance

Es un modelo simplificado con fines demostrativos. No calcula depreciaciones, impuesto a las ganancias ni cierre de ejercicio. Para cargar otros asientos, editá `datos_ejemplo.sql`; el ejecutor detiene el proceso si encuentra un asiento desbalanceado.
