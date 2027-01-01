# 04 · Consolidador de comprobantes IVA

**Portafolio de Gabriel Juarez – Asistente Contable / Administrativo-Contable**

## Problema que resuelve

Los estudios contables descargan de *Mis Comprobantes* (ARCA) varios CSV de compras y ventas que vienen desordenados: fechas en formatos distintos (`DD/MM/YYYY` y `YYYY-MM-DD`), CUIT con y sin guiones, denominaciones con espacios de más, montos con coma o punto decimal y comprobantes repetidos entre exportaciones. Limpiar todo eso a mano en Excel lleva tiempo y es fácil duplicar importes en la liquidación de IVA.

## Qué hace el script

1. Lee todos los CSV de `datos_entrada/` (detecta el separador y la codificación).
2. Normaliza fechas, CUIT al formato `XX-XXXXXXXX-X` (y valida el dígito verificador), textos y montos.
3. Clasifica cada archivo como *Compras (recibidos)* o *Ventas (emitidos)* según su nombre y toma el CUIT de la contraparte que corresponde.
4. Detecta duplicados (mismo tipo, punto de venta, número y CUIT) y los registra en la hoja **Auditoría descartes**, indicando qué fila se conservó.
5. Infiere la alícuota de IVA (0 %, 10,5 %, 21 %, 27 %), pone las notas de crédito en negativo y controla que el total cierre (neto + IVA + exentos + otros tributos).
6. Exporta `Reporte_Comprobantes_Limpios_IVA.xlsx`.

## Cómo ejecutarlo

```bash
pip install -r ../requirements.txt
python3 consolidar_comprobantes.py
```

Opciones: `--entrada <carpeta_csv>` y `--salida <archivo.xlsx>`.

## Qué genera

`Reporte_Comprobantes_Limpios_IVA.xlsx` con 4 hojas:

- **Resumen**: indicadores del proceso y totales por operación (con fórmulas).
- **Comprobantes limpios**: detalle normalizado, con control de totales y observaciones.
- **Resumen por alícuota**: neto e IVA por alícuota para compras y ventas (`SUMIFS`/`COUNTIFS`) y posición de IVA del período (débito − crédito).
- **Auditoría descartes**: duplicados eliminados y filas inválidas, con archivo y fila de origen.

## Demostración

Resumen de la corrida con los CSV de ejemplo: 3 archivos, 7 duplicados eliminados y 70 comprobantes limpios.

![Resumen del consolidador de IVA](../docs/img/04_iva_resumen.webp)

Neto e IVA por alícuota, y saldo técnico del período.

![Resumen de IVA por alícuota](../docs/img/04_iva_alicuotas.webp)

## Datos de ejemplo

Los 3 CSV de `datos_entrada/` (con `EJEMPLO` en el nombre) son **datos ficticios** creados para la demostración, con 7 duplicados intencionales. `generar_datos_ejemplo.py` los regenera.

Resultado de la corrida de prueba: 3 archivos, 77 filas leídas, 7 duplicados eliminados, 70 comprobantes limpios, 0 filas inválidas.
