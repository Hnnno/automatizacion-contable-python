# 05 · Conciliador automático de extracto bancario

**Portafolio de Gabriel Juarez – Asistente Contable / Administrativo-Contable**

## Problema que resuelve

Conciliar el extracto bancario con el libro banco interno a mano implica cruzar movimiento por movimiento, detectar comisiones e impuestos que el banco debitó y todavía no se registraron, depósitos en tránsito, cheques emitidos que aún no se cobraron y diferencias de importe. Es una tarea repetitiva y propensa a errores.

## Qué hace el script

1. Lee `datos_entrada/extracto_banco.csv` y `datos_entrada/libro_banco_interno.csv`, normaliza fechas y montos y calcula un importe con signo (+ ingreso / − egreso).
2. Cruza los movimientos en tres pasadas:
   - misma referencia + mismo importe → **Conciliado (exacto)**;
   - misma referencia + importe distinto → **Diferencia de importe**;
   - mismo importe + fecha cercana (hasta 5 días) → **Conciliado (por importe y fecha)**.
3. Separa lo que queda sin cruzar en **pendientes en banco** (falta registrar en el libro) y **pendientes en libro** (depósitos en tránsito, cheques emitidos no cobrados).
4. Arma la conciliación bancaria desde ambos lados y verifica que lleguen al mismo saldo conciliado.

## Cómo ejecutarlo

```bash
pip install -r ../requirements.txt
python3 conciliar_banco.py
```

## Qué genera

`Reporte_Conciliacion_Automatica.xlsx` con 4 hojas:

- **Resumen Ejecutivo**: indicadores y conciliación bancaria con fórmulas, estado `CONCILIADA` / `REVISAR`.
- **Conciliados**: pares cruzados con el criterio usado.
- **Pendientes y Diferencias**: pendientes en banco, pendientes en libro y diferencias de importe, con clasificación y acción sugerida.
- **Movimientos**: todos los movimientos de ambos orígenes con su estado (trazabilidad).

## Demostración

Resumen de la corrida de ejemplo: movimientos conciliados, pendientes, diferencia de importe y saldo conciliado por ambos lados.

![Resumen de la conciliación bancaria](../docs/img/05_conciliacion_resumen.webp)

## Datos de ejemplo

Los CSV son **datos ficticios** e incluyen movimientos coincidentes, 2 comisiones bancarias y 1 impuesto no registrados, 1 depósito en tránsito, 1 cheque emitido no cobrado y 1 diferencia de importe.

Resultado de la corrida de prueba: 14 movimientos del extracto y 13 del libro; 10 conciliados exactos; 3 pendientes en banco; 2 pendientes en libro; 1 diferencia de importe ($ 500). Saldo conciliado $ 1.273.550,00 por ambos lados → CONCILIADA.
