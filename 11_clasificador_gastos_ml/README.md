# 11 · Clasificador de gastos con machine learning

**Portafolio de Gabriel Juarez – Asistente Contable / Administrativo-Contable**

## Problema que resuelve

En un estudio o en la administración de una pyme, cada mes entran tickets, facturas A/B/C y recibos con textos sucios: abreviaturas, mayúsculas, códigos de comprobante y nombres de proveedor incompletos. Imputar a mano si un débito es *Servicios*, *Impuestos y tasas* o *Bancarios y comisiones* consume tiempo y genera diferencias en el libro diario.

Este proyecto entrena un clasificador supervisado que propone una **categoría contable** y un **puntaje de confianza**. Si la confianza queda por debajo de un umbral, la fila se marca como `revisar manualmente`.

## Datos sintéticos (no reales)

**No hay datos reales disponibles.** `generar_datos.py` arma un dataset **sintético y reproducible** (semilla 42, 3.600 filas) de gastos argentinos de ejemplo:

- `fecha`, `proveedor`, `descripcion`, `tipo_comprobante` (Factura A/B/C, Ticket, Recibo), `monto` en ARS y la etiqueta `categoria`.
- Categorías: Alquiler, Servicios, Insumos de oficina, Honorarios profesionales, Impuestos y tasas, Combustible y movilidad, Comidas y viaticos, Software y suscripciones, Mantenimiento y reparaciones, Bancarios y comisiones.
- Ruido realista: abreviaturas (`ALQ`, `HON`, `DEB AUT`), typos, mayúsculas y códigos de factura.
- Casos difíciles: el mismo proveedor en más de una categoría (YPF playa vs. combustible, Mercado Libre insumos vs. software, débitos bancarios que pueden ser impuestos o servicios) y descripciones genéricas (`PAGO`, `CUPON`, `varios`).

Los CSV de `datos_entrada/` llevan `EJEMPLO` en el nombre. **Son datos ficticios de demostración, no comprobantes de clientes ni de ARCA.**

## Enfoque

1. Se arma un texto único con `proveedor + descripcion`.
2. Un `ColumnTransformer` combina:
   - TF-IDF de palabras (unigramas y bigramas);
   - TF-IDF de n-gramas de caracteres (`char_wb`, 3 a 5), útil con typos;
   - one-hot del tipo de comprobante;
   - `log(1 + monto)` estandarizado.
3. Se comparan tres modelos con split estratificado 80/20 y validación cruzada de 5 folds sobre el train:
   - baseline `DummyClassifier` (clase más frecuente);
   - `LogisticRegression`;
   - `LinearSVC` calibrado para obtener probabilidades.
4. Se elige el modelo con mayor F1-macro en el conjunto de prueba, se reentrena con todas las filas y se guarda con `joblib`.

## Métricas obtenidas

Corrida reproducible con `python3 entrenar.py` sobre el dataset sintético (semilla 42, 2.880 filas de train y 720 de test). **Estos números miden el desempeño sobre datos de ejemplo, no sobre gastos reales.**

| Modelo | CV F1-macro (media) | Exactitud test | F1-macro test |
|---|---:|---:|---:|
| Dummy (clase más frecuente) | 0,023 | 0,129 | 0,023 |
| LinearSVC calibrado | 0,829 | 0,824 | 0,826 |
| **Regresión logística** | 0,821 | **0,836** | **0,839** |

El modelo elegido es **regresión logística**: exactitud **83,61 %** y F1-macro **0,839**. El baseline dummy queda muy por debajo, así que el pipeline sí aprende señal de texto, tipo y monto.

Reporte por clase en el test (regresión logística):

| Categoría | Precisión | Recall | F1 | Soporte |
|---|---:|---:|---:|---:|
| Alquiler | 0,88 | 0,89 | 0,89 | 65 |
| Servicios | 0,75 | 0,82 | 0,78 | 93 |
| Insumos de oficina | 0,83 | 0,76 | 0,79 | 63 |
| Honorarios profesionales | 0,89 | 0,87 | 0,88 | 55 |
| Impuestos y tasas | 0,72 | 0,78 | 0,75 | 73 |
| Combustible y movilidad | 0,90 | 0,84 | 0,87 | 75 |
| Comidas y viaticos | 0,89 | 0,82 | 0,85 | 85 |
| Software y suscripciones | 0,79 | 0,82 | 0,80 | 67 |
| Mantenimiento y reparaciones | 0,89 | 0,84 | 0,87 | 69 |
| Bancarios y comisiones | 0,90 | 0,92 | 0,91 | 75 |

Las confusiones más frecuentes aparecen donde el texto es ambiguo: *Servicios* vs. *Impuestos y tasas*, e *Insumos de oficina* vs. *Software y suscripciones*.

![Matriz de confusión del modelo elegido sobre datos sintéticos](matriz_confusion.png)

El detalle queda en `modelo/metricas.json`.

## Cómo ejecutarlo

```bash
pip install -r ../requirements.txt
python3 generar_datos.py
python3 entrenar.py
python3 clasificar.py
```

`entrenar.py` genera el dataset si no existe, compara los modelos, guarda `modelo/clasificador_gastos.joblib`, `modelo/metricas.json` y `matriz_confusion.png`.

Clasificar otro archivo:

```bash
python3 clasificar.py --entrada datos_entrada/gastos_a_clasificar_EJEMPLO.csv --salida gastos_clasificados_EJEMPLO.xlsx --umbral 0.55
```

La salida (CSV o Excel) agrega `categoria_predicha`, `confianza` y `revision`. Con `--umbral` se cambia el corte para marcar `revisar manualmente`. El Excel incluye hojas de resumen y aviso.

## Limitaciones y próximos pasos

- El modelo se entrenó **solo con datos sintéticos**. En un estudio real hay que reentrenar con comprobantes etiquetados por el contador (plan de cuentas propio, proveedores habituales y criterios de imputación).
- Algunas filas sintéticas son deliberadamente ambiguas; en producción esas deberían ir a revisión humana, no imputarse a ciegas.
- No reemplaza el criterio profesional ni la normativa de ARCA / IIBB.
- Siguientes pasos: etiquetar un lote real, medir el error por cliente, y usar **aprendizaje activo** (pedir revisión de las filas de baja confianza y reentrenar con esas correcciones).
