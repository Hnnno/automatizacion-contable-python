# 11 · Clasificador de gastos con machine learning

**Portafolio de Gabriel Juarez – Asistente Contable / Administrativo-Contable**

Esta herramienta propone una **categoría contable** para cada gasto o comprobante (alquiler, servicios, impuestos, etc.) y marca los casos dudosos para revisarlos a mano.

> **Aviso:** el modelo se entrenó con **datos sintéticos de ejemplo**. No son comprobantes reales ni exportaciones de ARCA.

## Inicio rápido (3 pasos)

Desde la raíz del repositorio:

```bash
pip install -r requirements.txt
streamlit run 11_clasificador_gastos_ml/app.py
```

1. Instalá las dependencias.
2. Abrí la aplicación (se abre sola en el navegador).
3. Tocá **Probar con el archivo de ejemplo**, o subí tu CSV.

La pantalla muestra la categoría sugerida, la confianza en porcentaje y un aviso **Revisar** cuando el modelo no está seguro. Podés corregir la categoría y descargar Excel o CSV.

## Cómo está armado

```mermaid
flowchart LR
    A[Datos: CSV de gastos] --> B[Modelo: lee texto, tipo y monto]
    B --> C[Predicción: categoría y confianza]
    C --> D{¿Confianza baja?}
    D -->|Sí| E[Revisión manual]
    D -->|No| F[Categoría aceptada]
    E --> G[Descarga Excel / CSV]
    F --> G
```

1. **Datos.** Cada fila trae fecha, proveedor, descripción, tipo de comprobante y monto.
2. **Modelo.** Junta proveedor + descripción y busca palabras parecidas a las del entrenamiento. También mira si es Factura A/B/C, Ticket o Recibo, y el tamaño del monto.
3. **Predicción.** Elige una de las 10 categorías y dice qué tan seguro está.
4. **Revisión.** Si la confianza queda debajo del umbral, la fila se marca para que una persona la mire.

## Pantallas de la aplicación

Pantalla principal con resultados:

![Resultados de la clasificación](capturas/01_resultados.png)

Explicación de un comprobante:

![Explicación de una fila](capturas/02_explicacion.png)

Resumen por categoría:

![Resumen y gráfico](capturas/03_resumen.png)

## Qué archivo subir

Columnas obligatorias (el orden puede variar; también se aceptan `;` o `,`):

| Columna | Ejemplo |
|---|---|
| `fecha` | `15/03/2026` |
| `proveedor` | `YPF SA` |
| `descripcion` | `carga nafta super` |
| `tipo_comprobante` | `Ticket` |
| `monto` | `25.000,00` o `25000.00` |

En la app hay una **plantilla CSV** y el archivo de ejemplo `datos_entrada/gastos_a_clasificar_EJEMPLO.csv`.

## Glosario corto

- **Exactitud:** de cada 100 comprobantes de prueba, cuántos quedaron en la categoría correcta. En la corrida de ejemplo fue **83,61 %**.
- **F1:** promedio que combina “acertar cuando dice una categoría” y “no dejar pasar los casos de esa categoría”. Sirve cuando hay varias clases. El modelo elegido tuvo F1-macro **0,839**.
- **Confianza:** porcentaje de seguridad del modelo en *esa* fila. No es lo mismo que la exactitud general. Si es baja, conviene revisar.

## Datos sintéticos (no reales)

**No hay datos reales disponibles.** `generar_datos.py` arma un dataset **sintético y reproducible** (semilla 42, 3.600 filas) con ruido típico: abreviaturas, typos, mayúsculas y casos ambiguos (el mismo proveedor en más de una categoría).

Los CSV de `datos_entrada/` llevan `EJEMPLO` en el nombre.

## Cómo se entrenó (detalle)

El modelo **no cambió** en esta etapa de la aplicación. Sigue siendo una regresión logística sobre:

- TF-IDF de palabras y de letras (para tolerar typos);
- tipo de comprobante;
- logaritmo del monto.

Se comparó contra un baseline dummy y un LinearSVC. Ganó la regresión logística.

| Modelo | Exactitud test | F1-macro test |
|---|---:|---:|
| Dummy (clase más frecuente) | 0,129 | 0,023 |
| LinearSVC calibrado | 0,824 | 0,826 |
| **Regresión logística** | **0,836** | **0,839** |

Esos números salen de `python3 entrenar.py` sobre datos sintéticos (2.880 filas de train y 720 de test). **No miden el desempeño con gastos reales.**

![Matriz de confusión del modelo elegido sobre datos sintéticos](matriz_confusion.png)

## Otros comandos

```bash
python3 generar_datos.py
python3 entrenar.py
python3 clasificar.py --entrada datos_entrada/gastos_a_clasificar_EJEMPLO.csv --salida gastos_clasificados_EJEMPLO.xlsx --umbral 0.55
```

`clasificar.py` sigue disponible si preferís la línea de comandos.

## Limitaciones y próximos pasos

- Hay que reentrenar con comprobantes etiquetados por el contador antes de usarlo en un estudio real.
- Las filas dudosas tienen que pasar por revisión humana.
- No reemplaza el criterio profesional ni la normativa de ARCA / IIBB.
- Siguiente paso natural: aprendizaje activo (corregir las filas de baja confianza y volver a entrenar).
