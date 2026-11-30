# LIT — memoria V4 sin cambios de reglas

Build: `2026-11-30 · lit-compact-memory-v4`.

## Qué instalar

Hay dos alternativas; elegir **una sola**:

- `MOTHER_BASE_Memoria_V4_2026-11-30.zip`: conserva el diseño anterior.
- `MOTHER_BASE_Tactical_CODEC_Memoria_V4_2026-11-30.zip`: incluye el estilo
  Tactical CODEC aprobado y este mismo arreglo de memoria.

Ambas usan el mismo núcleo y las mismas funciones de negocio. No cargar el ZIP
visual anterior encima de V4: contiene una versión previa de los archivos LIT.

Descomprimir y cargar el contenido desde la raíz de `main`, conservando sus
carpetas. No subir el ZIP como archivo ni crear otro nivel `MOTHER_BASE-main`.
`modules/compact_rows.py` es obligatorio, no subir sólo `modelo_abasto.py`.
El paquete no contiene secretos ni cambia dependencias.

Antes de reiniciar, descargar cualquier planeación que se necesite conservar.
Reiniciar una vez sin corridas activas, para liberar los objetos de la versión
anterior; cargar insumos nuevamente y validar una corrida real controlada.
El sello de la corrida/Excel debe mostrar `lit-compact-memory-v4`.

## Diagnóstico que motivó el cambio

El log recibido muestra 307.708 pares de stock y 339.022 pares de catálogo.
En una corrida, RSS pasó de 683 MiB tras catálogos a 1.396 MiB antes de Naked y
2.086 MiB después de Otacon. Este último produjo 225.336 filas de reporte pese
a un máximo de 11.000 tareas. En otra, la protección detuvo el proceso antes
de Otacon, con margen del contenedor prácticamente agotado.

No era un error de importación de CSV ni del cálculo DDMRP: el volumen de
estructuras simultáneas ya agotaba memoria antes de ejecutar Venom.

## Decisión técnica

Se modifica **la representación y vida útil de los datos**, no el algoritmo.
No se introduce un nuevo engine, una reserva previa, una replaneación, otro
orden de ejecución ni una reducción del universo.

1. Las filas grandes de entrada, preparación y reporte usan `CompactRow`: un
   esquema de columnas compartido e inmutable y valores propios por fila, en
   lugar de una tabla hash completa por cada fila. Mantiene acceso por nombre,
   orden de inserción, valores originales, modificaciones independientes y
   semántica de copia superficial en los puntos donde antes se copiaba un dict.
2. Las referencias repetidas de archivos y trazabilidad usan conjuntos
   inmutables compartidos por corrida. El pool es limitado a 8.192 entradas.
   Si se llena, deja de deduplicar entradas nuevas: **no descarta información**.
3. Tras ordenar requerimientos, el motor deja de retener cada fila enriquecida
   ya consumida. Las filas necesarias para la segunda pasada se conservan por
   su propia referencia. No cambia el orden ni se elimina la segunda pasada.
4. Se liberan colas Naked ya consumidas. Se conserva el contador necesario para
   atribuir correctamente las líneas posteriores, sin retener el objeto entero.
5. Se añaden mediciones alrededor de la consolidación Fountain9. El mensaje de
   memoria ya no recomienda revisar el CSV como si se hubiera probado un fallo
   de datos.

Los esquemas compartidos tienen cachés acotadas y no contienen inventario ni
valores de los usuarios. No se requieren SQLite, Polars, servicios externos o
paquetes adicionales. El tipo interno de algunas filas pasa de `dict` a un
`MutableMapping`; los lectores/exportadores de esta versión usan su interfaz
de mapping. Integraciones externas que exijan `type(row) is dict` o serialicen
directamente esos objetos deben convertirlos con `dict(row)`.

## Lo que permanece igual

- Fórmulas, precisión numérica y criterios de orden/prioridad.
- Cantidades DOI/MOV, mínimos, stock, capacidad y tareas.
- CODEC, prioridad Chedraui, PILOTO, SCHEDULE y restricciones.
- Reglas COPÉRNICO, storages, insumos y owners.
- Orden de engines, segunda pasada y conciliación incremental Venom.
- Separación de pedido normal/Venom, fechas y volumetría independiente.
- Reglas de SWA, universos y comparación Fountain9.
- Contenido operativo y formato de Excel/CSV; no se elimina detalle para ahorrar RAM.
- Protecciones de tiempo/memoria: no se bajó el umbral preventivo de 64 MiB.

## Comparación de corrida completa

Prueba sintética en procesos nuevos, sin red ni tracemalloc: 80 tiendas,
340.000 pares de catálogo, 225.360 requerimientos, un origen 444, Naked/Otacon,
AVL y preventivo habilitados, Venom activo, máximo 11.000 tareas. Se generaron
los entregables completos, incluido Excel con 341.353 filas de datos en
BASE_TRANSFERS, auditorías, PDF y ZIP. No son los archivos productivos del usuario.

| Medición | Versión anterior V3 | V4 |
| --- | ---: | ---: |
| Pico RSS durante la corrida | 1.774,82 MiB | 946,29 MiB |
| Duración del pipeline | 126,65 s | 132,58 s |
| Tareas finales | 11.000 | 11.000 |
| Tareas normales | 7.240 | 7.240 |
| Tareas Venom | 3.760 | 3.760 |
| Unidades finales | 69.050 | 69.050 |
| SWA ganado | 0,8000 | 0,8000 |
| Segmentos Bulk | 9.912 + 1.088 filas | 9.912 + 1.088 filas |

Reducción de pico RSS observada: **46,7%**. En esta prueba se intercambiaron
aproximadamente seis segundos de tiempo por el ahorro de memoria. No prometer
que también será más rápido ni extrapolar el porcentaje a cualquier input.

Se compararon todos los CSV y las hojas completas del Excel, no una muestra:

- Bulks y CSV de auditoría idénticos byte a byte.
- Conciliación Venom idéntica salvo `reconciliation_seconds`, una medición.
- Todas las hojas del Excel idénticas en su XML de datos salvo la celda BUILD
  de RESUMEN, que identifica la nueva versión.
- El PDF se generó; no se afirma identidad binaria de PDF/ZIP, que contienen
  metadatos y logs variables de ejecución.

La herramienta reproducible `tests/benchmark_memory_equivalence.py` compara
CSV y valores del Excel, normalizando sólo BUILD y tiempo de conciliación:

```bash
python tests/benchmark_memory_equivalence.py --source-root /ruta/a/la/version --stores 80 --skus 4250 --input-skus 2817 --venom
```

Ejecutar el mismo script en procesos nuevos apuntando a cada versión. El tamaño
de prueba exige recursos y genera archivos temporales; no ejecutarlo dentro de
la aplicación productiva mientras se está planeando.

## Regresiones

- Ocho pruebas nuevas de almacenamiento, incluidos 150 escenarios aleatorios
  con dos orígenes comparados contra representación de diccionarios.
- Otros 150 escenarios se contrastaron con el módulo V3 anterior: filas,
  orden, asignaciones, capacidad, tareas y advertencias idénticos.
- Conjunto extendido: 281 funciones aprobadas y los mismos 29 fallos históricos
  ya documentados en V3; no se alteraron reglas para forzarlos a pasar.
- El paquete visual usa el mismo modelo y funciones de negocio que el clásico;
  sus ocho pruebas de tema y las ocho de almacenamiento pasan.

```bash
python -m unittest tests.test_compact_rows -v
python -m compileall -q modelo_abasto.py modules/compact_rows.py modules/les_enfants_terribles.py
```

## Límites y aceptación productiva

No se ha ejecutado esta versión con el DATA_TRANSFERS y los uploads reales del
incidente ni dentro de su contenedor Streamlit/Python 3.14. La validación local
usa interfaz simulada y Python 3.12. No se garantiza que cualquier archivo entre
en cualquier límite de hosting.

La memoria del navegador/gestor de uploads, otras sesiones, cachés, número de
orígenes y datos adicionales también cuentan. No comparar directamente el RSS
local con `headroom_mib`: éste mide margen del contenedor, no sólo el proceso.

Conservar el nuevo log de una corrida real y comprobar `run.completed`, tareas,
SWA, filas de Bulk y estado de conciliación. Si vuelve a activarse la protección,
no deshabilitarla: identificar la nueva etapa limitante. Guardar el ZIP en Drive
o descargarlo; un reinicio puede borrar estado y archivos temporales.
