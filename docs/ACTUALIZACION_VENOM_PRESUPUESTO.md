# Venom: conciliación final y protección de recursos

Versión: 2026-11-30 · venom-reconciliation-v2.

## Cargar en GitHub

Descomprimir este ZIP y cargar el contenido desde la raíz de `main`, conservando
las carpetas `engines`, `modules`, `tests` y `docs`. Reemplazar los archivos del
mismo nombre. Este paquete sustituye al ZIP de reserva anticipada; no cargar
después una versión anterior de esos archivos. No modifica MSF ni requiere nuevas
hojas o dependencias.

## Lógica elegida

No se reserva inventario ni se reduce el presupuesto antes de Naked/Otacon.
La planeación normal termina primero: Naked → Otacon → Solidus → Shalashaska →
Liquid → Kazuhira, si están activos. Se resuelve OWNER y después se concilia
Venom, antes de reportes y archivos.

- Venom evalúa DDMRP con la planeación normal efectivamente conservada, según
  el toggle de considerar planeación actual.
- Si necesita una tarea sin espacio, retira una tarea normal de menor pérdida
  marginal de SWA. Si otra tarea normal sigue cubriendo ese tienda-SKU, el
  retiro tiene pérdida marginal de cobertura cero. Al retirar la última, pesa
  el SWA del par. La entrega futura de Venom no se usa para disfrazar esa pérdida.
- Si el stock está comprometido en pedidos normales, puede liberar tareas que
  usan ese origen-SKU. Nunca convierte stock bloqueado en stock disponible.
- Cada retiro actualiza el stock y On-Order. Sólo se vuelve a evaluar el par
  afectado si pertenece al universo Venom. No se repite la corrida completa.
- Las tareas normales sólo se retiran y Venom sólo aumenta su asignación dentro
  de la necesidad final. No hay un ciclo de recortar y volver a crear pedidos.
- Cada combinación por owner cuenta su costo operativo. Venom y normal son
  pedidos distintos aunque compartan origen, destino, SKU y owner.
- Con Venom activo, Kazuhira no puede saltarse el máximo global de tareas.

La selección es una heurística greedy determinista, no una prueba de óptimo
global de SWA. Prioriza minimizar la pérdida al hacerle espacio a Venom, pero
no garantiza mantener el mismo SWA de una corrida sin restricciones.

No hay porcentaje fijo para Venom. Si su necesidad válida ocupa todo el
presupuesto, puede desplazar todos los pedidos normales. Si ni Venom completo
cabe, también queda limitado por tareas/stock/capacidad; no se inventan recursos.
Activarlo no obliga a generar envíos si no hay ADU, necesidad, stock o rutas válidas.

## Protección de Streamlit

- Reutiliza la misma base y las filas existentes; mantiene índices y contadores
  sobre la asignación, no otra copia de DATA_TRANSFERS.
- Carga el lookup Venom una sola vez. La emisión final usa las asignaciones
  aprobadas, sin volver a construir el universo completo de candidatos.
- Indexa stocks por owner una vez para evitar barrer toda la tabla por cada SKU.
- Una sola compactación de asignaciones, una pasada de actualización de reportes
  y una validación final de stock, owners, unidades y tareas.
- Límite preventivo de 15 segundos para preparar/seleccionar el ajuste. No es
  un timeout de toda la app: la lectura inicial, validación, emisión y exportación
  siguen teniendo sus propios costos.
- Si Linux expone la memoria del contenedor, vigila el margen libre y estima el
  costo de emitir las filas seleccionadas. Umbral preventivo: 64 MiB libres.
  Es una protección de mejor esfuerzo, no una garantía frente a un OOM externo.

Si alcanza una protección, NO reinicia la corrida ni repite LIT: conserva sólo
las decisiones válidas ya tomadas y muestra un aviso visible de conciliación
incompleta. Si no había recursos para iniciar, no recorta el pedido normal.
Puede quedar parte de Venom pendiente. El CSV `Conciliacion_Venom_<fecha>.csv`,
incluido en la descarga, informa tiempos, recortes, evaluaciones y protecciones.

## Se mantiene

- Venom separado y con PLANNED_DATE = fecha de corrida + 4 días, sin apóstrofo.
- Fechas normales por storage y volumen independiente de Venom con su toggle.
- Partición de Bulks por destino incorporada anteriormente.
- Reportes, stock y tareas basados en la asignación final. Los recortes se
  identifican como `CORTE POR CAPACIDAD DE TAREAS · VENOM`.

## Pruebas y rendimiento

Pruebas nuevas: reserva artificial eliminada, SWA marginal, DDMRP tras retirar
el mismo par, toggle de On-Order, activación en cascada de candidatos, stock
compartido, owners, fechas separadas, capacidad independiente, protección de
tiempo/memoria y corridas integrales con Kazuhira/Shalashaska/Liquid. Incluye
100 escenarios aleatorios de inventario y tareas.

Medición sintética en este entorno, sólo de la conciliación adicional:

| Caso | Normal final | Venom | Tareas totales | Tiempo aproximado |
| --- | ---: | ---: | ---: | ---: |
| 15,000 normales iniciales; 1,000 candidatos Venom | 14,000 | 1,000 | 15,000 | 0.3 s |
| 15,000 normales iniciales; 15,000 candidatos Venom | 0 | 15,000 | 15,000 | 1.0 s |

En el primer caso, tracemalloc registró ~33 MiB de memoria Python adicional;
con la instrumentación de memoria encendida tardó ~2.6 s. No incluye la memoria
previa de la base, el proceso entero, lectura de archivos ni exportación.
Reproducible desde la raíz: `python -m tests.benchmark_venom_reconciliation`.

Se validó compilación y una selección de regresiones. Persisten fixtures antiguos
de SCHEDULE/SWA sin la hoja FARMA y de Shalashaska sin SHARE en TIENDA; no se
modificaron esos fixtures ajenos a este cambio. Las pruebas de orden de Kazuhira
se actualizaron al cierre final actual.

No se ha medido en el despliegue real de Streamlit ni con los archivos operativos
del usuario. Estas mediciones no garantizan que el resto de la aplicación deje
de presentar sus cuellos de botella previos.
