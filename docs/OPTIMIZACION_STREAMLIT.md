# LIT — optimización de memoria y continuidad

Versión: `2026-11-30 · lit-memory-hotfix-v3`.
Base: copia `MOTHER_BASE-main(8).zip` entregada para esta revisión.

## Instalación

1. Descomprimir el ZIP de actualización.
2. Desde la raíz de `main` en GitHub, usar **Add file → Upload files** y cargar
   su contenido conservando `modules/`, `engines/`, `tests/` y `docs/`.
   `modelo_abasto.py` va en la raíz. No subir el ZIP como archivo ni crear otra
   carpeta `MOTHER_BASE-main` dentro del repositorio.
3. Confirmar los cambios. No borrar otros archivos: es una actualización, no un
   repositorio completo. No modifica secretos ni `requirements.txt`.
4. Con ninguna planeación en ejecución, reiniciar la aplicación una vez para
   liberar la memoria y las cachés de la versión anterior.
5. Validar una corrida con los mismos insumos y parámetros habituales antes de
   importar sus Bulks. Descargar el ZIP al terminar o publicarlo en Drive.

Se conserva Streamlit `1.62.0`, fijado en el repositorio recibido. Los botones
de descarga usan su soporte de funciones de preparación diferida.

## Qué se corrigió

- **Descargas bajo demanda:** presentar los botones ya no lee simultáneamente
  el ZIP, el Excel, todos los CSV y el PDF en memoria. Se prepara únicamente el
  archivo pulsado, sin relanzar la página. Las tablas agregadas pequeñas pueden
  seguir ofreciendo su CSV directo.
- **Una corrida pesada por proceso:** dos sesiones no pueden ejecutar LIT a la
  vez; se rechaza la segunda antes de cargar sus insumos. También se evita
  iniciar una lectura de descarga mientras corre el motor y viceversa.
- **CATALOGO normalizado una vez:** Venom reutiliza las mismas filas utilizadas
  para las coberturas y el barrido. Su índice apunta a las filas necesarias para
  los destinos, secciones y SKUs seleccionados; no duplica todo CATALOGO.
  Se conserva la validación integral del catálogo y el ADU máximo por duplicado.
- **Nombres de columnas compartidos:** las filas extensas reutilizan las mismas
  cadenas de encabezados por origen. No se alteran valores, columnas ni orden.
- **Diagnósticos retirados de la interfaz:** dejan de calcularse a escondidas
  el check de salud y los cuatro universos detallados por bucket. El catálogo
  sigue participando completo en las reglas, el barrido y SWA. Las funciones de
  diagnóstico quedan disponibles para invocación explícita y pruebas.
- **Menos objetos simultáneos:** se liberan representaciones de entrada después
  de construir su auditoría y antes de exportar. La sesión guarda 100 filas de
  vista previa de auditoría; **Excel y CSV conservan la auditoría completa**.
  El PDF usa los totales completos y como máximo 20 detalles de prioridades.
- **Datos de la base sin copias por sesión en la caché de descarga:** se comparten
  sólo los bytes inmutables de la exportación, con cinco minutos de vigencia y
  una entrada. Los objetos mutables de planeación no se comparten entre usuarios.
- **Continuidad:** iniciar una corrida ya no borra los archivos de la anterior.
  Se guarda `last_success.json` en su directorio. Ante una excepción controlada,
  se restaura su vista resumida y se mantienen disponibles sus descargas.
- **Observabilidad:** los mensajes se envían inmediatamente al log del servidor;
  la vista de Streamlit sólo conserva los últimos 64.000 caracteres. Se añade
  `Diagnostico_Planeacion.log`, con etapa, tiempo transcurrido, RSS y margen del
  contenedor cuando Linux publica ese límite. El ZIP incluye el log hasta su
  empaquetado; el archivo individual y el log del servidor contienen el cierre.
- **Controles preventivos:** antes de etapas costosas se revisa el margen de
  memoria y, si queda menos de 64 MiB tras recolectar basura, se detiene la
  corrida con un mensaje. No se descartan silenciosamente filas del catálogo.
  La descarga comprueba además el tamaño del archivo que debe preparar.
- **Widgets:** se elimina la asignación simultánea de `value` y estado para los
  parámetros dependientes del perfil de origen, conservando sus valores iniciales
  y la posibilidad de editarlos.

## Reglas que no se cambiaron

No se cambian cantidades objetivo, prioridades de origen, PILOTO, restricciones
por tienda/storage, COPÉRNICO, reglas de insumos ni la definición de SWA.

Venom sigue conciliándose después de los engines normales, contra el plan real.
No reserva inventario ni tareas antes de planear. Sigue dentro del máximo global
de tareas y conserva pedido separado, fecha de corrida +4 y su contabilidad de
volumen. Se conserva el recálculo incremental existente y sus protecciones de
tiempo/memoria; esta actualización no añade múltiples corridas completas.

También se conservan las fechas de los pedidos normales, las particiones por
owner y la lógica existente de partición de Bulks por destino.

## Validación reproducible

Prueba sintética de la corrida completa, desde lectura y engines hasta Excel,
CSV, PDF y ZIP: 40 tiendas, 500 SKUs, **20.000 pares de catálogo**, 2.000
requerimientos Fountain9, Venom activo y máximo de 1.500 tareas. Procesos nuevos,
mismos parámetros, medición con `tracemalloc` y RSS máximo de Linux.

| Medición | Copia recibida | Optimización |
| --- | ---: | ---: |
| Pico RSS del proceso | 238,04 MiB | 137,66 MiB |
| Pico de asignaciones Python instrumentadas | 89,63 MiB | 40,72 MiB |
| Tamaño JSON del resultado devuelto a la sesión | 28,328 MiB | 0,078 MiB |
| Tareas | 1.500 | 1.500 |
| Unidades | 15.650 | 15.650 |
| SWA ganado | 0,4000 | 0,4000 |

Reducción observada: aproximadamente **42 % en pico RSS** y **55 % en pico Python**.
El JSON es una medida de la carga devuelta a la interfaz, no una medición exacta
de memoria de `session_state`. Las descargas diferidas reducen además la carga
de presentación, que esta prueba con interfaz simulada no mide.

Los registros de los Bulks, ordenados canónicamente para comparar contenido,
dieron exactamente el mismo SHA-256 en ambas versiones:

`6a124b3775c42cda8b93e36a86248b9d7a79ee75004bf0adb950c86f4eb4bdb3`.

Ejecutar en dos procesos, señalando respectivamente la copia original y la
actualizada:

```bash
python tests/benchmark_lit_memory.py --source-root /ruta/al/repositorio
```

Además, la versión optimizada completó otra corrida sintética con **100.000 pares
de catálogo y 20.000 requerimientos Fountain9**, Venom activo y límite de 1.500
tareas: pico RSS de 592,90 MiB y 245,58 MiB de asignaciones Python instrumentadas.
Generó todos los entregables y terminó con 1.500 tareas, 25.500 unidades y SWA
1,0000. Duró 190,8 segundos con instrumentación. Es una prueba de terminación
a mayor escala; no se ejecutó la copia original en ese tamaño ni se presenta
como una comparación de ahorro o un pronóstico de tiempos productivos.

Las diez nuevas regresiones verifican descargas diferidas, bloqueo concurrente,
interrupción preventiva, conservación de entregables, claves compartidas,
límites de vista previa, auditoría completa en Excel/CSV, totales completos del
PDF y una sola normalización de CATALOGO. Se ejecutaron directamente las funciones
de prueba, con directorios temporales y la interfaz simulada del repositorio.

La revisión extendida contrasta también las pruebas existentes contra la copia
original: 272 funciones de prueba pasan en la actualización; quedan los mismos
29 fallos que ya se reproducen en la copia original (262 pasan en esa copia,
antes de añadir las diez regresiones nuevas). No es una ejecución de toda la
suite con pytest ni una prueba del navegador productivo.

Esta copia ya contiene pruebas desactualizadas: faltan FARMA o SHARE
en algunos fixtures y otras expectativas de PILOTO/COPÉRNICO tampoco pasan en
el original. No se modificaron reglas operativas para hacerlas pasar. Sí se
actualizó la prueba que exigía calcular diagnósticos retirados de la interfaz,
para comprobar que los objetivos por bucket se conservan sin generar esos reportes.

## Límites importantes

- Es una medición sintética, no una garantía de que cualquier tamaño de insumos
  entre en los recursos contratados. No se recibió DATA_TRANSFERS real ni se
  reprodujo la ejecución dentro del hosting productivo.
- La protección sólo puede actuar entre etapas; un crecimiento abrupto dentro de
  una etapa todavía podría superar el límite antes del siguiente control.
- Descargar un archivo sigue requiriendo memoria para **ese archivo**, y Streamlit
  puede conservarlo en su gestor de descargas. No es streaming de extremo a extremo.
- Un reinicio del contenedor puede perder archivos temporales y la sesión. El
  checkpoint protege fallos controlados en la misma sesión/servidor: no sustituye
  guardar el ZIP en Drive o descargarlo. Los archivos antiguos no se borran
  automáticamente en esta actualización.
- Si Venom alcanza su protección de tiempo o memoria, se conserva un plan válido
  y se informa que quedaron candidatos pendientes. No se presenta esa ejecución
  como una conciliación exhaustiva ni como un óptimo matemático global de SWA.

Si vuelve a fallar, revisar en **Manage app → Logs** las últimas líneas `LIT`.
La última `phase` identifica la etapa y su RSS antes del fallo. Compartir ese
fragmento y el tamaño de los insumos; no compartir secretos ni credenciales.
