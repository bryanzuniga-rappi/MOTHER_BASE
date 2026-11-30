# Paleta táctica sobre la estructura original

Corrección visual solicitada el 30-11-2026. Se conserva `lit-compact-memory-v4`.

## Resultado

- Se restaura el `app.py` anterior al rediseño: sin barra superior nueva ni
  navegación lateral nueva. Vuelven las tarjetas y accesos originales.
- El HTML de Outer Heaven, sus textos y su distribución son los originales.
  La plataforma SVG se pinta como fondo decorativo dentro de ese mismo recuadro.
  No participa del flujo del documento ni requiere aumentar su altura.
- La paleta sigue siendo táctica: pino, oliva, hueso, salvia, lima y óxido suave.
- Se mantienen los tamaños, fuentes, espacios, controles y orden originales.
- Se conserva únicamente la excepción de estructura aprobada: las tarjetas
  originales de las hojas de DATA_TRANSFERS están dentro de un desplegable.
  Se eliminan las cuatro tarjetas nuevas de resumen. Los errores generales
  permanecen visibles fuera del desplegable.
- No cambian cálculos, archivos de salida ni la optimización de memoria V4.

## Instalación

1. Guardar cualquier planeación que se necesite conservar.
2. Descomprimir el ZIP y cargar **su contenido** desde la raíz de `main`.
3. Conservar `modules/`, `assets/tactical/`, `.streamlit/`, `tests/` y `docs/`.
   `app.py` y `mother_base_theme.py` van en raíz.
4. No borrar `modules/compact_rows.py`, `modules/planning_runtime.py` ni otros
   archivos del arreglo de memoria que ya está instalado. Este ZIP sólo corrige
   presentación sobre esa versión funcional.
5. Reiniciar Streamlit sin corridas activas. Si persiste CSS anterior, hacer
   una recarga completa del navegador.

No subir nuevamente los ZIP Tactical anteriores encima de esta corrección:
reintroducirían el lateral y las tarjetas nuevas. Los assets antiguos que no
se utilizan pueden permanecer: no hace falta borrar archivos manualmente.

## Verificación

La comparación de código contra la versión clásica V4 exige: `app.py` idéntico,
`render()` de LIT idéntico y funciones de negocio idénticas. Sólo se agrupa
`render_database_health` en un desplegable usando las mismas tarjetas.

```bash
python -m unittest tests.test_tactical_theme tests.test_compact_rows -v
```

No se certifica aquí una captura pixel a pixel del hosting: esta entrega no
dispone de preview de Streamlit en navegador. Revisar la apariencia al desplegar.
Si se han hecho modificaciones propias después del último ZIP compartido,
comparar los archivos antes de sustituirlos completos.
