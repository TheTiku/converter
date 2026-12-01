# Pruebas de «PDF a Excel»

Comprueban que tus facturas de ejemplo se siguen convirtiendo igual después de cada cambio.

- Las facturas van en `tests/facturas/` (solo en este ordenador: **no se suben a GitHub** porque tienen datos reales).
- `tests/facturas/esperado.json` guarda el resultado correcto de cada una.

## Cómo pasarlas

1. En la carpeta del proyecto, arranca un servidor local:

   ```bash
   python3 -m http.server 8795
   ```

2. Abre <http://localhost:8795/tests/pdf-a-excel.html> en Chrome (la pestaña debe estar visible: el OCR necesita que el navegador pinte la página).

Cada factura sale con ✓ si da exactamente lo mismo que lo guardado, o ✗ con las diferencias.
Si el cambio es una mejora que querías, pulsa **«Guardar este resultado como el esperado»** y guarda el archivo como `tests/facturas/esperado.json`.

Para añadir otra factura de prueba, cópiala en `tests/facturas/` y guarda de nuevo el resultado esperado.
