# Altavista · Informe de ventas, metas y comisiones

Informe en Netlify. Los datos viven en Netlify Blobs; este repositorio solo tiene código.

## Estructura
- `public/index.html`: informe (lectura) y panel de administración con `#admin`.
- `netlify/functions/datos.mjs`: API. GET publica el resultado; POST (con clave) carga entregas y recalcula.
- `netlify/functions/lib/motor.mjs`: reglas del caso en JavaScript. Mismo resultado que el motor Python.
- `referencia/motor_python.py`: motor original, usado para verificar cifras.
- `tests/`: pruebas de la API y de cuadre contra Python.

## Puesta en marcha (una sola vez)
1. Conectar el repositorio (privado) a un sitio nuevo en Netlify.
2. En Netlify: Site settings → Environment variables → `ADMIN_TOKEN` = clave larga y aleatoria.
3. Deploy. Netlify Blobs se activa solo, sin configuración.
4. Restringir el acceso (ver «Seguridad»).

## Actualizar desde el navegador (sin código)
1. Abrir el enlace del informe y agregar `#admin` al final.
2. Escribir la clave de administración.
3. Seleccionar una o varias entregas (.xlsx con las hojas Ventas y Metas).
4. Presionar «Cargar y publicar».
5. Leer el resultado: lote, filas nuevas, correcciones, repeticiones y rechazos.
6. Si una entrega no tiene una hoja o columna requerida, no se carga nada y lo publicado no cambia.
7. Revisar «Novedades y calidad» y corregir en origen los rechazos que sean error de captura.
8. Confirmar el cuadre: metas fuente = metas en grupos y venta de líneas = venta de grupos.
9. Si algo no cuadra, presionar «Revertir última publicación» (guarda las últimas 5 publicaciones).
10. El enlace de consulta no cambia; los cambios se ven en menos de 3 minutos.

## Seguridad
- El GET de datos publica el resultado procesado (líneas de venta, clientes, ejecutivos). Cualquiera con la dirección del sitio puede leerlo. Restrinja el sitio antes de compartirlo: control de acceso de Netlify (plan con protección por visitante) o Cloudflare Access delante del sitio.
- Las entregas originales se guardan en Netlify Blobs y nunca se devuelven por la API ni se suben a Git (`.gitignore` excluye `.xlsx`, `.csv`, `.json`).
- La carga exige `ADMIN_TOKEN`. Sin clave, la API responde 401.
- El historial de Netlify muestra cada despliegue; la API guarda las últimas 5 publicaciones para revertir.

## Pruebas
- `npm test`: API con almacén en memoria (carga, recarga idempotente, entrega inválida, reversión). Requiere `ENTRADA=ruta/entrada.json`.
- `node tests/cuadre_python.mjs`: compara el motor JavaScript con el resultado de Python. Requiere `ENTRADA` y `REFERENCIA`.
