# GITHUB_LENTO-MOVIMIENTO_CONECTA
Automatización de catálogos (PDF por tienda) para los productos que tienen lento movimiento.

## Cómo funciona
- **Workflow** `.github/workflows/generar_flyers_lento.yml`: corre todos los días a las 3 PM (Perú),
  a mano (*Actions → Run workflow*) o al cambiar el script. Reparte las tiendas en 12 máquinas.
- **Datos** (Google Sheet `1NQdhnPx…`): `Origen Tdas` (inventario por mes), `TiendasxLista`
  (lista de precios de cada tienda), `Promo01/03/04` (precios), `listado_productos` (imagen de cada SKU).
- **Imagen de cada SKU** (`imagenes_feed.py`, igual en el repo de OBSOLETOS): primero el feed de la web
  (`https://www.lacuracao.pe/media/feed/google_curacao.txt`, foto vigente, se actualiza a diario; si la web corta
  la descarga a GitHub se pide por la nube de MKT SISTEMA) y, si el SKU no está, `listado_productos`. Si la imagen
  de alguna de las dos ya está en la caché de la laptop (y no es la genérica «Estamos preparando la imagen»), se usa esa.
- **Orden del catálogo de cada tienda**: el de siempre, pero los productos sin foto (sin link, sin imagen o con la
  genérica) van al final, en el mismo orden entre ellos. Los sin precio no entran al catálogo (filtro de stock y precio).
- **Salida**: un PDF por tienda en la carpeta de Google Drive `1UzcwDFT…`. Cada tienda conserva siempre
  el mismo archivo (se actualiza por nombre), así el link no cambia: lo usa la página `lacuracao.pe/lm`.
  Los links quedan en la hoja `FLYER_TIENDA` y el detalle filtrado en `Detalle de Inventario`.
- **Mes**: usa las filas de `Origen Tdas` del mes actual. Si aún no se cargó el mes nuevo
  (inicio de mes), usa el último mes cargado y lo avisa en el log.
- **Imágenes**: el feed da el *link* de la foto, pero lacuracao.pe sigue bloqueando la *descarga* de las fotos desde GitHub. Las imágenes se descargan desde
  la laptop con la herramienta del repo OBSOLETOS
  (`GITHUB_OBSOLETOS_CONECTA/herramientas/actualizar_imagenes.bat`), que actualiza los dos procesos.

## Configuración necesaria
- Secret `GOOGLE_SHEETS_JSON`: cuenta de servicio con permiso de editor en el Sheet **y en la carpeta de Drive**
  (compártela con el `client_email` de la cuenta de servicio, como Editor). Con eso actualiza los PDF existentes
  sin tokens que venzan.
- Secret `GOOGLE_TOKEN_JSON` (opcional): token OAuth personal. Solo hace falta para CREAR el PDF de una tienda
  nueva; si no está o venció, se usa la cuenta de servicio (y para una tienda nueva basta subir una vez a la
  carpeta un PDF cualquiera con el nombre `LENTO_<tienda>.pdf`).

## Resumen para MKT SISTEMA
- Cada máquina anota su bloque en `resumen.json` (`resumen.py`: tiendas OK/error, productos, link del PDF;
  la máquina 0 además mes usado, si la data está al día e imágenes faltantes).
- El paso «Publicar resumen para MKT SISTEMA» lo sube al release `resumenes` como
  `lento_<run_id>_<bloque>.json`. MKT SISTEMA (módulo «Lento y Obsoletos») lo lee y lo guarda 30 días.
  Los archivos de más de 5 días se borran solos del release. Este paso nunca hace fallar el job.
