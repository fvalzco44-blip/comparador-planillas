Carpeta lista para publicar en Netlify (Drop)
=============================================

Contenido:
- index.html  -> copia de salidas/Planillas_Excel_vs_Odoo.html
                 (autocontenido: incluye las 28 fechas, SheetJS y los motores)

Cómo publicar:
1. Ingresá a https://app.netlify.com/drop con tu cuenta.
2. Arrastrá esta carpeta ("netlify") completa al recuadro de Netlify Drop.
3. Netlify crea un sitio nuevo y publica index.html automáticamente.
4. Si querés otro nombre de sitio o dominio, cambialo en Site settings.

Notas:
- No hace falta subir datos/ABM_Pedidos.xlsm: el HTML ya trae los JSON embebidos.
- Para fechas nuevas se puede usar dentro de la app "Otra fecha (leer el Excel)…"
  y seleccionar el .xlsm desde la máquina; no está incluido en el deploy.
- Tamaño aproximado: 23 MB. Si Netlify Drop limita el arrastre, usar el CLI:
      npx netlify deploy --prod --dir=netlify
  (requiere estar logueado con `npx netlify login`).
