# Anaconda · Cuadro de mando integral

Web en Netlify para seguir ventas, márgenes bruto y neto, EBITDA, compras previstas y caja de Anaconda Foods.

- `public/` — la web (HTML, CSS y `app.js` con el motor de cálculo).
- `netlify/functions/modelo.mjs` — API `/api/modelo` que guarda el modelo en Netlify Blobs (con historial de versiones).
- `data/semilla.json` — datos iniciales generados desde el Excel de presupuesto.
- `scripts/importar_excel.py` — regenera la semilla: `python3 scripts/importar_excel.py <excel.xlsx> data/semilla.json`.

## Acceso

Cada persona entra con su email y contraseña (pantalla `login.html`). El control lo hace
`netlify/edge-functions/acceso.js` sobre todas las rutas; `netlify/functions/login.mjs` valida la contraseña.

- Los usuarios están en la variable de entorno de Netlify `CMI_USUARIOS` (JSON email → hash PBKDF2; las contraseñas nunca se guardan en claro).
- Para dar de alta o cambiar una contraseña: `node scripts/hash_usuario.mjs email contraseña` y añade la línea al JSON de `CMI_USUARIOS`. Para dar de baja, quita su email (su sesión deja de valer al instante).
- `CMI_SECRETO` firma las sesiones (30 días, se renuevan con el uso). Cambiarlo cierra todas las sesiones.
