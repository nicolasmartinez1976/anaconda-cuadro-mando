# Anaconda · Cuadro de mando integral

Web en Netlify para seguir ventas, márgenes bruto y neto, EBITDA, compras previstas y caja de Anaconda Foods.

- `public/` — la web (HTML, CSS y `app.js` con el motor de cálculo).
- `netlify/functions/modelo.mjs` — API `/api/modelo` que guarda el modelo en Netlify Blobs (con historial de versiones).
- `data/semilla.json` — datos iniciales generados desde el Excel de presupuesto.
- `scripts/importar_excel.py` — regenera la semilla: `python3 scripts/importar_excel.py <excel.xlsx> data/semilla.json`.

La web está protegida con la contraseña de visitante de Netlify.
