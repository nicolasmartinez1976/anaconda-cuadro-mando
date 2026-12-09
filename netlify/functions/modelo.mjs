// API del cuadro de mando: lee y guarda el modelo (objetivos, costes, estructura, supuestos...)
// en Netlify Blobs. La web entera está protegida con la contraseña de visitante de Netlify.
import { getStore } from "@netlify/blobs";
import semilla from "../../data/semilla.json";

const STORE = "anaconda-cmi";
const CLAVE = "modelo";
const json = (obj, status = 200) =>
  new Response(JSON.stringify(obj), {
    status,
    headers: { "content-type": "application/json; charset=utf-8", "cache-control": "no-store" },
  });

export default async (req) => {
  const store = getStore({ name: STORE, consistency: "strong" });
  const url = new URL(req.url);

  if (req.method === "GET") {
    if (url.searchParams.get("historial") === "1") {
      const { blobs } = await store.list({ prefix: "historial/" });
      return json(blobs.map((b) => b.key.replace("historial/", "")).sort().reverse().slice(0, 50));
    }
    const version = url.searchParams.get("version");
    if (version) {
      const old = await store.get(`historial/${version}`, { type: "json" });
      return old ? json(old) : json({ error: "No existe esa versión" }, 404);
    }
    if (url.searchParams.get("semilla") === "1") return json(semilla);
    const actual = await store.get(CLAVE, { type: "json" });
    return json(actual ?? semilla);
  }

  if (req.method === "PUT") {
    const texto = await req.text();
    if (texto.length > 8_000_000) return json({ error: "Modelo demasiado grande" }, 413);
    let modelo;
    try {
      modelo = JSON.parse(texto);
    } catch {
      return json({ error: "JSON no válido" }, 400);
    }
    if (!modelo || !Array.isArray(modelo.skus) || !Array.isArray(modelo.canales) || !modelo.meses) {
      return json({ error: "El modelo no tiene la estructura esperada" }, 400);
    }
    const sello = new Date().toISOString().replace(/[:.]/g, "-");
    modelo.guardado = new Date().toISOString();
    const anterior = await store.get(CLAVE, { type: "text" });
    if (anterior) await store.set(`historial/${sello}`, anterior);
    await store.setJSON(CLAVE, modelo);
    return json({ ok: true, guardado: modelo.guardado });
  }

  return json({ error: "Método no permitido" }, 405);
};

export const config = { path: "/api/modelo" };
