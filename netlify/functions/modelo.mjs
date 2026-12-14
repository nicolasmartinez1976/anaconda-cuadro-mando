// API del cuadro de mando: lee y guarda el modelo (objetivos, costes, estructura, supuestos...)
// en Netlify Blobs. La web entera está protegida con la contraseña de visitante de Netlify.
import { getStore } from "@netlify/blobs";
import { createHmac, timingSafeEqual } from "node:crypto";
import semilla from "../../data/semilla.json";

const STORE = "anaconda-cmi";
const CLAVE = "modelo";
const json = (obj, status = 200) =>
  new Response(JSON.stringify(obj), {
    status,
    headers: { "content-type": "application/json; charset=utf-8", "cache-control": "no-store" },
  });

// Datos reales (meses cerrados que facilita contabilidad): solo los administradores pueden cambiarlos.
// Administradores: variable de entorno CMI_ADMINS (emails separados por comas).
const PROTEGIDOS = ["real", "ultimoReal", "facturacionClientes"];
const ADMINS_DEFECTO = "nicolas.martinez.1976@gmail.com";
const admins = () => (Netlify.env.get("CMI_ADMINS") || ADMINS_DEFECTO).split(",").map((x) => x.trim().toLowerCase()).filter(Boolean);
function usuarioSesion(req) {
  const m = (req.headers.get("cookie") || "").match(/(?:^|;\s*)cmi_sesion=([^;]+)/);
  const secreto = Netlify.env.get("CMI_SECRETO");
  if (!m || !secreto) return null;
  const [datos, firma] = m[1].split(".");
  if (!datos || !firma) return null;
  const ok = createHmac("sha256", secreto).update(datos).digest("hex");
  if (ok.length !== firma.length || !timingSafeEqual(Buffer.from(ok), Buffer.from(firma))) return null;
  try { const x = JSON.parse(Buffer.from(datos, "base64").toString()); return x.x > Date.now() / 1000 ? String(x.e).toLowerCase() : null; } catch { return null; }
}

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
    const email = usuarioSesion(req);
    if (!email) return json({ error: "Sesión caducada: vuelve a entrar" }, 401);
    const esAdmin = admins().includes(email);
    const anteriorJson = await store.get(CLAVE, { type: "json" });
    if (!esAdmin) {
      // Los no administradores no pueden tocar los datos reales: se conservan los guardados.
      const base = anteriorJson ?? semilla;
      for (const k of PROTEGIDOS) modelo[k] = base[k];
    }
    modelo.guardadoPor = email;
    const sello = new Date().toISOString().replace(/[:.]/g, "-");
    modelo.guardado = new Date().toISOString();
    if (anteriorJson) await store.setJSON(`historial/${sello}`, anteriorJson);
    await store.setJSON(CLAVE, modelo);
    return json({ ok: true, guardado: modelo.guardado, reales: Object.fromEntries(PROTEGIDOS.map((k) => [k, modelo[k]])) });
  }

  return json({ error: "Método no permitido" }, 405);
};

export const config = { path: "/api/modelo" };
