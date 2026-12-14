// Control de acceso por usuario (email + contraseña) para todo el cuadro de mando.
// Usuarios: variable de entorno CMI_USUARIOS = {"email":"pbkdf2$iter$salHex$hashHex", ...}
// Firma de sesión: variable de entorno CMI_SECRETO.
const COOKIE = "cmi_sesion";
const DURACION = 30 * 24 * 3600; // 30 días
const RENOVAR = 15 * 24 * 3600;
const PUBLICAS = new Set(["/login.html", "/img/logo.webp", "/img/favicon.svg"]);
const enc = new TextEncoder();

const hex = (buf) => [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, "0")).join("");
const env = (k) => (globalThis.Netlify ? Netlify.env.get(k) : Deno.env.get(k));

function iguales(a, b) {
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
async function firmar(texto) {
  const clave = await crypto.subtle.importKey("raw", enc.encode(env("CMI_SECRETO") || ""), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return hex(await crypto.subtle.sign("HMAC", clave, enc.encode(texto)));
}
function usuarios() {
  try { return JSON.parse(env("CMI_USUARIOS") || "{}"); } catch { return {}; }
}
async function crearCookie(email) {
  const exp = Math.floor(Date.now() / 1000) + DURACION;
  const datos = btoa(JSON.stringify({ e: email, x: exp }));
  return `${COOKIE}=${datos}.${await firmar(datos)}; Path=/; Max-Age=${DURACION}; HttpOnly; Secure; SameSite=Lax`;
}
async function leerSesion(req) {
  const m = (req.headers.get("cookie") || "").match(new RegExp(`(?:^|;\\s*)${COOKIE}=([^;]+)`));
  if (!m) return null;
  const [datos, firma] = m[1].split(".");
  if (!datos || !firma || !iguales(firma, await firmar(datos))) return null;
  try {
    const s = JSON.parse(atob(datos));
    if (s.x < Date.now() / 1000 || !usuarios()[s.e]) return null; // caducada o usuario dado de baja
    return s;
  } catch { return null; }
}
const json = (obj, status = 200, extra = {}) =>
  new Response(JSON.stringify(obj), { status, headers: { "content-type": "application/json; charset=utf-8", "cache-control": "no-store", ...extra } });

export default async (req, context) => {
  const url = new URL(req.url);
  const ruta = url.pathname;

  if (ruta === "/api/login") return; // lo resuelve netlify/functions/login.mjs
  if (ruta === "/api/logout") {
    return new Response(null, { status: 302, headers: { location: "/login.html", "set-cookie": `${COOKIE}=; Path=/; Max-Age=0; HttpOnly; Secure; SameSite=Lax` } });
  }
  if (PUBLICAS.has(ruta)) return;

  const s = await leerSesion(req);
  if (!s) {
    if (ruta.startsWith("/api/")) return json({ error: "Sesión caducada: vuelve a entrar" }, 401);
    return new Response(null, { status: 302, headers: { location: "/login.html?volver=" + encodeURIComponent(ruta + url.search), "cache-control": "no-store" } });
  }
  if (ruta === "/api/yo") {
    const admins = (env("CMI_ADMINS") || "nicolas.martinez.1976@gmail.com").split(",").map((x) => x.trim().toLowerCase());
    return json({ email: s.e, admin: admins.includes(String(s.e).toLowerCase()) });
  }

  const res = await context.next();
  if (s.x - Date.now() / 1000 < RENOVAR) {
    const r = new Response(res.body, res);
    r.headers.append("set-cookie", await crearCookie(s.e));
    return r;
  }
  return res;
};

export const config = { path: "/*" };
