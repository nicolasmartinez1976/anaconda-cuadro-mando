// POST /api/login {email, password} → cookie de sesión firmada (misma firma que edge-functions/acceso.js)
import { pbkdf2Sync, createHmac, timingSafeEqual } from "node:crypto";

const COOKIE = "cmi_sesion";
const DURACION = 30 * 24 * 3600;
const json = (obj, status = 200, extra = {}) =>
  new Response(JSON.stringify(obj), { status, headers: { "content-type": "application/json; charset=utf-8", "cache-control": "no-store", ...extra } });

export default async (req) => {
  if (req.method !== "POST") return json({ error: "Método no permitido" }, 405);
  const secreto = Netlify.env.get("CMI_SECRETO");
  if (!secreto) return json({ error: "Acceso no configurado" }, 500);
  let usuarios = {};
  try { usuarios = JSON.parse(Netlify.env.get("CMI_USUARIOS") || "{}"); } catch {}
  let b = {};
  try { b = await req.json(); } catch {}
  const email = String(b.email || "").trim().toLowerCase();
  const reg = usuarios[email];
  let ok = false;
  if (reg) {
    const [, iter, sal, hash] = reg.split("$");
    const calc = pbkdf2Sync(String(b.password || ""), Buffer.from(sal, "hex"), +iter, 32, "sha256");
    ok = timingSafeEqual(calc, Buffer.from(hash, "hex"));
  }
  if (!ok) {
    await new Promise((r) => setTimeout(r, 800));
    return json({ error: "Email o contraseña incorrectos" }, 401);
  }
  const datos = Buffer.from(JSON.stringify({ e: email, x: Math.floor(Date.now() / 1000) + DURACION })).toString("base64");
  const firma = createHmac("sha256", secreto).update(datos).digest("hex");
  return json({ ok: true, email }, 200, { "set-cookie": `${COOKIE}=${datos}.${firma}; Path=/; Max-Age=${DURACION}; HttpOnly; Secure; SameSite=Lax` });
};

export const config = { path: "/api/login" };
