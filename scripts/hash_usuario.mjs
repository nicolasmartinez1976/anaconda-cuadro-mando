// Genera la entrada de un usuario para la variable de entorno CMI_USUARIOS de Netlify.
// Uso: node scripts/hash_usuario.mjs email contraseña
import { pbkdf2Sync, randomBytes } from "node:crypto";
const [email, pass] = process.argv.slice(2);
if (!email || !pass) { console.error("Uso: node scripts/hash_usuario.mjs email contraseña"); process.exit(1); }
const iter = 210000, sal = randomBytes(16).toString("hex");
const hash = pbkdf2Sync(pass, Buffer.from(sal, "hex"), iter, 32, "sha256").toString("hex");
console.log(JSON.stringify({ [email.trim().toLowerCase()]: `pbkdf2$${iter}$${sal}$${hash}` }));
