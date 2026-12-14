import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";

const raiz = execFileSync("git", ["rev-parse", "--show-toplevel"], { encoding: "utf8" }).trim();
const archivos = execFileSync("git", ["ls-files", "-z"], { cwd: raiz, encoding: "utf8" }).split("\0").filter(Boolean);

const SECRETOS = [
  ["llave privada", /-----BEGIN (RSA |EC |OPENSSH |DSA )?PRIVATE KEY-----/],
  ["token de GitHub", /\b(ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{30,}\b|\bgithub_pat_[A-Za-z0-9_]{40,}\b/],
  ["llave de AWS", /\bAKIA[0-9A-Z]{16}\b/],
  ["llave de Anthropic u OpenAI", /\bsk-(ant-)?[A-Za-z0-9_-]{32,}\b/],
  ["llave de Google", /\bAIza[0-9A-Za-z_-]{35}\b/],
  ["token de Slack", /\bxox[baprs]-[A-Za-z0-9-]{10,}\b/],
  ["JWT con rol de servicio", /eyJ[A-Za-z0-9_-]{10,}\.eyJ[A-Za-z0-9_-]*c2VydmljZV9yb2xl[A-Za-z0-9_-]*\.[A-Za-z0-9_-]+/],
  ["contraseña o secreto en texto plano", /\b(password|passwd|pwd|contrase(ñ|n)a|secret|secreto|api[_-]?key|token)\b["']?\s*[:=]\s*["'][^"'\s]{6,}["']/i],
  ["cadena de conexión con contraseña", /\b(postgres|postgresql|mysql|mongodb(\+srv)?|redis):\/\/[^:\s/]+:[^@\s]{3,}@/i],
];

const ARCHIVOS_PROHIBIDOS = [/(^|\/)\.env(\.|$)/, /(^|\/)\.dev\.vars$/, /\.(pem|p12|pfx|key)$/i, /(^|\/)id_(rsa|ed25519)$/];
const BINARIOS = /\.(png|jpe?g|webp|gif|ico|woff2?|ttf|xlsx|pdf|zip|gz|bundle)$/i;

const COMENTARIOS = [
  [/\.css$/i, /\/\*[\s\S]*?\*\//],
  [/\.sql$/i, /(^|\s)--/m],
  [/\.html?$/i, /<!--[\s\S]*?-->/],
];
const ZONA_CODIGO = /^web\/(src|tests|e2e|guardianes|migrations|public)\/|^web\/[^/]+\.(ts|mjs|html|css)$/;

const fallas = [];
for (const ruta of archivos) {
  if (ARCHIVOS_PROHIBIDOS.some((r) => r.test(ruta))) fallas.push(`${ruta}: archivo de secretos versionado`);
  if (BINARIOS.test(ruta) || ruta.endsWith("package-lock.json")) continue;
  let texto;
  try {
    texto = readFileSync(`${raiz}/${ruta}`, "utf8");
  } catch {
    continue;
  }
  if (ruta !== "web/guardianes/revisar.mjs") {
    texto.split("\n").forEach((linea, i) => {
      for (const [nombre, patron] of SECRETOS) if (patron.test(linea)) fallas.push(`${ruta}:${i + 1}: posible ${nombre}`);
    });
  }
  if (ZONA_CODIGO.test(ruta)) {
    for (const [ext, patron] of COMENTARIOS) if (ext.test(ruta) && patron.test(texto)) fallas.push(`${ruta}: contiene comentarios (prohibidos por el guardián)`);
  }
}

if (fallas.length) {
  console.error(`Guardianes: ${fallas.length} violación(es)\n${fallas.map((f) => ` ✗ ${f}`).join("\n")}`);
  process.exit(1);
}
console.log(`Guardianes: ${archivos.length} archivos revisados, sin secretos ni comentarios prohibidos.`);
