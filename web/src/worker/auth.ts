/**
 * Autenticación con Cloudflare Access (código de un solo uso enviado al correo).
 * Access se encarga del inicio de sesión; aquí se verifica el JWT firmado que
 * Access agrega a cada petición y se exige el dominio de correo permitido.
 *
 * En desarrollo local (sin ACCESS_TEAM_DOMAIN) se usa DEV_EMAIL.
 */
export interface EnvAuth {
  ACCESS_TEAM_DOMAIN?: string;
  ACCESS_AUD?: string;
  DEV_EMAIL?: string;
  DOMINIO_PERMITIDO?: string;
}

interface Jwk extends JsonWebKey {
  kid: string;
}

let cacheCerts: { llaves: Jwk[]; expira: number } | null = null;

async function obtenerLlaves(teamDomain: string): Promise<Jwk[]> {
  if (cacheCerts && cacheCerts.expira > Date.now()) return cacheCerts.llaves;
  const r = await fetch(`https://${teamDomain}/cdn-cgi/access/certs`);
  if (!r.ok) throw new Error("No se pudieron obtener las llaves de Access");
  const { keys } = (await r.json()) as { keys: Jwk[] };
  cacheCerts = { llaves: keys, expira: Date.now() + 60 * 60 * 1000 };
  return keys;
}

function b64urlABytes(s: string): Uint8Array<ArrayBuffer> {
  const b64 = s.replace(/-/g, "+").replace(/_/g, "/").padEnd(Math.ceil(s.length / 4) * 4, "=");
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function verificarJwt(token: string, env: EnvAuth): Promise<string | null> {
  const partes = token.split(".");
  if (partes.length !== 3) return null;
  const [h, p, firma] = partes as [string, string, string];
  const header = JSON.parse(new TextDecoder().decode(b64urlABytes(h))) as { kid?: string; alg?: string };
  if (header.alg !== "RS256") return null;
  const llaves = await obtenerLlaves(env.ACCESS_TEAM_DOMAIN!);
  const jwk = llaves.find((k) => k.kid === header.kid);
  if (!jwk) return null;
  const llave = await crypto.subtle.importKey("jwk", jwk, { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["verify"]);
  const ok = await crypto.subtle.verify("RSASSA-PKCS1-v1_5", llave, b64urlABytes(firma), new TextEncoder().encode(`${h}.${p}`));
  if (!ok) return null;
  const payload = JSON.parse(new TextDecoder().decode(b64urlABytes(p))) as { aud?: string | string[]; exp?: number; email?: string; iss?: string };
  const auds = Array.isArray(payload.aud) ? payload.aud : [payload.aud];
  if (!auds.includes(env.ACCESS_AUD)) return null;
  if (!payload.exp || payload.exp * 1000 < Date.now()) return null;
  if (payload.iss !== `https://${env.ACCESS_TEAM_DOMAIN}`) return null;
  return payload.email?.toLowerCase() ?? null;
}

/** Devuelve el correo autenticado o null. */
export async function correoAutenticado(req: Request, env: EnvAuth): Promise<string | null> {
  let email: string | null = null;
  if (env.ACCESS_TEAM_DOMAIN && env.ACCESS_AUD) {
    const token = req.headers.get("cf-access-jwt-assertion");
    if (!token) return null;
    try {
      email = await verificarJwt(token, env);
    } catch {
      return null;
    }
  } else if (env.DEV_EMAIL) {
    email = env.DEV_EMAIL.toLowerCase();
  }
  return email;
}

/** El correo debe ser del dominio permitido, salvo los administradores listados explícitamente. */
export function correoPermitido(email: string, env: EnvAuth & { ADMIN_EMAILS?: string }): boolean {
  if (listaAdmins(env).includes(email)) return true;
  const dominios = (env.DOMINIO_PERMITIDO ?? "").toLowerCase().split(",").map((d) => d.trim()).filter(Boolean);
  return dominios.length === 0 || dominios.some((d) => email.endsWith(`@${d}`));
}

export function listaAdmins(env: { ADMIN_EMAILS?: string }): string[] {
  return (env.ADMIN_EMAILS ?? "").toLowerCase().split(",").map((s) => s.trim()).filter(Boolean);
}
