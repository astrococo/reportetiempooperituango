/**
 * Aplica automáticamente las migraciones SQL de ./migrations al primer uso.
 * Así el despliegue no requiere un paso manual de base de datos.
 */
const archivos = import.meta.glob("../../migrations/*.sql", { query: "?raw", import: "default", eager: true }) as Record<string, string>;

const MIGRACIONES = Object.entries(archivos)
  .map(([ruta, sql]) => ({ nombre: ruta.split("/").pop()!, sql }))
  .sort((a, b) => a.nombre.localeCompare(b.nombre));

let listo: Promise<void> | null = null;

function sentencias(sql: string): string[] {
  return sql
    .split("\n")
    .filter((l) => !l.trim().startsWith("--"))
    .join("\n")
    .split(/;\s*(?:\n|$)/)
    .map((s) => s.trim())
    .filter(Boolean);
}

async function aplicar(db: D1Database) {
  await db.prepare("CREATE TABLE IF NOT EXISTS _migraciones (nombre TEXT PRIMARY KEY, aplicada_en TEXT NOT NULL DEFAULT (datetime('now')))").run();
  const { results } = await db.prepare("SELECT nombre FROM _migraciones").all<{ nombre: string }>();
  const hechas = new Set(results.map((r) => r.nombre));
  for (const m of MIGRACIONES) {
    if (hechas.has(m.nombre)) continue;
    await db.batch([
      ...sentencias(m.sql).map((s) => db.prepare(s)),
      db.prepare("INSERT INTO _migraciones (nombre) VALUES (?)").bind(m.nombre),
    ]);
  }
}

export function asegurarEsquema(db: D1Database): Promise<void> {
  listo ??= aplicar(db).catch((e) => {
    listo = null;
    throw e;
  });
  return listo;
}
