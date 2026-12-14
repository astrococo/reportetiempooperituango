import { Hono, type Context, type Next } from "hono";
import { detectarCruces, normalizarFila, type FilaCruda, type ResultadoFila } from "../lib/carga";
import { DIAS_ES, festivosColombia, reglasVigentes, VERSIONES_LEGALES, type Reglas } from "../lib/motor";
import { correoAutenticado, correoPermitido, listaAdmins } from "./auth";
import { asegurarEsquema } from "./migraciones";
import { generarReporte } from "./reporte";

export interface Env {
  DB: D1Database;
  ASSETS: Fetcher;
  ACCESS_TEAM_DOMAIN?: string;
  ACCESS_AUD?: string;
  DEV_EMAIL?: string;
  DOMINIO_PERMITIDO?: string;
  ADMIN_EMAILS?: string;
}

type Rol = "funcionario" | "supervisor" | "admin";
interface Usuario {
  email: string;
  nombre: string | null;
  rol: Rol;
  registro: string | null;
}

type Ctx = { Bindings: Env; Variables: { usuario: Usuario } };
const app = new Hono<Ctx>().basePath("/api");

const NIVEL: Record<Rol, number> = { funcionario: 0, supervisor: 1, admin: 2 };
const FECHA = /^\d{4}-\d{2}-\d{2}$/;
const HORA = /^([01]\d|2[0-3]):[0-5]\d$/;
const CLAVES_REGLAS: Array<keyof Reglas> = [
  "inicioNocturna", "finNocturna", "topeSemanalLegal", "horasBaseFestivo",
  "minimoJornadaCompletaFestivo", "maxExtrasDia", "maxExtrasSemana", "domingoEsFestivo",
];

async function auditar(c: Context<Ctx>, accion: string, detalle?: unknown) {
  await c.env.DB.prepare("INSERT INTO auditoria (email, accion, detalle) VALUES (?, ?, ?)")
    .bind(c.var.usuario.email, accion, detalle === undefined ? null : JSON.stringify(detalle).slice(0, 4000))
    .run();
}

const requiere = (rol: Rol) => async (c: Context<Ctx>, next: Next) => {
  if (NIVEL[c.var.usuario.rol] < NIVEL[rol]) return c.json({ error: "No tiene permisos para esta acción" }, 403);
  await next();
};

app.use("*", async (c, next) => {
  await asegurarEsquema(c.env.DB);
  const email = await correoAutenticado(c.req.raw, c.env);
  if (!email) return c.json({ error: "Debe iniciar sesión" }, 401);
  if (!correoPermitido(email, c.env)) return c.json({ error: `Solo se permiten correos @${c.env.DOMINIO_PERMITIDO}` }, 403);
  const esAdmin = listaAdmins(c.env).includes(email);
  let u = await c.env.DB.prepare("SELECT email, nombre, rol, registro FROM usuarios WHERE email = ?").bind(email).first<Usuario>();
  if (!u) {
    const rol: Rol = esAdmin ? "admin" : "funcionario";
    await c.env.DB.prepare("INSERT INTO usuarios (email, rol, ultimo_acceso) VALUES (?, ?, datetime('now'))").bind(email, rol).run();
    u = { email, nombre: null, rol, registro: null };
  } else {
    if (esAdmin && u.rol !== "admin") u.rol = "admin";
    await c.env.DB.prepare("UPDATE usuarios SET ultimo_acceso = datetime('now'), rol = ? WHERE email = ?").bind(u.rol, email).run();
  }
  c.set("usuario", u);
  await next();
});

app.get("/yo", (c) => c.json(c.var.usuario));

app.get("/grupos", async (c) => {
  const [g, j] = await c.env.DB.batch([
    c.env.DB.prepare("SELECT nombre, total_semanal FROM grupos ORDER BY nombre"),
    c.env.DB.prepare("SELECT * FROM jornadas"),
  ]);
  return c.json({ grupos: g!.results, jornadas: j!.results });
});

app.get("/funcionarios", async (c) => {
  const q = c.req.query("q")?.trim();
  const u = c.var.usuario;
  if (u.rol === "funcionario") {
    if (!u.registro) return c.json([]);
    const { results } = await c.env.DB.prepare("SELECT * FROM funcionarios WHERE registro = ?").bind(u.registro).all();
    return c.json(results);
  }
  const stmt = q
    ? c.env.DB.prepare("SELECT * FROM funcionarios WHERE nombre LIKE ?1 OR registro LIKE ?1 ORDER BY nombre LIMIT 200").bind(`%${q}%`)
    : c.env.DB.prepare("SELECT * FROM funcionarios ORDER BY nombre");
  return c.json((await stmt.all()).results);
});

interface MaestrosEntrada {
  personal?: Array<{ registro: unknown; nombre: unknown; especialidad?: unknown; equipo?: unknown; grupo?: unknown; excluidoExtras?: unknown }>;
  grupos?: Array<{ nombre: unknown; totalSemanal?: unknown }>;
  jornadas?: Array<{ grupo: unknown; dia: unknown; horas?: unknown; horaInicio?: unknown; horaFin?: unknown; almuerzoInicio?: unknown; almuerzoFin?: unknown }>;
}

const txt = (v: unknown) => (v === null || v === undefined ? null : String(v).trim().replace(/\.0+$/, "") || null);
const num = (v: unknown) => {
  const n = typeof v === "number" ? v : parseFloat(String(v ?? "").replace(",", "."));
  return Number.isFinite(n) ? n : null;
};
const hora = (v: unknown) => {
  const s = txt(v);
  return s && HORA.test(s) ? s : null;
};

app.post("/maestros/importar", requiere("admin"), async (c) => {
  const body = await c.req.json<MaestrosEntrada>();
  const db = c.env.DB;
  const stmts: D1PreparedStatement[] = [];
  const errores: string[] = [];
  const gruposVistos = new Set<string>();
  for (const g of body.grupos ?? []) {
    const nombre = txt(g.nombre);
    if (!nombre) continue;
    gruposVistos.add(nombre);
    stmts.push(db.prepare("INSERT INTO grupos (nombre, total_semanal) VALUES (?, ?) ON CONFLICT(nombre) DO UPDATE SET total_semanal = excluded.total_semanal").bind(nombre, num(g.totalSemanal)));
  }
  for (const j of body.jornadas ?? []) {
    const grupo = txt(j.grupo);
    const dia = txt(j.dia);
    if (!grupo || !dia || !(DIAS_ES as readonly string[]).includes(dia)) {
      errores.push(`Jornada inválida: ${grupo ?? "?"} / ${dia ?? "?"}`);
      continue;
    }
    if (!gruposVistos.has(grupo)) {
      gruposVistos.add(grupo);
      stmts.push(db.prepare("INSERT OR IGNORE INTO grupos (nombre) VALUES (?)").bind(grupo));
    }
    stmts.push(
      db.prepare(
        `INSERT INTO jornadas (grupo, dia, horas, hora_inicio, hora_fin, almuerzo_inicio, almuerzo_fin) VALUES (?, ?, ?, ?, ?, ?, ?)
         ON CONFLICT(grupo, dia) DO UPDATE SET horas = excluded.horas, hora_inicio = excluded.hora_inicio, hora_fin = excluded.hora_fin,
         almuerzo_inicio = excluded.almuerzo_inicio, almuerzo_fin = excluded.almuerzo_fin`,
      ).bind(grupo, dia, num(j.horas) ?? 0, hora(j.horaInicio), hora(j.horaFin), hora(j.almuerzoInicio), hora(j.almuerzoFin)),
    );
  }
  let personal = 0;
  for (const p of body.personal ?? []) {
    const registro = txt(p.registro);
    const nombre = txt(p.nombre);
    if (!registro || !nombre) continue;
    const grupo = txt(p.grupo);
    if (grupo && !gruposVistos.has(grupo)) {
      gruposVistos.add(grupo);
      stmts.push(db.prepare("INSERT OR IGNORE INTO grupos (nombre) VALUES (?)").bind(grupo));
    }
    personal++;
    stmts.push(
      db.prepare(
        `INSERT INTO funcionarios (registro, nombre, especialidad, equipo, grupo, excluido_extras) VALUES (?, ?, ?, ?, ?, ?)
         ON CONFLICT(registro) DO UPDATE SET nombre = excluded.nombre, especialidad = excluded.especialidad, equipo = excluded.equipo,
         grupo = excluded.grupo, excluido_extras = excluded.excluido_extras, actualizado_en = datetime('now')`,
      ).bind(registro, nombre, txt(p.especialidad), txt(p.equipo), grupo, /^(si|sí|1|true|x)$/i.test(String(p.excluidoExtras ?? "")) ? 1 : 0),
    );
  }
  for (let i = 0; i < stmts.length; i += 100) await db.batch(stmts.slice(i, i + 100));
  await auditar(c, "importar_maestros", { grupos: gruposVistos.size, personal });
  return c.json({ ok: true, grupos: gruposVistos.size, personal, errores });
});

app.put("/funcionarios/:registro", requiere("admin"), async (c) => {
  const b = await c.req.json<{ nombre?: string; especialidad?: string; equipo?: string; grupo?: string; excluidoExtras?: boolean; activo?: boolean }>();
  await c.env.DB.prepare(
    `UPDATE funcionarios SET nombre = COALESCE(?, nombre), especialidad = COALESCE(?, especialidad), equipo = COALESCE(?, equipo),
     grupo = COALESCE(?, grupo), excluido_extras = COALESCE(?, excluido_extras), activo = COALESCE(?, activo), actualizado_en = datetime('now')
     WHERE registro = ?`,
  ).bind(b.nombre ?? null, b.especialidad ?? null, b.equipo ?? null, b.grupo ?? null,
    b.excluidoExtras === undefined ? null : Number(b.excluidoExtras), b.activo === undefined ? null : Number(b.activo), c.req.param("registro")).run();
  await auditar(c, "editar_funcionario", { registro: c.req.param("registro"), ...b });
  return c.json({ ok: true });
});

async function validarFilas(db: D1Database, filas: FilaCruda[]): Promise<ResultadoFila[]> {
  const res = filas.map((f, i) => normalizarFila(f, i + 2));
  detectarCruces(res);
  const registros = [...new Set(res.flatMap((r) => (r.datos ? [r.datos.registro] : [])))];
  const existentes = new Set<string>();
  for (let i = 0; i < registros.length; i += 90) {
    const lote = registros.slice(i, i + 90);
    const { results } = await db.prepare(`SELECT registro FROM funcionarios WHERE registro IN (${lote.map(() => "?").join(",")})`).bind(...lote).all<{ registro: string }>();
    for (const r of results) existentes.add(r.registro);
  }
  for (const r of res) {
    if (r.datos && !existentes.has(r.datos.registro)) {
      r.errores.push(`El registro ${r.datos.registro} no existe en el maestro de personal`);
      r.datos = undefined;
    }
  }
  for (const r of res) {
    if (!r.datos) continue;
    const choque = await db.prepare("SELECT inicio, fin FROM turnos WHERE registro = ? AND inicio < ? AND fin > ? LIMIT 1")
      .bind(r.datos.registro, r.datos.fin, r.datos.inicio).first<{ inicio: string; fin: string }>();
    if (choque) {
      r.errores.push(`Se cruza con un turno ya registrado (${choque.inicio.replace("T", " ")} – ${choque.fin.replace("T", " ")})`);
      r.datos = undefined;
    }
  }
  return res;
}

app.post("/turnos/validar", requiere("supervisor"), async (c) => {
  const { filas } = await c.req.json<{ filas: FilaCruda[] }>();
  if (!Array.isArray(filas) || filas.length > 5000) return c.json({ error: "Envíe entre 1 y 5.000 filas" }, 400);
  return c.json(await validarFilas(c.env.DB, filas));
});

app.post("/turnos/cargar", requiere("supervisor"), async (c) => {
  const { filas, archivo } = await c.req.json<{ filas: FilaCruda[]; archivo?: string }>();
  if (!Array.isArray(filas) || filas.length === 0 || filas.length > 5000) return c.json({ error: "Envíe entre 1 y 5.000 filas" }, 400);
  const res = await validarFilas(c.env.DB, filas);
  const conError = res.filter((r) => r.errores.length);
  if (conError.length) return c.json({ error: "Hay filas con errores; corríjalas antes de cargar", filas: res }, 422);
  const cargaId = crypto.randomUUID();
  const db = c.env.DB;
  const stmts = [db.prepare("INSERT INTO cargas (id, archivo, filas, creado_por) VALUES (?, ?, ?, ?)").bind(cargaId, archivo ?? null, res.length, c.var.usuario.email)];
  for (const r of res) {
    const d = r.datos!;
    stmts.push(
      db.prepare(
        "INSERT INTO turnos (id, registro, inicio, fin, descontar_almuerzo, festivo_manual, actividad, observacion, carga_id, creado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
      ).bind(crypto.randomUUID(), d.registro, d.inicio, d.fin, Number(d.descontarAlmuerzo), Number(d.festivoManual), d.actividad, d.observacion, cargaId, c.var.usuario.email),
    );
  }
  for (let i = 0; i < stmts.length; i += 100) await db.batch(stmts.slice(i, i + 100));
  await auditar(c, "cargar_turnos", { cargaId, filas: res.length, archivo });
  return c.json({ ok: true, cargaId, filas: res.length });
});

app.post("/turnos", requiere("supervisor"), async (c) => {
  const fila = await c.req.json<FilaCruda>();
  const [r] = await validarFilas(c.env.DB, [fila]);
  if (!r?.datos) return c.json({ error: r?.errores.join(". ") || "Turno inválido", errores: r?.errores ?? [] }, 422);
  const d = r.datos;
  const id = crypto.randomUUID();
  await c.env.DB.prepare(
    "INSERT INTO turnos (id, registro, inicio, fin, descontar_almuerzo, festivo_manual, actividad, observacion, carga_id, creado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, NULL, ?)",
  ).bind(id, d.registro, d.inicio, d.fin, Number(d.descontarAlmuerzo), Number(d.festivoManual), d.actividad, d.observacion, c.var.usuario.email).run();
  await auditar(c, "registrar_turno", { id, ...d });
  return c.json({ ok: true, id, turno: d, advertencias: r.advertencias });
});

app.get("/turnos", async (c) => {
  const desde = c.req.query("desde");
  const hasta = c.req.query("hasta");
  if (!desde || !hasta || !FECHA.test(desde) || !FECHA.test(hasta)) return c.json({ error: "Indique desde y hasta (AAAA-MM-DD)" }, 400);
  const u = c.var.usuario;
  const cond = ["t.inicio >= ?", "t.inicio <= ?"];
  const params: unknown[] = [`${desde}T00:00`, `${hasta}T23:59`];
  const registro = u.rol === "funcionario" ? u.registro : c.req.query("registro");
  if (u.rol === "funcionario" && !registro) return c.json([]);
  if (registro) { cond.push("t.registro = ?"); params.push(registro); }
  const grupo = c.req.query("grupo");
  if (grupo && u.rol !== "funcionario") { cond.push("f.grupo = ?"); params.push(grupo); }
  const { results } = await c.env.DB.prepare(
    `SELECT t.*, f.nombre, f.grupo FROM turnos t JOIN funcionarios f ON f.registro = t.registro WHERE ${cond.join(" AND ")} ORDER BY t.inicio DESC LIMIT 2000`,
  ).bind(...params).all();
  return c.json(results);
});

app.delete("/turnos/:id", requiere("supervisor"), async (c) => {
  const id = c.req.param("id");
  const t = await c.env.DB.prepare("SELECT * FROM turnos WHERE id = ?").bind(id).first<{ creado_por: string }>();
  if (!t) return c.json({ error: "No existe" }, 404);
  if (c.var.usuario.rol !== "admin" && t.creado_por !== c.var.usuario.email) return c.json({ error: "Solo puede borrar turnos que usted cargó" }, 403);
  await c.env.DB.prepare("DELETE FROM turnos WHERE id = ?").bind(id).run();
  await auditar(c, "borrar_turno", t);
  return c.json({ ok: true });
});

app.get("/cargas", requiere("supervisor"), async (c) => {
  const { results } = await c.env.DB.prepare("SELECT * FROM cargas ORDER BY creado_en DESC LIMIT 200").all();
  return c.json(results);
});

app.delete("/cargas/:id", requiere("supervisor"), async (c) => {
  const id = c.req.param("id");
  const carga = await c.env.DB.prepare("SELECT * FROM cargas WHERE id = ?").bind(id).first<{ creado_por: string }>();
  if (!carga) return c.json({ error: "No existe" }, 404);
  if (c.var.usuario.rol !== "admin" && carga.creado_por !== c.var.usuario.email) return c.json({ error: "Solo puede deshacer cargas suyas" }, 403);
  await c.env.DB.batch([
    c.env.DB.prepare("DELETE FROM turnos WHERE carga_id = ?").bind(id),
    c.env.DB.prepare("DELETE FROM cargas WHERE id = ?").bind(id),
  ]);
  await auditar(c, "deshacer_carga", carga);
  return c.json({ ok: true });
});

app.post("/reporte", async (c) => {
  const b = await c.req.json<{ desde: string; hasta: string; registro?: string; grupo?: string; ajusteManual?: Partial<Reglas> }>();
  if (!FECHA.test(b.desde ?? "") || !FECHA.test(b.hasta ?? "") || b.desde > b.hasta) return c.json({ error: "Rango de fechas inválido" }, 400);
  const u = c.var.usuario;
  if (u.rol === "funcionario") {
    if (!u.registro) return c.json({ error: "Su usuario no está vinculado a un registro de personal. Pida al administrador que lo vincule." }, 400);
    b.registro = u.registro;
    b.grupo = undefined;
  }
  const ajuste: Partial<Reglas> = {};
  if (b.ajusteManual?.inicioNocturna && HORA.test(b.ajusteManual.inicioNocturna)) ajuste.inicioNocturna = b.ajusteManual.inicioNocturna;
  if (b.ajusteManual?.finNocturna && HORA.test(b.ajusteManual.finNocturna)) ajuste.finNocturna = b.ajusteManual.finNocturna;
  return c.json(await generarReporte(c.env.DB, { desde: b.desde, hasta: b.hasta, registro: b.registro || undefined, grupo: b.grupo || undefined, ajusteManual: ajuste }));
});

app.get("/reglas", async (c) => {
  const fecha = c.req.query("fecha") ?? new Date(Date.now() - 5 * 3600000).toISOString().slice(0, 10);
  const { results: ajustes } = await c.env.DB.prepare("SELECT * FROM ajustes_reglas ORDER BY desde").all<{ desde: string; nombre: string; cambios: string }>();
  const ajustesEmpresa = ajustes.map((a) => ({ desde: a.desde, nombre: a.nombre, cambios: JSON.parse(a.cambios) as Partial<Reglas> }));
  return c.json({ fecha, vigentes: reglasVigentes(fecha, { ajustesEmpresa }), legales: VERSIONES_LEGALES, ajustes });
});

app.post("/reglas", requiere("admin"), async (c) => {
  const b = await c.req.json<{ desde: string; nombre: string; cambios: Partial<Reglas> }>();
  if (!FECHA.test(b.desde ?? "") || !b.nombre?.trim()) return c.json({ error: "Indique fecha de vigencia y nombre" }, 400);
  const cambios: Partial<Reglas> = {};
  for (const k of CLAVES_REGLAS) {
    const v = b.cambios?.[k];
    if (v === undefined || v === null || v === "") continue;
    if (k === "inicioNocturna" || k === "finNocturna") {
      if (!HORA.test(String(v))) return c.json({ error: `${k} debe ser HH:MM` }, 400);
      (cambios as Record<string, unknown>)[k] = v;
    } else if (k === "domingoEsFestivo") (cambios as Record<string, unknown>)[k] = Boolean(v);
    else {
      const n = Number(v);
      if (!Number.isFinite(n) || n < 0 || n > 168) return c.json({ error: `${k} inválido` }, 400);
      (cambios as Record<string, unknown>)[k] = n;
    }
  }
  if (!Object.keys(cambios).length) return c.json({ error: "No hay cambios" }, 400);
  await c.env.DB.prepare("INSERT INTO ajustes_reglas (desde, nombre, cambios, creado_por) VALUES (?, ?, ?, ?)").bind(b.desde, b.nombre.trim(), JSON.stringify(cambios), c.var.usuario.email).run();
  await auditar(c, "crear_ajuste_reglas", b);
  return c.json({ ok: true });
});

app.delete("/reglas/:id", requiere("admin"), async (c) => {
  await c.env.DB.prepare("DELETE FROM ajustes_reglas WHERE id = ?").bind(c.req.param("id")).run();
  await auditar(c, "borrar_ajuste_reglas", { id: c.req.param("id") });
  return c.json({ ok: true });
});

app.get("/festivos", async (c) => {
  const anio = Number(c.req.query("anio") ?? new Date().getUTCFullYear());
  const { results } = await c.env.DB.prepare("SELECT * FROM festivos_extra WHERE fecha LIKE ? ORDER BY fecha").bind(`${anio}-%`).all();
  return c.json({ oficiales: festivosColombia(anio), extra: results });
});

app.post("/festivos", requiere("admin"), async (c) => {
  const b = await c.req.json<{ fecha: string; nombre: string }>();
  if (!FECHA.test(b.fecha ?? "") || !b.nombre?.trim()) return c.json({ error: "Fecha y nombre obligatorios" }, 400);
  await c.env.DB.prepare("INSERT OR REPLACE INTO festivos_extra (fecha, nombre) VALUES (?, ?)").bind(b.fecha, b.nombre.trim()).run();
  await auditar(c, "agregar_festivo", b);
  return c.json({ ok: true });
});

app.delete("/festivos/:fecha", requiere("admin"), async (c) => {
  await c.env.DB.prepare("DELETE FROM festivos_extra WHERE fecha = ?").bind(c.req.param("fecha")).run();
  await auditar(c, "borrar_festivo", { fecha: c.req.param("fecha") });
  return c.json({ ok: true });
});

app.get("/usuarios", requiere("admin"), async (c) =>
  c.json((await c.env.DB.prepare("SELECT u.*, f.nombre AS nombre_funcionario FROM usuarios u LEFT JOIN funcionarios f ON f.registro = u.registro ORDER BY u.email").all()).results),
);

app.put("/usuarios/:email", requiere("admin"), async (c) => {
  const b = await c.req.json<{ rol?: Rol; registro?: string | null; nombre?: string }>();
  if (b.rol && !(b.rol in NIVEL)) return c.json({ error: "Rol inválido" }, 400);
  const email = decodeURIComponent(c.req.param("email") ?? "").toLowerCase();
  await c.env.DB.prepare(
    `INSERT INTO usuarios (email, rol, registro, nombre) VALUES (?1, COALESCE(?2, 'funcionario'), ?3, ?4)
     ON CONFLICT(email) DO UPDATE SET rol = COALESCE(?2, rol), registro = CASE WHEN ?5 THEN ?3 ELSE registro END, nombre = COALESCE(?4, nombre)`,
  ).bind(email, b.rol ?? null, b.registro ?? null, b.nombre ?? null, b.registro !== undefined ? 1 : 0).run();
  await auditar(c, "editar_usuario", { email, ...b });
  return c.json({ ok: true });
});

app.get("/auditoria", requiere("admin"), async (c) =>
  c.json((await c.env.DB.prepare("SELECT * FROM auditoria ORDER BY id DESC LIMIT 500").all()).results),
);

app.onError((err, c) => {
  console.error(err);
  return c.json({ error: "Error interno del servidor" }, 500);
});

export default {
  fetch: app.fetch,
} satisfies ExportedHandler<Env>;
