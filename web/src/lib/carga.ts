/**
 * Plantilla de carga masiva de turnos y normalización/validación de filas.
 * Se usa en el navegador (vista previa) y en el servidor (validación definitiva).
 */

export const COLUMNAS_PLANTILLA = [
  { clave: "registro", titulo: "Registro", ayuda: "Número de registro del funcionario (obligatorio)", ancho: 14 },
  { clave: "nombre", titulo: "Nombre (opcional)", ayuda: "Solo informativo; se usa el del maestro de personal", ancho: 32 },
  { clave: "fechaInicio", titulo: "Fecha inicio", ayuda: "AAAA-MM-DD o DD/MM/AAAA", ancho: 14 },
  { clave: "horaInicio", titulo: "Hora inicio", ayuda: "HH:MM en formato 24 h", ancho: 12 },
  { clave: "fechaFin", titulo: "Fecha fin", ayuda: "Si está vacía se usa la fecha de inicio (o el día siguiente si la hora fin es menor)", ancho: 14 },
  { clave: "horaFin", titulo: "Hora fin", ayuda: "HH:MM en formato 24 h", ancho: 12 },
  { clave: "descontarAlmuerzo", titulo: "Descontar almuerzo", ayuda: "SI / NO (por defecto SI)", ancho: 12 },
  { clave: "festivo", titulo: "Festivo manual", ayuda: "SI para tratar el día como festivo aunque no lo sea", ancho: 12 },
  { clave: "actividad", titulo: "Actividad / Frente", ayuda: "Opcional", ancho: 30 },
  { clave: "observacion", titulo: "Observación", ayuda: "Opcional", ancho: 30 },
] as const;

export type ClaveColumna = (typeof COLUMNAS_PLANTILLA)[number]["clave"];
export type FilaCruda = Partial<Record<ClaveColumna, unknown>>;

export interface FilaTurno {
  registro: string;
  inicio: string; // YYYY-MM-DDTHH:mm
  fin: string;
  descontarAlmuerzo: boolean;
  festivoManual: boolean;
  actividad: string | null;
  observacion: string | null;
}

export interface ResultadoFila {
  fila: number; // número de fila en el Excel (1 = encabezado)
  datos?: FilaTurno;
  errores: string[];
  advertencias: string[];
}

const pad = (n: number) => String(n).padStart(2, "0");

/** Convierte número de serie de Excel, Date o texto a YYYY-MM-DD. */
export function normalizarFecha(v: unknown): string | null {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    return `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
  }
  if (typeof v === "number") {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return normalizarFecha(d);
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return valida(+m[1]!, +m[2]!, +m[3]!);
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) return valida(+m[3]!, +m[2]!, +m[1]!);
  return null;
}

function valida(y: number, mo: number, d: number): string | null {
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return `${y}-${pad(mo)}-${pad(d)}`;
}

/** Convierte fracción de día, Date o texto ("7:00", "7:00 p. m.", "19:30") a HH:mm. */
export function normalizarHora(v: unknown): string | null {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date && !Number.isNaN(v.getTime())) return `${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}`;
  if (typeof v === "number") {
    const frac = v % 1;
    const total = Math.round(frac * 24 * 60);
    if (v >= 1 && frac === 0) return "00:00";
    return `${pad(Math.floor(total / 60) % 24)}:${pad(total % 60)}`;
  }
  const s = String(v).trim().toLowerCase().replace(/\./g, "").replace(/\s+/g, " ");
  const m = s.match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*(am|pm|a m|p m)?$/);
  if (!m) return null;
  let h = +m[1]!;
  const mi = m[2] ? +m[2] : 0;
  const ampm = m[3]?.replace(" ", "");
  if (ampm === "pm" && h < 12) h += 12;
  if (ampm === "am" && h === 12) h = 0;
  if (h > 23 || mi > 59) return null;
  return `${pad(h)}:${pad(mi)}`;
}

function siNo(v: unknown, defecto: boolean): boolean {
  if (v === null || v === undefined || v === "") return defecto;
  if (typeof v === "boolean") return v;
  const s = String(v).trim().toLowerCase();
  if (["si", "sí", "s", "x", "1", "true", "verdadero", "yes"].includes(s)) return true;
  if (["no", "n", "0", "false", "falso"].includes(s)) return false;
  return defecto;
}

function texto(v: unknown): string | null {
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  return s ? s.slice(0, 500) : null;
}

function sumarDia(f: string): string {
  const d = new Date(`${f}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

export function normalizarFila(cruda: FilaCruda, numFila: number): ResultadoFila {
  const errores: string[] = [];
  const advertencias: string[] = [];
  const registro = texto(cruda.registro)?.replace(/\.0+$/, "") ?? null;
  if (!registro) errores.push("Falta el registro del funcionario");

  const fIni = normalizarFecha(cruda.fechaInicio);
  const hIni = normalizarHora(cruda.horaInicio);
  const hFin = normalizarHora(cruda.horaFin);
  let fFin = normalizarFecha(cruda.fechaFin);
  if (!fIni) errores.push("Fecha inicio inválida o vacía");
  if (!hIni) errores.push("Hora inicio inválida o vacía");
  if (!hFin) errores.push("Hora fin inválida o vacía");

  if (fIni && hIni && hFin && !fFin) {
    fFin = hFin <= hIni ? sumarDia(fIni) : fIni;
    if (hFin <= hIni) advertencias.push("Turno nocturno: se asumió que termina al día siguiente");
  }

  if (errores.length || !fIni || !hIni || !fFin || !hFin || !registro) return { fila: numFila, errores, advertencias };

  const inicio = `${fIni}T${hIni}`;
  const fin = `${fFin}T${hFin}`;
  if (fin <= inicio) errores.push("La fecha/hora fin debe ser posterior al inicio");
  const horas = (Date.parse(`${fin}:00Z`) - Date.parse(`${inicio}:00Z`)) / 3600000;
  if (horas > 24) errores.push(`El turno dura ${horas.toFixed(1)} h (máximo 24 h por registro)`);
  else if (horas > 16) advertencias.push(`Turno largo: ${horas.toFixed(1)} h`);

  return {
    fila: numFila,
    errores,
    advertencias,
    datos: errores.length
      ? undefined
      : {
          registro,
          inicio,
          fin,
          descontarAlmuerzo: siNo(cruda.descontarAlmuerzo, true),
          festivoManual: siNo(cruda.festivo, false),
          actividad: texto(cruda.actividad),
          observacion: texto(cruda.observacion),
        },
  };
}

/** Detecta turnos del mismo funcionario que se cruzan dentro del lote. */
export function detectarCruces(filas: ResultadoFila[]): void {
  const validas = filas.filter((f) => f.datos).sort((a, b) =>
    a.datos!.registro.localeCompare(b.datos!.registro) || a.datos!.inicio.localeCompare(b.datos!.inicio),
  );
  let previa: ResultadoFila | null = null;
  for (const b of validas) {
    const a = previa;
    if (a?.datos && b.datos && a.datos.registro === b.datos.registro && b.datos.inicio < a.datos.fin) {
      b.errores.push(`Se cruza con la fila ${a.fila}`);
      b.datos = undefined;
      continue;
    }
    previa = b;
  }
}
