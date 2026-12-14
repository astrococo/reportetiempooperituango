/**
 * Reglas de cálculo con vigencias.
 *
 * Cada versión aplica desde su fecha `desde` (inclusive) hasta la siguiente.
 * Los valores por defecto siguen la ley colombiana; el administrador puede
 * sobrescribir cualquier parámetro (p. ej. inicio de la nocturna a las 18:00).
 *
 * Fuentes:
 * - Ley 1846 de 2017: trabajo nocturno 21:00–06:00.
 * - Ley 2466 de 2025 (reforma laboral): trabajo nocturno 19:00–06:00 desde el 25-dic-2025.
 * - Ley 2101 de 2021: jornada máxima 47 h (15-jul-2023), 46 h (15-jul-2024),
 *   44 h (15-jul-2025), 42 h (15-jul-2026).
 * - CST art. 22 / Ley 50 de 1990: máximo 2 h extra diarias y 12 h semanales.
 * - Convención SINPRO-EPM 2025-2028, cláusula 6ª: domingo/festivo cuenta como jornada
 *   completa con 4 h o más; cláusula 7ª: un día laborado = 8 h.
 */
import { Fecha, Hora } from "./tiempo";

export interface Reglas {
  /** Hora de inicio del trabajo nocturno (p. ej. "19:00"). */
  inicioNocturna: Hora;
  /** Hora de fin del trabajo nocturno (p. ej. "06:00"). */
  finNocturna: Hora;
  /** Jornada máxima legal semanal en horas (ordinarias). */
  topeSemanalLegal: number;
  /** Horas de un domingo/festivo trabajadas como ordinarias festivas antes de volverse extras festivas. */
  horasBaseFestivo: number;
  /** Mínimo de horas trabajadas en domingo/festivo para contarlo como jornada completa (compensatorio). */
  minimoJornadaCompletaFestivo: number;
  /** Límite de horas extra por día (alerta). */
  maxExtrasDia: number;
  /** Límite de horas extra por semana (alerta). */
  maxExtrasSemana: number;
  /** Si el domingo se trata como día festivo. */
  domingoEsFestivo: boolean;
}

export interface VersionReglas {
  desde: Fecha;
  nombre: string;
  cambios: Partial<Reglas>;
}

export const REGLAS_BASE: Reglas = {
  inicioNocturna: "21:00",
  finNocturna: "06:00",
  topeSemanalLegal: 48,
  horasBaseFestivo: 8,
  minimoJornadaCompletaFestivo: 4,
  maxExtrasDia: 2,
  maxExtrasSemana: 12,
  domingoEsFestivo: true,
};

export const VERSIONES_LEGALES: VersionReglas[] = [
  { desde: "2017-07-01", nombre: "Ley 1846 de 2017 (nocturna 21:00)", cambios: { inicioNocturna: "21:00" } },
  { desde: "2023-07-15", nombre: "Ley 2101 de 2021 — 47 h", cambios: { topeSemanalLegal: 47 } },
  { desde: "2024-07-15", nombre: "Ley 2101 de 2021 — 46 h", cambios: { topeSemanalLegal: 46 } },
  { desde: "2025-07-15", nombre: "Ley 2101 de 2021 — 44 h", cambios: { topeSemanalLegal: 44 } },
  { desde: "2025-12-25", nombre: "Ley 2466 de 2025 (nocturna 19:00)", cambios: { inicioNocturna: "19:00" } },
  { desde: "2026-07-15", nombre: "Ley 2101 de 2021 — 42 h", cambios: { topeSemanalLegal: 42 } },
];

/**
 * Devuelve las reglas vigentes en una fecha: base → versiones legales → ajustes
 * de la empresa (que también pueden tener vigencia) → ajuste manual del cálculo.
 */
export function reglasVigentes(
  fecha: Fecha,
  opciones: { versiones?: VersionReglas[]; ajustesEmpresa?: VersionReglas[]; ajusteManual?: Partial<Reglas> } = {},
): Reglas {
  const versiones = [...(opciones.versiones ?? VERSIONES_LEGALES), ...(opciones.ajustesEmpresa ?? [])]
    .filter((v) => v.desde <= fecha)
    .sort((a, b) => a.desde.localeCompare(b.desde));
  let r: Reglas = { ...REGLAS_BASE };
  for (const v of versiones) r = { ...r, ...v.cambios };
  return { ...r, ...(opciones.ajusteManual ?? {}) };
}
