/**
 * Motor de clasificación de horas trabajadas.
 *
 * Tipos de hora (en minutos internamente):
 *   HOD  ordinaria diurna            HON  ordinaria nocturna
 *   HFD  dominical/festiva diurna    HFN  dominical/festiva nocturna
 *   HED  extra diurna                HEN  extra nocturna
 *   HEFD extra festiva diurna        HEFN extra festiva nocturna
 *
 * Reglas aplicadas (en orden cronológico, por funcionario):
 * 1. Cada turno se parte en tramos por medianoche, franja nocturna y almuerzo.
 * 2. Cada tramo pertenece al día calendario en que ocurre (un turno que cruza la
 *    medianoche hacia un festivo tiene horas festivas solo después de las 00:00).
 * 3. Día no festivo: es ordinaria mientras quede saldo de la jornada diaria del
 *    grupo y del tope semanal (mínimo entre el pactado y el legal vigente). El resto es extra.
 * 4. Día festivo/domingo: las primeras `horasBaseFestivo` son festivas ordinarias;
 *    el resto, extra festiva. No consumen el tope semanal ordinario.
 * 5. Si el funcionario está excluido de horas extra (directivos), las extras se
 *    reportan aparte como "no reconocidas".
 */
import { conjuntoFestivos } from "./festivos";
import { Reglas, VersionReglas, reglasVigentes } from "./reglas";
import {
  DIAS_ES,
  DiaEs,
  Fecha,
  FechaHora,
  Hora,
  MINUTOS_DIA,
  diaSemana,
  fechaAMinutos,
  fechaHoraAMinutos,
  horaAMinutos,
  inicioDelDia,
  lunesDeSemana,
  minutosAFecha,
} from "./tiempo";

export const TIPOS_HORA = ["HOD", "HON", "HFD", "HFN", "HED", "HEN", "HEFD", "HEFN"] as const;
export type TipoHora = (typeof TIPOS_HORA)[number];

export const NOMBRES_TIPO_HORA: Record<TipoHora, string> = {
  HOD: "Ordinaria diurna",
  HON: "Ordinaria nocturna",
  HFD: "Dominical/festiva diurna",
  HFN: "Dominical/festiva nocturna",
  HED: "Extra diurna",
  HEN: "Extra nocturna",
  HEFD: "Extra dominical/festiva diurna",
  HEFN: "Extra dominical/festiva nocturna",
};

export type Minutos = Record<TipoHora, number>;

export interface JornadaDia {
  /** Horas ordinarias pactadas ese día de la semana (0 = día de descanso). */
  horas: number;
  almuerzoInicio?: Hora;
  almuerzoFin?: Hora;
}

export interface Jornada {
  /** Jornada por día de la semana. */
  dias: Partial<Record<DiaEs, JornadaDia>>;
  /** Total semanal pactado para el grupo (h). Se usa el menor entre este y el legal. */
  totalSemanal?: number;
}

export interface Turno {
  id: string;
  funcionarioId: string;
  inicio: FechaHora;
  fin: FechaHora;
  /** Si se descuenta el almuerzo de la jornada (por defecto sí). */
  descontarAlmuerzo?: boolean;
  /** Fuerza que el día de inicio del turno sea tratado como festivo. */
  festivoManual?: boolean;
}

export interface Funcionario {
  id: string;
  jornada: Jornada;
  excluidoDeExtras?: boolean;
}

export interface OpcionesCalculo {
  festivosExtra?: Fecha[];
  versiones?: VersionReglas[];
  ajustesEmpresa?: VersionReglas[];
  /** Sobrescribe parámetros para todo el cálculo (p. ej. { inicioNocturna: "18:00" }). */
  ajusteManual?: Partial<Reglas>;
}

export interface ResultadoTurno {
  turnoId: string;
  funcionarioId: string;
  minutos: Minutos;
  minutosAlmuerzo: number;
  extrasNoReconocidas: number;
}

export type TipoAlerta = "EXTRAS_DIA" | "EXTRAS_SEMANA" | "TURNO_INVALIDO" | "TURNO_SOLAPADO" | "TURNO_LARGO" | "DOMINICAL_HABITUAL";

export interface Alerta {
  tipo: TipoAlerta;
  funcionarioId: string;
  fecha: Fecha;
  mensaje: string;
}

export interface DiaFestivoTrabajado {
  funcionarioId: string;
  fecha: Fecha;
  minutos: number;
  jornadaCompleta: boolean;
}

export interface ResultadoCalculo {
  turnos: ResultadoTurno[];
  totalesPorFuncionario: Record<string, Minutos>;
  festivosTrabajados: DiaFestivoTrabajado[];
  alertas: Alerta[];
}

export function minutosVacios(): Minutos {
  return { HOD: 0, HON: 0, HFD: 0, HFN: 0, HED: 0, HEN: 0, HEFD: 0, HEFN: 0 };
}

export function aHoras(m: Minutos): Record<TipoHora, number> {
  const r = {} as Record<TipoHora, number>;
  for (const t of TIPOS_HORA) r[t] = Math.round((m[t] / 60) * 100) / 100;
  return r;
}

const ALMUERZO_DEFECTO = { inicio: "12:00", fin: "13:00" };
const MAX_HORAS_TURNO = 24;

interface Tramo {
  inicio: number;
  fin: number;
  fecha: Fecha;
  nocturno: boolean;
}

/** Franjas nocturnas de un día como intervalos absolutos [ini, fin). */
function franjasNocturnas(dia0: number, r: Reglas): Array<[number, number]> {
  const ini = horaAMinutos(r.inicioNocturna);
  const fin = horaAMinutos(r.finNocturna);
  if (ini > fin) return [[dia0, dia0 + fin], [dia0 + ini, dia0 + MINUTOS_DIA]];
  return [[dia0 + ini, dia0 + fin]];
}

function partirEnTramos(ini: number, fin: number, reglasDe: (f: Fecha) => Reglas): Tramo[] {
  const tramos: Tramo[] = [];
  let cur = ini;
  while (cur < fin) {
    const dia0 = inicioDelDia(cur);
    const fecha = minutosAFecha(dia0);
    const finDia = Math.min(fin, dia0 + MINUTOS_DIA);
    const cortes = new Set<number>([cur, finDia]);
    const noct = franjasNocturnas(dia0, reglasDe(fecha));
    for (const [a, b] of noct) {
      if (a > cur && a < finDia) cortes.add(a);
      if (b > cur && b < finDia) cortes.add(b);
    }
    const puntos = [...cortes].sort((a, b) => a - b);
    for (let i = 0; i < puntos.length - 1; i++) {
      const a = puntos[i]!;
      const b = puntos[i + 1]!;
      const nocturno = noct.some(([x, y]) => a >= x && b <= y);
      tramos.push({ inicio: a, fin: b, fecha, nocturno });
    }
    cur = finDia;
  }
  return tramos;
}

export function calcular(
  turnos: Turno[],
  funcionarios: Record<string, Funcionario>,
  opciones: OpcionesCalculo = {},
): ResultadoCalculo {
  const alertas: Alerta[] = [];
  const resultados: ResultadoTurno[] = [];
  const totales: Record<string, Minutos> = {};

  // Cache de reglas por fecha
  const cacheReglas = new Map<Fecha, Reglas>();
  const reglasDe = (f: Fecha): Reglas => {
    let r = cacheReglas.get(f);
    if (!r) {
      r = reglasVigentes(f, opciones);
      cacheReglas.set(f, r);
    }
    return r;
  };

  // Festivos de los años involucrados
  const anios = new Set<number>();
  for (const t of turnos) {
    anios.add(Number(t.inicio.slice(0, 4)));
    anios.add(Number(t.fin.slice(0, 4)));
  }
  const festivos = conjuntoFestivos([...anios].filter((a) => !Number.isNaN(a)), opciones.festivosExtra);
  const festivosManuales = new Set<string>(); // `${funcionarioId}|${fecha}`

  const esFestivo = (funcId: string, f: Fecha): boolean =>
    festivos.has(f) || festivosManuales.has(`${funcId}|${f}`) || (reglasDe(f).domingoEsFestivo && diaSemana(f) === 6);

  // Validación y orden
  const validos: Array<Turno & { ini: number; finMin: number }> = [];
  for (const t of turnos) {
    let ini: number, fin: number;
    try {
      ini = fechaHoraAMinutos(t.inicio);
      fin = fechaHoraAMinutos(t.fin);
    } catch (e) {
      alertas.push({ tipo: "TURNO_INVALIDO", funcionarioId: t.funcionarioId, fecha: t.inicio.slice(0, 10), mensaje: `Turno ${t.id}: ${(e as Error).message}` });
      continue;
    }
    if (fin <= ini) {
      alertas.push({ tipo: "TURNO_INVALIDO", funcionarioId: t.funcionarioId, fecha: t.inicio.slice(0, 10), mensaje: `Turno ${t.id}: la hora final debe ser mayor que la inicial` });
      continue;
    }
    if (!funcionarios[t.funcionarioId]) {
      alertas.push({ tipo: "TURNO_INVALIDO", funcionarioId: t.funcionarioId, fecha: t.inicio.slice(0, 10), mensaje: `Turno ${t.id}: funcionario ${t.funcionarioId} no existe` });
      continue;
    }
    if (fin - ini > MAX_HORAS_TURNO * 60) {
      alertas.push({ tipo: "TURNO_LARGO", funcionarioId: t.funcionarioId, fecha: t.inicio.slice(0, 10), mensaje: `Turno ${t.id}: dura más de ${MAX_HORAS_TURNO} h, revise el registro` });
    }
    if (t.festivoManual) festivosManuales.add(`${t.funcionarioId}|${t.inicio.slice(0, 10)}`);
    validos.push({ ...t, ini, finMin: fin });
  }
  validos.sort((a, b) => a.funcionarioId.localeCompare(b.funcionarioId) || a.ini - b.ini);

  // Estado por funcionario
  const saldoDia = new Map<string, number>(); // func|fecha → minutos ordinarios restantes
  const ordSemana = new Map<string, number>(); // func|lunes → minutos ordinarios usados
  const baseFestivo = new Map<string, number>(); // func|fecha → minutos base festiva usados
  const almuerzoHecho = new Set<string>(); // func|fecha
  const extrasDia = new Map<string, number>();
  const extrasSemana = new Map<string, number>();
  const minutosFestivo = new Map<string, number>();
  const finAnterior = new Map<string, { fin: number; id: string }>();

  for (const t of validos) {
    const func = funcionarios[t.funcionarioId]!;
    const m = minutosVacios();
    let almuerzo = 0;
    let noReconocidas = 0;

    const prev = finAnterior.get(t.funcionarioId);
    if (prev && t.ini < prev.fin) {
      alertas.push({ tipo: "TURNO_SOLAPADO", funcionarioId: t.funcionarioId, fecha: t.inicio.slice(0, 10), mensaje: `Turno ${t.id} se cruza con el turno ${prev.id}` });
    }
    if (!prev || t.finMin > prev.fin) finAnterior.set(t.funcionarioId, { fin: t.finMin, id: t.id });

    // Ventanas de almuerzo a descontar (una por día, si el turno la cubre)
    const descAlm = t.descontarAlmuerzo ?? true;
    const ventanasAlmuerzo: Array<[number, number]> = [];
    if (descAlm) {
      for (let d0 = inicioDelDia(t.ini); d0 < t.finMin; d0 += MINUTOS_DIA) {
        const f = minutosAFecha(d0);
        const k = `${t.funcionarioId}|${f}`;
        if (almuerzoHecho.has(k)) continue;
        const jd = func.jornada.dias[DIAS_ES[diaSemana(f)]!];
        const a0 = d0 + horaAMinutos(jd?.almuerzoInicio ?? ALMUERZO_DEFECTO.inicio);
        const a1 = d0 + horaAMinutos(jd?.almuerzoFin ?? ALMUERZO_DEFECTO.fin);
        if (Math.min(a1, t.finMin) > Math.max(a0, t.ini)) {
          ventanasAlmuerzo.push([a0, a1]);
          almuerzoHecho.add(k);
        }
      }
    }

    for (const tr of partirEnTramos(t.ini, t.finMin, reglasDe)) {
      // Descontar almuerzo
      let dur = tr.fin - tr.inicio;
      for (const [a0, a1] of ventanasAlmuerzo) {
        const sol = Math.max(0, Math.min(tr.fin, a1) - Math.max(tr.inicio, a0));
        dur -= sol;
        almuerzo += sol;
      }
      if (dur <= 0) continue;

      const r = reglasDe(tr.fecha);
      const kDia = `${t.funcionarioId}|${tr.fecha}`;
      const kSem = `${t.funcionarioId}|${lunesDeSemana(tr.fecha)}`;
      let extra = 0;

      if (esFestivo(t.funcionarioId, tr.fecha)) {
        minutosFestivo.set(kDia, (minutosFestivo.get(kDia) ?? 0) + dur);
        const usado = baseFestivo.get(kDia) ?? 0;
        const toma = Math.max(0, Math.min(dur, r.horasBaseFestivo * 60 - usado));
        baseFestivo.set(kDia, usado + toma);
        extra = dur - toma;
        if (tr.nocturno) m.HFN += toma;
        else m.HFD += toma;
        if (extra > 0 && !func.excluidoDeExtras) {
          if (tr.nocturno) m.HEFN += extra;
          else m.HEFD += extra;
        }
      } else {
        if (!saldoDia.has(kDia)) {
          const jd = func.jornada.dias[DIAS_ES[diaSemana(tr.fecha)]!];
          saldoDia.set(kDia, Math.round((jd?.horas ?? 0) * 60));
        }
        const topeSem = Math.min(r.topeSemanalLegal, func.jornada.totalSemanal ?? Infinity) * 60;
        const usadoSem = ordSemana.get(kSem) ?? 0;
        const disponible = Math.max(0, Math.min(saldoDia.get(kDia)!, topeSem - usadoSem));
        const toma = Math.min(dur, disponible);
        saldoDia.set(kDia, saldoDia.get(kDia)! - toma);
        ordSemana.set(kSem, usadoSem + toma);
        extra = dur - toma;
        if (tr.nocturno) m.HON += toma;
        else m.HOD += toma;
        if (extra > 0 && !func.excluidoDeExtras) {
          if (tr.nocturno) m.HEN += extra;
          else m.HED += extra;
        }
      }

      if (extra > 0) {
        if (func.excluidoDeExtras) noReconocidas += extra;
        else {
          extrasDia.set(kDia, (extrasDia.get(kDia) ?? 0) + extra);
          extrasSemana.set(kSem, (extrasSemana.get(kSem) ?? 0) + extra);
        }
      }
    }

    resultados.push({ turnoId: t.id, funcionarioId: t.funcionarioId, minutos: m, minutosAlmuerzo: almuerzo, extrasNoReconocidas: noReconocidas });
    const tot = (totales[t.funcionarioId] ??= minutosVacios());
    for (const k of Object.keys(m) as TipoHora[]) tot[k] += m[k];
  }

  // Alertas de límites de extras
  for (const [k, min] of extrasDia) {
    const [func, fecha] = k.split("|") as [string, Fecha];
    const max = reglasDe(fecha).maxExtrasDia;
    if (min > max * 60) alertas.push({ tipo: "EXTRAS_DIA", funcionarioId: func, fecha, mensaje: `${(min / 60).toFixed(2)} h extra el ${fecha} (máximo ${max} h/día)` });
  }
  for (const [k, min] of extrasSemana) {
    const [func, lunes] = k.split("|") as [string, Fecha];
    const max = reglasDe(lunes).maxExtrasSemana;
    if (min > max * 60) alertas.push({ tipo: "EXTRAS_SEMANA", funcionarioId: func, fecha: lunes, mensaje: `${(min / 60).toFixed(2)} h extra en la semana del ${lunes} (máximo ${max} h/semana)` });
  }

  const festivosTrabajados: DiaFestivoTrabajado[] = [...minutosFestivo].map(([k, min]) => {
    const [funcionarioId, fecha] = k.split("|") as [string, Fecha];
    return { funcionarioId, fecha, minutos: min, jornadaCompleta: min >= reglasDe(fecha).minimoJornadaCompletaFestivo * 60 };
  });

  return { turnos: resultados, totalesPorFuncionario: totales, festivosTrabajados, alertas };
}

// Re-exportar para conveniencia
export { fechaAMinutos };
