/**
 * Utilidades de fecha/hora "ingenuas" (sin zona horaria).
 * Todo se maneja en minutos desde 1970-01-01T00:00 para evitar errores por
 * zona horaria o cambios de horario: Colombia no tiene horario de verano y los
 * turnos se registran en hora local.
 */

export type Fecha = string; // "YYYY-MM-DD"
export type FechaHora = string; // "YYYY-MM-DDTHH:mm"
export type Hora = string; // "HH:mm"

const MIN_DIA = 24 * 60;

export function fechaAMinutos(fecha: Fecha): number {
  const [y, m, d] = fecha.split("-").map(Number);
  if (!y || !m || !d) throw new Error(`Fecha inválida: ${fecha}`);
  return Date.UTC(y, m - 1, d) / 60000;
}

export function horaAMinutos(hora: Hora): number {
  const [h, m] = hora.split(":").map(Number);
  if (h === undefined || m === undefined || Number.isNaN(h) || Number.isNaN(m) || h < 0 || h > 24 || m < 0 || m > 59) {
    throw new Error(`Hora inválida: ${hora}`);
  }
  return h * 60 + m;
}

export function fechaHoraAMinutos(fh: FechaHora): number {
  const [f, h] = fh.split("T");
  if (!f || !h) throw new Error(`Fecha/hora inválida: ${fh}`);
  return fechaAMinutos(f) + horaAMinutos(h.slice(0, 5));
}

export function minutosAFecha(min: number): Fecha {
  return new Date(Math.floor(min / MIN_DIA) * MIN_DIA * 60000).toISOString().slice(0, 10);
}

export function inicioDelDia(min: number): number {
  return Math.floor(min / MIN_DIA) * MIN_DIA;
}

/** 0 = lunes … 6 = domingo */
export function diaSemana(fecha: Fecha): number {
  const d = new Date(fechaAMinutos(fecha) * 60000).getUTCDay();
  return (d + 6) % 7;
}

export function sumarDias(fecha: Fecha, dias: number): Fecha {
  return minutosAFecha(fechaAMinutos(fecha) + dias * MIN_DIA);
}

/** Lunes de la semana ISO a la que pertenece la fecha. */
export function lunesDeSemana(fecha: Fecha): Fecha {
  return sumarDias(fecha, -diaSemana(fecha));
}

export function solapamiento(a0: number, a1: number, b0: number, b1: number): number {
  return Math.max(0, Math.min(a1, b1) - Math.max(a0, b0));
}

export const DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"] as const;
export type DiaEs = (typeof DIAS_ES)[number];

export const MINUTOS_DIA = MIN_DIA;
