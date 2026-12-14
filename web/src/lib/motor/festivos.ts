/**
 * Festivos de Colombia.
 * - Ley 51 de 1983 (Ley Emiliani): algunos festivos se trasladan al lunes siguiente.
 * - Festivos religiosos móviles calculados a partir del Domingo de Pascua.
 */
import { Fecha, diaSemana, sumarDias } from "./tiempo";

export interface Festivo {
  fecha: Fecha;
  nombre: string;
}

/** Domingo de Pascua (algoritmo anónimo gregoriano / Meeus). */
export function domingoDePascua(anio: number): Fecha {
  const a = anio % 19;
  const b = Math.floor(anio / 100);
  const c = anio % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mes = Math.floor((h + l - 7 * m + 114) / 31);
  const dia = ((h + l - 7 * m + 114) % 31) + 1;
  return `${anio}-${String(mes).padStart(2, "0")}-${String(dia).padStart(2, "0")}`;
}

function f(anio: number, mes: number, dia: number): Fecha {
  return `${anio}-${String(mes).padStart(2, "0")}-${String(dia).padStart(2, "0")}`;
}

/** Traslada al lunes siguiente si no cae en lunes (Ley Emiliani). */
function alLunes(fecha: Fecha): Fecha {
  const dow = diaSemana(fecha);
  return dow === 0 ? fecha : sumarDias(fecha, 7 - dow);
}

export function festivosColombia(anio: number): Festivo[] {
  const pascua = domingoDePascua(anio);
  const lista: Festivo[] = [
    { fecha: f(anio, 1, 1), nombre: "Año Nuevo" },
    { fecha: alLunes(f(anio, 1, 6)), nombre: "Reyes Magos" },
    { fecha: alLunes(f(anio, 3, 19)), nombre: "San José" },
    { fecha: sumarDias(pascua, -3), nombre: "Jueves Santo" },
    { fecha: sumarDias(pascua, -2), nombre: "Viernes Santo" },
    { fecha: f(anio, 5, 1), nombre: "Día del Trabajo" },
    { fecha: sumarDias(pascua, 43), nombre: "Ascensión del Señor" },
    { fecha: sumarDias(pascua, 64), nombre: "Corpus Christi" },
    { fecha: sumarDias(pascua, 71), nombre: "Sagrado Corazón" },
    { fecha: alLunes(f(anio, 6, 29)), nombre: "San Pedro y San Pablo" },
    { fecha: f(anio, 7, 20), nombre: "Día de la Independencia" },
    { fecha: f(anio, 8, 7), nombre: "Batalla de Boyacá" },
    { fecha: alLunes(f(anio, 8, 15)), nombre: "Asunción de la Virgen" },
    { fecha: alLunes(f(anio, 10, 12)), nombre: "Día de la Raza" },
    { fecha: alLunes(f(anio, 11, 1)), nombre: "Todos los Santos" },
    { fecha: alLunes(f(anio, 11, 11)), nombre: "Independencia de Cartagena" },
    { fecha: f(anio, 12, 8), nombre: "Inmaculada Concepción" },
    { fecha: f(anio, 12, 25), nombre: "Navidad" },
  ];
  return lista.sort((a, b) => a.fecha.localeCompare(b.fecha));
}

/** Conjunto de fechas festivas para un rango de años (incluye festivos extra configurados). */
export function conjuntoFestivos(anios: number[], extra: Fecha[] = []): Set<Fecha> {
  const s = new Set<Fecha>(extra);
  for (const a of anios) for (const fe of festivosColombia(a)) s.add(fe.fecha);
  return s;
}
