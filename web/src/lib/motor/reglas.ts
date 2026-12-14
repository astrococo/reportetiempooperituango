import { Fecha, Hora } from "./tiempo";

export interface Reglas {
  inicioNocturna: Hora;
  finNocturna: Hora;
  topeSemanalLegal: number;
  horasBaseFestivo: number;
  minimoJornadaCompletaFestivo: number;
  maxExtrasDia: number;
  maxExtrasSemana: number;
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
