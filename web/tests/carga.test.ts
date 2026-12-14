import { describe, expect, it } from "vitest";
import { detectarCruces, normalizarFecha, normalizarFila, normalizarHora } from "../src/lib/carga";

describe("normalización de la carga masiva", () => {
  it("acepta varios formatos de fecha y hora", () => {
    expect(normalizarFecha("24/12/2026")).toBe("2026-12-24");
    expect(normalizarFecha("2026-12-24")).toBe("2026-12-24");
    expect(normalizarFecha(46380)).toBe("2026-12-24");
    expect(normalizarFecha("31/02/2026")).toBeNull();
    expect(normalizarHora("7:00 p. m.")).toBe("19:00");
    expect(normalizarHora("12:00 a. m.")).toBe("00:00");
    expect(normalizarHora(0.75)).toBe("18:00");
    expect(normalizarHora("25:00")).toBeNull();
  });

  it("asume el día siguiente en turnos nocturnos sin fecha fin", () => {
    const r = normalizarFila({ registro: 1, fechaInicio: "2026-12-24", horaInicio: "22:00", horaFin: "06:00" }, 2);
    expect(r.datos?.fin).toBe("2026-12-25T06:00");
    expect(r.advertencias).toHaveLength(1);
  });

  it("detecta varios cruces seguidos sin fallar", () => {
    const filas = [
      normalizarFila({ registro: "1", fechaInicio: "2026-12-15", horaInicio: "07:00", horaFin: "12:00" }, 2),
      normalizarFila({ registro: "1", fechaInicio: "2026-12-15", horaInicio: "08:00", horaFin: "09:00" }, 3),
      normalizarFila({ registro: "1", fechaInicio: "2026-12-15", horaInicio: "10:00", horaFin: "11:00" }, 4),
      normalizarFila({ registro: "1", fechaInicio: "2026-12-15", horaInicio: "13:00", horaFin: "14:00" }, 5),
    ];
    detectarCruces(filas);
    expect(filas.map((f) => f.errores.length)).toEqual([0, 1, 1, 0]);
  });
});
