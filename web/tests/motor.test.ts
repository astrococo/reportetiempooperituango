import { describe, expect, it } from "vitest";
import { aHoras, calcular, festivosColombia, reglasVigentes, type Funcionario, type Jornada, type Turno } from "../src/lib/motor";

const jornadaTecnicos: Jornada = {
  totalSemanal: 48,
  dias: {
    Lunes: { horas: 10 },
    Martes: { horas: 10 },
    Miércoles: { horas: 10 },
    Jueves: { horas: 10 },
    Viernes: { horas: 8 },
    Sábado: { horas: 0 },
    Domingo: { horas: 0 },
  },
};

const funcs: Record<string, Funcionario> = {
  "1": { id: "1", jornada: jornadaTecnicos },
  dir: { id: "dir", jornada: jornadaTecnicos, excluidoDeExtras: true },
};

const turno = (id: string, inicio: string, fin: string, extra: Partial<Turno> = {}): Turno => ({ id, funcionarioId: "1", inicio, fin, ...extra });

function horasDe(turnos: Turno[], opciones = {}) {
  const r = calcular(turnos, funcs, opciones);
  return { r, h: aHoras(r.turnos[0]!.minutos) };
}

describe("festivos de Colombia", () => {
  it("calcula los 18 festivos oficiales de 2026", () => {
    expect(festivosColombia(2026).map((f) => f.fecha)).toEqual([
      "2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03", "2026-05-01",
      "2026-05-18", "2026-06-08", "2026-06-15", "2026-06-29", "2026-07-20", "2026-08-07",
      "2026-08-17", "2026-10-12", "2026-11-02", "2026-11-16", "2026-12-08", "2026-12-25",
    ]);
  });
});

describe("reglas vigentes", () => {
  it("aplica la jornada nocturna desde las 19:00 tras la Ley 2466 de 2025", () => {
    expect(reglasVigentes("2025-12-24").inicioNocturna).toBe("21:00");
    expect(reglasVigentes("2025-12-25").inicioNocturna).toBe("19:00");
  });
  it("aplica la reducción de jornada de la Ley 2101 de 2021", () => {
    expect(reglasVigentes("2025-07-14").topeSemanalLegal).toBe(46);
    expect(reglasVigentes("2025-07-15").topeSemanalLegal).toBe(44);
    expect(reglasVigentes("2026-07-15").topeSemanalLegal).toBe(42);
  });
  it("permite el ajuste manual del inicio de la nocturna", () => {
    expect(reglasVigentes("2026-12-15", { ajusteManual: { inicioNocturna: "18:00" } }).inicioNocturna).toBe("18:00");
  });
});

describe("clasificación de horas", () => {
  it("día ordinario dentro de la jornada, descontando almuerzo", () => {
    const { h, r } = horasDe([turno("a", "2026-12-15T07:00", "2026-12-15T17:00")]);
    expect(h.HOD).toBe(9);
    expect(r.turnos[0]!.minutosAlmuerzo).toBe(60);
  });

  it("extras diurnas y nocturnas con nocturna a las 19:00", () => {
    const { h } = horasDe([turno("a", "2026-12-15T07:00", "2026-12-15T21:00")]);
    expect(h).toMatchObject({ HOD: 10, HED: 1, HEN: 2, HON: 0 });
  });

  it("nocturna configurable a las 18:00", () => {
    const { h } = horasDe([turno("a", "2026-12-15T07:00", "2026-12-15T21:00")], { ajusteManual: { inicioNocturna: "18:00" } });
    expect(h).toMatchObject({ HOD: 10, HED: 0, HEN: 3 });
  });

  it("antes de la reforma la nocturna iniciaba a las 21:00", () => {
    const { h } = horasDe([turno("a", "2025-06-10T07:00", "2025-06-10T21:00")]);
    expect(h).toMatchObject({ HOD: 10, HED: 3, HEN: 0 });
  });

  it("domingo: 8 h festivas y el resto extra festiva", () => {
    const { h, r } = horasDe([turno("a", "2026-12-13T08:00", "2026-12-13T20:00")]);
    expect(h).toMatchObject({ HFD: 8, HEFD: 2, HEFN: 1, HOD: 0 });
    expect(r.festivosTrabajados).toEqual([{ funcionarioId: "1", fecha: "2026-12-13", minutos: 660, jornadaCompleta: true }]);
  });

  it("domingo de menos de 4 h no es jornada completa (convención SINPRO)", () => {
    const { r } = horasDe([turno("a", "2026-12-13T08:00", "2026-12-13T11:00")]);
    expect(r.festivosTrabajados[0]!.jornadaCompleta).toBe(false);
  });

  it("turno que cruza la medianoche hacia un festivo (Navidad)", () => {
    const { h } = horasDe([turno("a", "2026-12-24T22:00", "2026-12-25T06:00")]);
    expect(h).toMatchObject({ HON: 2, HFN: 6, HEN: 0 });
  });

  it("festivo marcado manualmente", () => {
    const { h } = horasDe([turno("a", "2026-12-15T07:00", "2026-12-15T12:00", { festivoManual: true })]);
    expect(h).toMatchObject({ HFD: 5, HOD: 0 });
  });

  it("respeta el tope semanal legal de 42 h y alerta exceso de extras", () => {
    const turnos = [
      turno("lu", "2026-12-14T07:00", "2026-12-14T18:00"),
      turno("ma", "2026-12-15T07:00", "2026-12-15T18:00"),
      turno("mi", "2026-12-16T07:00", "2026-12-16T18:00"),
      turno("ju", "2026-12-17T07:00", "2026-12-17T18:00"),
      turno("vi", "2026-12-18T07:00", "2026-12-18T17:00"),
    ];
    const r = calcular(turnos, funcs);
    const vie = aHoras(r.turnos.find((t) => t.turnoId === "vi")!.minutos);
    expect(vie).toMatchObject({ HOD: 2, HED: 7 });
    expect(r.alertas.map((a) => a.tipo)).toEqual(expect.arrayContaining(["EXTRAS_DIA"]));
  });

  it("turno nocturno que cruza la medianoche consume la jornada del día en que inicia", () => {
    const { h } = horasDe([turno("a", "2026-12-14T18:00", "2026-12-15T07:00", { descontarAlmuerzo: false })], { ajusteManual: { inicioNocturna: "18:00" } });
    expect(h).toMatchObject({ HON: 10, HEN: 2, HED: 1, HOD: 0 });
  });

  it("el turno del día siguiente conserva su propia jornada", () => {
    const r = calcular([
      turno("a", "2026-12-14T22:00", "2026-12-15T06:00", { descontarAlmuerzo: false }),
      turno("b", "2026-12-15T07:00", "2026-12-15T17:00", { descontarAlmuerzo: false }),
    ], funcs);
    expect(aHoras(r.turnos[0]!.minutos)).toMatchObject({ HON: 8, HEN: 0 });
    expect(aHoras(r.turnos[1]!.minutos)).toMatchObject({ HOD: 10, HED: 0 });
  });

  it("dos turnos el mismo día comparten la jornada diaria y un solo almuerzo", () => {
    const r = calcular([
      turno("a", "2026-12-15T06:00", "2026-12-15T14:00"),
      turno("b", "2026-12-15T15:00", "2026-12-15T20:00"),
    ], funcs);
    const a = aHoras(r.turnos[0]!.minutos);
    const b = aHoras(r.turnos[1]!.minutos);
    expect(a).toMatchObject({ HOD: 7 });
    expect(b).toMatchObject({ HOD: 3, HED: 1, HEN: 1 });
  });

  it("directivos excluidos: las extras no se reconocen", () => {
    const r = calcular([{ id: "x", funcionarioId: "dir", inicio: "2026-12-15T07:00", fin: "2026-12-15T21:00" }], funcs);
    expect(aHoras(r.turnos[0]!.minutos)).toMatchObject({ HOD: 10, HED: 0, HEN: 0 });
    expect(r.turnos[0]!.extrasNoReconocidas).toBe(180);
  });

  it("detecta turnos inválidos y solapados", () => {
    const r = calcular([
      turno("a", "2026-12-15T07:00", "2026-12-15T06:00"),
      turno("b", "2026-12-15T07:00", "2026-12-15T12:00"),
      turno("c", "2026-12-15T11:00", "2026-12-15T13:00"),
      { id: "d", funcionarioId: "nadie", inicio: "2026-12-15T07:00", fin: "2026-12-15T08:00" },
    ], funcs);
    expect(r.alertas.map((a) => a.tipo).sort()).toEqual(["TURNO_INVALIDO", "TURNO_INVALIDO", "TURNO_SOLAPADO"]);
  });
});
