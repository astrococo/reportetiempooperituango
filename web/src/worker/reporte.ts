import {
  aHoras,
  calcular,
  lunesDeSemana,
  minutosVacios,
  sumarDias,
  TIPOS_HORA,
  type Alerta,
  type DiaEs,
  type Funcionario,
  type Jornada,
  type Minutos,
  type Reglas,
  type TipoHora,
  type Turno,
  type VersionReglas,
} from "../lib/motor";

export interface FiltroReporte {
  desde: string;
  hasta: string;
  registro?: string;
  grupo?: string;
  ajusteManual?: Partial<Reglas>;
}

interface FilaFuncionario {
  registro: string;
  nombre: string;
  especialidad: string | null;
  equipo: string | null;
  grupo: string | null;
  excluido_extras: number;
}

export async function cargarContexto(db: D1Database) {
  const [funcs, jornadas, grupos, ajustes, festivos] = await db.batch([
    db.prepare("SELECT registro, nombre, especialidad, equipo, grupo, excluido_extras FROM funcionarios"),
    db.prepare("SELECT grupo, dia, horas, almuerzo_inicio, almuerzo_fin FROM jornadas"),
    db.prepare("SELECT nombre, total_semanal FROM grupos"),
    db.prepare("SELECT desde, nombre, cambios FROM ajustes_reglas ORDER BY desde"),
    db.prepare("SELECT fecha FROM festivos_extra"),
  ]);
  const jornadasPorGrupo: Record<string, Jornada> = {};
  for (const g of grupos!.results as Array<{ nombre: string; total_semanal: number | null }>) {
    jornadasPorGrupo[g.nombre] = { dias: {}, totalSemanal: g.total_semanal ?? undefined };
  }
  for (const j of jornadas!.results as Array<{ grupo: string; dia: DiaEs; horas: number; almuerzo_inicio: string | null; almuerzo_fin: string | null }>) {
    const jor = (jornadasPorGrupo[j.grupo] ??= { dias: {} });
    jor.dias[j.dia] = { horas: j.horas, almuerzoInicio: j.almuerzo_inicio ?? undefined, almuerzoFin: j.almuerzo_fin ?? undefined };
  }
  const filasFunc = funcs!.results as unknown as FilaFuncionario[];
  const funcionarios: Record<string, Funcionario> = {};
  for (const f of filasFunc) {
    funcionarios[f.registro] = {
      id: f.registro,
      jornada: (f.grupo && jornadasPorGrupo[f.grupo]) || { dias: {} },
      excluidoDeExtras: !!f.excluido_extras,
    };
  }
  const ajustesEmpresa: VersionReglas[] = (ajustes!.results as Array<{ desde: string; nombre: string; cambios: string }>).map((a) => ({
    desde: a.desde,
    nombre: a.nombre,
    cambios: JSON.parse(a.cambios) as Partial<Reglas>,
  }));
  const festivosExtra = (festivos!.results as Array<{ fecha: string }>).map((f) => f.fecha);
  return { funcionarios, info: new Map(filasFunc.map((f) => [f.registro, f])), ajustesEmpresa, festivosExtra };
}

export async function generarReporte(db: D1Database, filtro: FiltroReporte) {
  const ctx = await cargarContexto(db);

  // Se amplía el rango a semanas completas para aplicar bien el tope semanal
  const desdeAmp = lunesDeSemana(filtro.desde);
  const hastaAmp = sumarDias(lunesDeSemana(filtro.hasta), 7);
  const cond: string[] = ["t.inicio >= ?", "t.inicio < ?"];
  const params: unknown[] = [`${desdeAmp}T00:00`, `${hastaAmp}T00:00`];
  if (filtro.registro) {
    cond.push("t.registro = ?");
    params.push(filtro.registro);
  }
  if (filtro.grupo) {
    cond.push("f.grupo = ?");
    params.push(filtro.grupo);
  }
  const { results } = await db
    .prepare(
      `SELECT t.id, t.registro, t.inicio, t.fin, t.descontar_almuerzo, t.festivo_manual, t.actividad
       FROM turnos t JOIN funcionarios f ON f.registro = t.registro
       WHERE ${cond.join(" AND ")} ORDER BY t.registro, t.inicio`,
    )
    .bind(...params)
    .all<{ id: string; registro: string; inicio: string; fin: string; descontar_almuerzo: number; festivo_manual: number; actividad: string | null }>();

  const turnos: Turno[] = results.map((t) => ({
    id: t.id,
    funcionarioId: t.registro,
    inicio: t.inicio,
    fin: t.fin,
    descontarAlmuerzo: !!t.descontar_almuerzo,
    festivoManual: !!t.festivo_manual,
  }));
  const calc = calcular(turnos, ctx.funcionarios, {
    ajustesEmpresa: ctx.ajustesEmpresa,
    festivosExtra: ctx.festivosExtra,
    ajusteManual: filtro.ajusteManual,
  });

  // Solo se reportan turnos que inician dentro del rango pedido
  const dentro = (fecha: string) => fecha >= filtro.desde && fecha <= filtro.hasta;
  const porTurno = new Map(results.map((t) => [t.id, t]));
  const detalle = calc.turnos
    .filter((r) => dentro(porTurno.get(r.turnoId)!.inicio.slice(0, 10)))
    .map((r) => {
      const t = porTurno.get(r.turnoId)!;
      const inf = ctx.info.get(r.funcionarioId);
      return {
        turnoId: r.turnoId,
        registro: r.funcionarioId,
        nombre: inf?.nombre ?? "",
        grupo: inf?.grupo ?? "",
        inicio: t.inicio,
        fin: t.fin,
        actividad: t.actividad,
        horas: aHoras(r.minutos),
        almuerzo: Math.round((r.minutosAlmuerzo / 60) * 100) / 100,
        extrasNoReconocidas: Math.round((r.extrasNoReconocidas / 60) * 100) / 100,
      };
    });

  const sumar = (acc: Minutos, m: Minutos) => {
    for (const k of TIPOS_HORA) acc[k] += m[k];
  };
  const porFunc = new Map<string, Minutos>();
  const porGrupo = new Map<string, Minutos>();
  const porDia = new Map<string, Minutos>();
  const total = minutosVacios();
  for (const r of calc.turnos) {
    const t = porTurno.get(r.turnoId)!;
    if (!dentro(t.inicio.slice(0, 10))) continue;
    const grupo = ctx.info.get(r.funcionarioId)?.grupo ?? "(sin grupo)";
    sumar(porFunc.get(r.funcionarioId) ?? porFunc.set(r.funcionarioId, minutosVacios()).get(r.funcionarioId)!, r.minutos);
    sumar(porGrupo.get(grupo) ?? porGrupo.set(grupo, minutosVacios()).get(grupo)!, r.minutos);
    const dia = t.inicio.slice(0, 10);
    sumar(porDia.get(dia) ?? porDia.set(dia, minutosVacios()).get(dia)!, r.minutos);
    sumar(total, r.minutos);
  }

  const totalHoras = (m: Minutos) => Math.round((TIPOS_HORA.reduce((s, k) => s + m[k], 0) / 60) * 100) / 100;
  const extrasHoras = (m: Minutos) => Math.round(((m.HED + m.HEN + m.HEFD + m.HEFN) / 60) * 100) / 100;

  // Domingos trabajados por mes (Ley 2466/2025: 3 o más en el mes = trabajo dominical habitual)
  const domingos = new Map<string, number>();
  for (const f of calc.festivosTrabajados) {
    if (!dentro(f.fecha)) continue;
    if (new Date(`${f.fecha}T00:00:00Z`).getUTCDay() !== 0) continue;
    const k = `${f.funcionarioId}|${f.fecha.slice(0, 7)}`;
    domingos.set(k, (domingos.get(k) ?? 0) + 1);
  }
  const alertas: Alerta[] = calc.alertas.filter((a) => a.fecha >= desdeAmp && a.fecha <= filtro.hasta);
  for (const [k, n] of domingos) {
    if (n >= 3) {
      const [func, mes] = k.split("|") as [string, string];
      alertas.push({ tipo: "DOMINICAL_HABITUAL", funcionarioId: func, fecha: `${mes}-01`, mensaje: `${n} domingos trabajados en ${mes}: trabajo dominical habitual (Ley 2466/2025)` });
    }
  }

  return {
    filtro: { ...filtro },
    total: { horas: aHoras(total), totalHoras: totalHoras(total), extras: extrasHoras(total) },
    porFuncionario: [...porFunc].map(([registro, m]) => {
      const inf = ctx.info.get(registro);
      return { registro, nombre: inf?.nombre ?? "", grupo: inf?.grupo ?? "", especialidad: inf?.especialidad ?? "", equipo: inf?.equipo ?? "", horas: aHoras(m), totalHoras: totalHoras(m), extras: extrasHoras(m) };
    }).sort((a, b) => a.nombre.localeCompare(b.nombre)),
    porGrupo: [...porGrupo].map(([grupo, m]) => ({ grupo, horas: aHoras(m), totalHoras: totalHoras(m), extras: extrasHoras(m) })),
    porDia: [...porDia].sort(([a], [b]) => a.localeCompare(b)).map(([fecha, m]) => ({ fecha, horas: aHoras(m), totalHoras: totalHoras(m), extras: extrasHoras(m) })),
    festivosTrabajados: calc.festivosTrabajados.filter((f) => dentro(f.fecha)).map((f) => ({ ...f, nombre: ctx.info.get(f.funcionarioId)?.nombre ?? "", horas: Math.round((f.minutos / 60) * 100) / 100 })),
    alertas: alertas.map((a) => ({ ...a, nombre: ctx.info.get(a.funcionarioId)?.nombre ?? "" })),
    detalle,
  };
}

export type Reporte = Awaited<ReturnType<typeof generarReporte>>;
export type { TipoHora };
