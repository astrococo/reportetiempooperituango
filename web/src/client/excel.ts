import type { Workbook, Worksheet, CellValue } from "exceljs";
import { COLUMNAS_PLANTILLA, type ClaveColumna, type FilaCruda } from "../lib/carga";
import { NOMBRES_TIPO_HORA, TIPOS_HORA } from "../lib/motor";
import type { Reporte } from "../worker/reporte";

async function nuevoLibro(): Promise<Workbook> {
  const ExcelJS = (await import("exceljs")).default;
  return new ExcelJS.Workbook();
}

async function leerLibro(archivo: File): Promise<Workbook> {
  const libro = await nuevoLibro();
  await libro.xlsx.load(await archivo.arrayBuffer());
  return libro;
}

function descargar(buffer: ArrayBuffer, nombre: string) {
  const url = URL.createObjectURL(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  const a = document.createElement("a");
  a.href = url;
  a.download = nombre;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const AZUL = "FF1F4E79";
function estiloEncabezado(hoja: Worksheet) {
  const fila = hoja.getRow(1);
  fila.font = { bold: true, color: { argb: "FFFFFFFF" } };
  fila.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
  fila.alignment = { vertical: "middle", wrapText: true };
  fila.height = 30;
  hoja.views = [{ state: "frozen", ySplit: 1 }];
}

export async function descargarPlantilla() {
  const libro = await nuevoLibro();
  const hoja = libro.addWorksheet("Turnos");
  hoja.columns = COLUMNAS_PLANTILLA.map((c) => ({ header: c.titulo, key: c.clave, width: c.ancho }));
  estiloEncabezado(hoja);
  hoja.addRow({ registro: "123456", nombre: "Ejemplo: turno diurno", fechaInicio: "2026-12-14", horaInicio: "07:00", fechaFin: "2026-12-14", horaFin: "17:00", descontarAlmuerzo: "SI", festivo: "NO", actividad: "Mantenimiento unidad 1" });
  hoja.addRow({ registro: "123456", nombre: "Ejemplo: turno nocturno", fechaInicio: "2026-12-15", horaInicio: "22:00", fechaFin: "2026-12-16", horaFin: "06:00", descontarAlmuerzo: "NO", festivo: "NO", actividad: "Turno de operación" });
  for (let r = 2; r <= 1000; r++) {
    hoja.getCell(`G${r}`).dataValidation = { type: "list", allowBlank: true, formulae: ['"SI,NO"'] };
    hoja.getCell(`H${r}`).dataValidation = { type: "list", allowBlank: true, formulae: ['"SI,NO"'] };
    for (const col of ["C", "E"]) hoja.getCell(`${col}${r}`).numFmt = "yyyy-mm-dd";
    for (const col of ["D", "F"]) hoja.getCell(`${col}${r}`).numFmt = "hh:mm";
  }
  const ayuda = libro.addWorksheet("Instrucciones");
  ayuda.columns = [{ header: "Columna", width: 22 }, { header: "Cómo diligenciarla", width: 90 }];
  estiloEncabezado(ayuda);
  for (const c of COLUMNAS_PLANTILLA) ayuda.addRow([c.titulo, c.ayuda]);
  ayuda.addRow([]);
  ayuda.addRow(["Reglas", "Una fila por turno continuo. Si el funcionario sale y vuelve, registre dos filas."]);
  ayuda.addRow(["", "Los domingos y festivos de Colombia se detectan automáticamente; 'Festivo manual' solo para casos especiales."]);
  ayuda.addRow(["", "Borre las filas de ejemplo antes de cargar. Máximo 5.000 filas por archivo."]);
  descargar(await libro.xlsx.writeBuffer(), "Plantilla_carga_turnos.xlsx");
}

function valorCelda(v: CellValue): unknown {
  if (v === null || v === undefined) return null;
  if (typeof v === "object" && !(v instanceof Date)) {
    if ("result" in v) return valorCelda(v.result as CellValue);
    if ("text" in v) return v.text;
    if ("richText" in v) return v.richText.map((t) => t.text).join("");
    return null;
  }
  return v;
}

const normalizar = (s: string) => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");

const ALIAS: Record<string, ClaveColumna> = {
  registro: "registro", cedula: "registro", codigo: "registro",
  nombre: "nombre", nombreopcional: "nombre", nombredelfuncionario: "nombre",
  fechainicio: "fechaInicio", horainicio: "horaInicio", fechafin: "fechaFin", horafin: "horaFin",
  fechafinal: "fechaFin", horafinal: "horaFin",
  descontaralmuerzo: "descontarAlmuerzo", almuerzo: "descontarAlmuerzo",
  festivomanual: "festivo", festivo: "festivo",
  actividadfrente: "actividad", actividad: "actividad", actividadfrentedetrabajo: "actividad",
  observacion: "observacion", observaciones: "observacion",
};

function filasDeHoja(hoja: Worksheet): Array<Record<string, unknown>> {
  const encabezados: string[] = [];
  hoja.getRow(1).eachCell((c, i) => (encabezados[i] = String(valorCelda(c.value) ?? "")));
  const filas: Array<Record<string, unknown>> = [];
  hoja.eachRow((fila, n) => {
    if (n === 1) return;
    const obj: Record<string, unknown> = {};
    let vacia = true;
    fila.eachCell((c, i) => {
      const v = valorCelda(c.value);
      if (v !== null && v !== "") vacia = false;
      if (encabezados[i]) obj[encabezados[i]!] = v;
    });
    if (!vacia) filas.push(obj);
  });
  return filas;
}

export async function leerTurnos(archivo: File): Promise<{ filas: FilaCruda[]; faltantes: string[] }> {
  const libro = await leerLibro(archivo);
  const hoja = libro.getWorksheet("Turnos") ?? libro.worksheets[0];
  if (!hoja) return { filas: [], faltantes: ["(hoja vacía)"] };
  const crudas = filasDeHoja(hoja);
  const filas = crudas.map((o) => {
    const f: FilaCruda = {};
    for (const [k, v] of Object.entries(o)) {
      const clave = ALIAS[normalizar(k)];
      if (clave) f[clave] = v;
    }
    return f;
  });
  const presentes = new Set(Object.keys(crudas[0] ?? {}).map((k) => ALIAS[normalizar(k)]));
  const faltantes = (["registro", "fechaInicio", "horaInicio", "horaFin"] as ClaveColumna[])
    .filter((c) => !presentes.has(c))
    .map((c) => COLUMNAS_PLANTILLA.find((x) => x.clave === c)!.titulo);
  return { filas, faltantes: crudas.length ? faltantes : [] };
}

/** Lee el Excel base actual (hojas Personal, JornadaSemanal, JornadaDiaria, JornadaHoraria). */
export async function leerMaestros(archivo: File) {
  const libro = await leerLibro(archivo);
  const hoja = (n: string) => {
    const h = libro.getWorksheet(n);
    return h ? filasDeHoja(h) : [];
  };
  const horaTxt = (v: unknown): string | null => {
    if (v instanceof Date) return `${String(v.getUTCHours()).padStart(2, "0")}:${String(v.getUTCMinutes()).padStart(2, "0")}`;
    if (typeof v === "number") {
      const t = Math.round((v % 1) * 1440);
      return `${String(Math.floor(t / 60)).padStart(2, "0")}:${String(t % 60).padStart(2, "0")}`;
    }
    if (typeof v === "string") {
      const m = v.trim().toLowerCase().replace(/\./g, "").match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm|a m|p m)?$/);
      if (!m) return null;
      let h = +m[1]!;
      const ap = m[3]?.replace(" ", "");
      if (ap === "pm" && h < 12) h += 12;
      if (ap === "am" && h === 12) h = 0;
      return `${String(h).padStart(2, "0")}:${m[2]}`;
    }
    return null;
  };
  const personal = hoja("Personal").map((p) => ({
    registro: p["Registro"], nombre: p["Nombre Funcionario"] ?? p["Nombre"], especialidad: p["Especialidad"], equipo: p["Equipo"], grupo: p["Grupo"], excluidoExtras: p["Excluido Extras"],
  }));
  const grupos = hoja("JornadaSemanal").map((g) => ({ nombre: g["Grupo"], totalSemanal: g["TotalSemanal"] }));
  const horas = new Map(hoja("JornadaDiaria").map((j) => [`${String(j["Grupo"]).trim()}|${String(j["Dia"]).trim()}`, j["Horas"]]));
  const horarias = hoja("JornadaHoraria");
  const jornadas = (horarias.length ? horarias : hoja("JornadaDiaria")).map((j) => {
    const k = `${String(j["Grupo"]).trim()}|${String(j["Dia"]).trim()}`;
    return {
      grupo: String(j["Grupo"]).trim(), dia: String(j["Dia"]).trim(), horas: horas.get(k) ?? j["Horas"] ?? 0,
      horaInicio: horaTxt(j["HoraInicioLabor"]), horaFin: horaTxt(j["HoraFinLabor"]),
      almuerzoInicio: horaTxt(j["HoraInicioAlmuerzo"]), almuerzoFin: horaTxt(j["HoraFinAlmuerzo"]),
    };
  });
  return { personal, grupos, jornadas };
}

export async function exportarReporte(rep: Reporte) {
  const libro = await nuevoLibro();
  const cols = TIPOS_HORA.map((t) => ({ header: `${t} · ${NOMBRES_TIPO_HORA[t]}`, key: t, width: 16 }));

  const res = libro.addWorksheet("Por funcionario");
  res.columns = [
    { header: "Registro", key: "registro", width: 12 }, { header: "Nombre", key: "nombre", width: 34 },
    { header: "Grupo", key: "grupo", width: 18 }, { header: "Equipo", key: "equipo", width: 16 },
    ...cols, { header: "Total horas", key: "total", width: 12 }, { header: "Total extras", key: "extras", width: 12 },
  ];
  estiloEncabezado(res);
  for (const f of rep.porFuncionario) res.addRow({ ...f, ...f.horas, total: f.totalHoras, extras: f.extras });
  res.addRow({ nombre: "TOTAL", ...rep.total.horas, total: rep.total.totalHoras, extras: rep.total.extras }).font = { bold: true };

  const gr = libro.addWorksheet("Por grupo");
  gr.columns = [{ header: "Grupo", key: "grupo", width: 20 }, ...cols, { header: "Total horas", key: "total", width: 12 }, { header: "Total extras", key: "extras", width: 12 }];
  estiloEncabezado(gr);
  for (const g of rep.porGrupo) gr.addRow({ grupo: g.grupo, ...g.horas, total: g.totalHoras, extras: g.extras });

  const det = libro.addWorksheet("Detalle por turno");
  det.columns = [
    { header: "Registro", key: "registro", width: 12 }, { header: "Nombre", key: "nombre", width: 34 }, { header: "Grupo", key: "grupo", width: 16 },
    { header: "Inicio", key: "inicio", width: 17 }, { header: "Fin", key: "fin", width: 17 }, { header: "Actividad", key: "actividad", width: 28 },
    ...cols, { header: "Almuerzo descontado", key: "almuerzo", width: 12 }, { header: "Extras no reconocidas", key: "noRec", width: 12 },
  ];
  estiloEncabezado(det);
  for (const d of rep.detalle) det.addRow({ ...d, inicio: d.inicio.replace("T", " "), fin: d.fin.replace("T", " "), ...d.horas, noRec: d.extrasNoReconocidas });

  const fes = libro.addWorksheet("Dominicales y festivos");
  fes.columns = [{ header: "Registro", key: "funcionarioId", width: 12 }, { header: "Nombre", key: "nombre", width: 34 }, { header: "Fecha", key: "fecha", width: 12 }, { header: "Horas", key: "horas", width: 10 }, { header: "Jornada completa (≥ 4 h)", key: "jc", width: 22 }];
  estiloEncabezado(fes);
  for (const f of rep.festivosTrabajados) fes.addRow({ ...f, jc: f.jornadaCompleta ? "SI" : "NO" });

  const al = libro.addWorksheet("Alertas");
  al.columns = [{ header: "Tipo", key: "tipo", width: 20 }, { header: "Registro", key: "funcionarioId", width: 12 }, { header: "Nombre", key: "nombre", width: 34 }, { header: "Fecha", key: "fecha", width: 12 }, { header: "Detalle", key: "mensaje", width: 70 }];
  estiloEncabezado(al);
  for (const a of rep.alertas) al.addRow(a);

  descargar(await libro.xlsx.writeBuffer(), `Reporte_tiempo_${rep.filtro.desde}_a_${rep.filtro.hasta}.xlsx`);
}
