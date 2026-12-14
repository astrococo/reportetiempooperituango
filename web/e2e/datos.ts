import ExcelJS from "exceljs";
import { mkdirSync } from "node:fs";

export const EXCEL_BASE = "../TablasReporteTiempoOperaciones.xlsx";

export async function crearTurnos(ruta: string, filas: Array<Array<string>>) {
  mkdirSync("test-results", { recursive: true });
  const libro = new ExcelJS.Workbook();
  const hoja = libro.addWorksheet("Turnos");
  hoja.addRow(["Registro", "Nombre (opcional)", "Fecha inicio", "Hora inicio", "Fecha fin", "Hora fin", "Descontar almuerzo", "Festivo manual", "Actividad / Frente", "Observación"]);
  for (const f of filas) hoja.addRow(f);
  await libro.xlsx.writeFile(ruta);
  return ruta;
}

export const TURNOS_VALIDOS = [
  ["113363", "", "2026-12-14", "07:00", "2026-12-14", "18:00", "SI", "NO", "Operación", ""],
  ["113363", "", "2026-12-15", "07:00", "2026-12-15", "18:00", "SI", "NO", "Operación", ""],
  ["113363", "", "2026-12-16", "07:00", "2026-12-16", "18:00", "SI", "NO", "Operación", ""],
  ["113363", "", "2026-12-17", "07:00", "2026-12-17", "18:00", "SI", "NO", "Operación", ""],
  ["113363", "", "2026-12-18", "07:00", "2026-12-18", "17:00", "SI", "NO", "Operación", ""],
  ["113363", "", "2026-12-13", "08:00", "2026-12-13", "20:00", "SI", "NO", "Domingo", ""],
  ["120759", "", "24/12/2026", "22:00", "", "06:00", "NO", "NO", "Turno Navidad", ""],
  ["120759", "", "2026-12-15", "07:00", "2026-12-15", "21:00", "SI", "", "Extra", ""],
];

export const TURNOS_CON_ERRORES = [
  ...TURNOS_VALIDOS.slice(0, 2),
  ["999999", "", "2026-12-15", "07:00", "2026-12-15", "12:00", "", "", "Inexistente", ""],
  ["113363", "", "2026-12-15", "17:00", "2026-12-15", "19:00", "", "", "Cruce", ""],
];
