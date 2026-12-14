import { expect, test, type Page } from "@playwright/test";
import { crearTurnos, EXCEL_BASE, TURNOS_CON_ERRORES, TURNOS_VALIDOS } from "./datos";

function vigilarErrores(page: Page) {
  const errores: string[] = [];
  page.on("pageerror", (e) => errores.push(e.message));
  page.on("console", (m) => m.type() === "error" && errores.push(m.text()));
  return errores;
}

test.describe.serial("flujo completo del supervisor", () => {
  test("importa el Excel base de personal y jornadas", async ({ page }) => {
    const errores = vigilarErrores(page);
    await page.goto("/#/configuracion");
    await expect(page.getByRole("heading", { name: "Configuración" })).toBeVisible();
    await page.locator('input[type="file"]').first().setInputFiles(EXCEL_BASE);
    await expect(page.getByText(/Importados \d+ funcionarios y 9 grupos/)).toBeVisible({ timeout: 30_000 });
    await expect(page.getByRole("cell", { name: "TÉCNICOS", exact: true })).toBeVisible();
    expect(errores).toEqual([]);
  });

  test("rechaza filas inválidas y cruces antes de guardar", async ({ page }) => {
    const archivo = await crearTurnos("test-results/turnos-con-errores.xlsx", TURNOS_CON_ERRORES);
    await page.goto("/#/carga");
    await page.locator('input[type="file"]').setInputFiles(archivo);
    await expect(page.getByText("2 con errores")).toBeVisible();
    await expect(page.getByText(/El registro 999999 no existe/)).toBeVisible();
    await expect(page.getByText(/Se cruza con la fila/)).toBeVisible();
    await expect(page.getByRole("button", { name: /Corrija los errores/ })).toBeDisabled();
  });

  test("carga un lote válido y lo registra en el historial", async ({ page }) => {
    const archivo = await crearTurnos("test-results/turnos-validos.xlsx", TURNOS_VALIDOS);
    await page.goto("/#/carga");
    await page.locator('input[type="file"]').setInputFiles(archivo);
    await page.getByRole("button", { name: "Cargar 8 turnos" }).click();
    await expect(page.getByText("Se cargaron 8 turnos.")).toBeVisible();
    await expect(page.getByRole("cell", { name: "turnos-validos.xlsx" })).toBeVisible();
  });

  test("clasifica las horas según la ley vigente y con nocturna a las 6 p. m.", async ({ page }) => {
    await page.goto("/#/reporte");
    await page.getByLabel("Desde").fill("2026-12-01");
    await page.getByLabel("Hasta").fill("2026-12-31");
    await page.getByRole("button", { name: "Generar reporte" }).click();
    const fila = (registro: string) => page.getByRole("row", { name: new RegExp(`\\(${registro}\\)`) });
    await expect(fila("113363")).toContainText("42");
    await expect(fila("113363").getByRole("cell").nth(1)).toHaveText("42");
    await expect(fila("120759").getByRole("cell").nth(4)).toHaveText("6");
    await page.getByLabel("Inicio de la jornada nocturna").selectOption("18:00");
    await page.getByRole("button", { name: "Generar reporte" }).click();
    await expect(fila("120759").getByRole("cell").nth(6)).toHaveText("3");
    const descarga = page.waitForEvent("download");
    await page.getByRole("button", { name: /Exportar Excel/ }).click();
    expect((await descarga).suggestedFilename()).toBe("Reporte_tiempo_2026-12-01_a_2026-12-31.xlsx");
  });

  test("registra un turno individual con las mismas validaciones", async ({ page }) => {
    const errores = vigilarErrores(page);
    await page.goto("/#/turnos");
    const formulario = page.getByRole("form", { name: "Registrar turno individual" });
    await formulario.getByLabel("Registro").fill("113363");
    await formulario.getByLabel("Fecha inicio").fill("2027-01-12");
    await formulario.getByLabel("Hora inicio").fill("22:00");
    await formulario.getByLabel("Hora fin").fill("06:00");
    await formulario.getByRole("button", { name: "Guardar turno" }).click();
    await expect(formulario.getByText(/Turno registrado: 113363, 2027-01-12 22:00 a 2027-01-13 06:00/)).toBeVisible();
    await formulario.getByLabel("Fecha inicio").fill("2027-01-13");
    await formulario.getByLabel("Hora inicio").fill("05:00");
    await formulario.getByLabel("Hora fin").fill("08:00");
    await formulario.getByRole("button", { name: "Guardar turno" }).click();
    await expect(formulario.getByText(/Se cruza con un turno ya registrado/)).toBeVisible();
    await formulario.getByLabel("Registro").fill("999999");
    await formulario.getByLabel("Fecha inicio").fill("2027-01-14");
    await formulario.getByRole("button", { name: "Guardar turno" }).click();
    await expect(formulario.getByText(/El registro 999999 no existe/)).toBeVisible();
    await page.getByLabel("Desde").fill("2027-01-01");
    await page.getByLabel("Hasta").fill("2027-01-31");
    await page.getByRole("button", { name: "Buscar" }).click();
    await expect(page.getByRole("cell", { name: "2027-01-12 22:00" })).toBeVisible();
    expect(errores.filter((e) => !e.includes("status of 422"))).toEqual([]);
  });

  test("el tema elegido se conserva al recargar", async ({ page }) => {
    await page.goto("/#/inicio");
    await page.getByLabel("Tema de la app").selectOption("light");
    await page.reload();
    await expect(page.locator("html")).toHaveAttribute("data-tema", "light");
    await expect(page.getByRole("img", { name: "EPM" })).toBeVisible();
  });
});
