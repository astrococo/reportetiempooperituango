import { bindings, defineConfig } from "cf/config";
import * as entrypoint from "./src/worker/index.ts" with { type: "cf-worker" };

// En desarrollo local se simula el inicio de sesión con DEV_EMAIL (sin Cloudflare Access)
const correoDev = process.env.DEV_EMAIL ?? "admin.prueba@epm.com.co";

export default defineConfig((ctx) => ({
  worker: {
    name: "reporte-tiempo-epm",
    compatibilityDate: "2026-12-08",
    compatibilityFlags: ["nodejs_compat"],
    entrypoint,
    assets: {
      notFoundHandling: "single-page-application",
      runWorkerFirst: ["/api/*"],
    },
    observability: { enabled: true },
    env: {
      // Base de datos D1. Las migraciones de ./migrations se aplican solas al primer uso
      DB: bindings.d1({ id: "45a6ec6e-ae57-4dbf-a00c-2d7161acf720", name: "reporte-tiempo-epm" }),
      // Dominio(s) de correo permitidos, separados por coma
      DOMINIO_PERMITIDO: bindings.text("epm.com.co"),
      // Cloudflare Access: dominio del equipo (xxx.cloudflareaccess.com) y AUD de la aplicación
      ACCESS_TEAM_DOMAIN: bindings.text(ctx.mode === "development" ? "" : "reportetiempo.cloudflareaccess.com"),
      ACCESS_AUD: bindings.text(ctx.mode === "development" ? "" : "3b771a8b03f0ae3d876f7a4c8b2f357a94868d1e4e1a2c9512e5071f059fe003"),
      // Correos administradores (separados por coma). Siempre tienen acceso de admin.
      ...(ctx.mode === "development"
        ? { DEV_EMAIL: bindings.text(correoDev), ADMIN_EMAILS: bindings.text(process.env.ADMIN_EMAILS ?? correoDev) }
        : { ADMIN_EMAILS: bindings.text("juan.guarnizo@epm.com.co") }),
    },
  },
}));
