import { bindings, defineConfig } from "cf/config";
import * as entrypoint from "./src/worker/index.ts" with { type: "cf-worker" };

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
      DB: bindings.d1({ id: "45a6ec6e-ae57-4dbf-a00c-2d7161acf720", name: "reporte-tiempo-epm" }),
      DOMINIO_PERMITIDO: bindings.text("epm.com.co"),
      ACCESS_TEAM_DOMAIN: bindings.text(ctx.mode === "development" ? "" : "reportetiempo.cloudflareaccess.com"),
      ACCESS_AUD: bindings.text(ctx.mode === "development" ? "" : "3b771a8b03f0ae3d876f7a4c8b2f357a94868d1e4e1a2c9512e5071f059fe003"),
      ...(ctx.mode === "development"
        ? { DEV_EMAIL: bindings.text(correoDev), ADMIN_EMAILS: bindings.text(process.env.ADMIN_EMAILS ?? correoDev) }
        : { ADMIN_EMAILS: bindings.text("juan.guarnizo@epm.com.co") }),
    },
  },
}));
