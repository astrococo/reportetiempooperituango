import { useSyncExternalStore } from "react";

export type Tema = "dark" | "light" | "gris";
export const TEMAS: Array<{ id: Tema; nombre: string }> = [
  { id: "dark", nombre: "Tema oscuro (EPM)" },
  { id: "light", nombre: "Tema claro (EPM)" },
  { id: "gris", nombre: "Gris de operación (EPM)" },
];

const CLAVE_TEMA = "reporte-tiempo-tema";
const oyentesTema = new Set<() => void>();

function temaActual(): Tema {
  const t = document.documentElement.dataset.tema;
  return t === "light" || t === "gris" ? t : "dark";
}

export function cambiarTema(t: Tema): void {
  document.documentElement.dataset.tema = t;
  try {
    localStorage.setItem(CLAVE_TEMA, t);
  } catch {
    document.documentElement.dataset.temaSinGuardar = "1";
  }
  for (const f of oyentesTema) f();
}

export function useTema(): Tema {
  return useSyncExternalStore(
    (f) => {
      oyentesTema.add(f);
      return () => oyentesTema.delete(f);
    },
    temaActual,
  );
}

function suscribirHash(f: () => void) {
  window.addEventListener("hashchange", f);
  return () => window.removeEventListener("hashchange", f);
}

export function useRuta(): string {
  return useSyncExternalStore(suscribirHash, () => location.hash.replace(/^#\/?/, ""));
}
