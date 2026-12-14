import { api } from "./api";

const cache = new Map<string, Promise<unknown>>();

export function leer<T>(clave: string, cargar: () => Promise<T> = () => api<T>(clave)): Promise<T> {
  let p = cache.get(clave) as Promise<T> | undefined;
  if (!p) {
    p = cargar();
    cache.set(clave, p);
  }
  return p;
}

export function invalidar(...prefijos: string[]): void {
  for (const k of [...cache.keys()]) {
    if (prefijos.some((p) => k.startsWith(p))) cache.delete(k);
  }
}
