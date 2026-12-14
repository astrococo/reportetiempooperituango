export class ErrorApi extends Error {
  constructor(public status: number, mensaje: string, public datos?: unknown) {
    super(mensaje);
  }
}

export async function api<T = unknown>(ruta: string, opciones: { metodo?: string; cuerpo?: unknown } = {}): Promise<T> {
  const r = await fetch(`/api${ruta}`, {
    method: opciones.metodo ?? (opciones.cuerpo ? "POST" : "GET"),
    headers: opciones.cuerpo ? { "Content-Type": "application/json" } : undefined,
    body: opciones.cuerpo ? JSON.stringify(opciones.cuerpo) : undefined,
    credentials: "same-origin",
  });
  const datos = await r.json().catch(() => ({}));
  if (!r.ok) throw new ErrorApi(r.status, (datos as { error?: string }).error ?? `Error ${r.status}`, datos);
  return datos as T;
}

export interface Usuario {
  email: string;
  nombre: string | null;
  rol: "funcionario" | "supervisor" | "admin";
  registro: string | null;
}
