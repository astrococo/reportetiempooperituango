import { Component, Suspense, type ReactNode } from "react";
import { NOMBRES_TIPO_HORA, TIPOS_HORA, type TipoHora } from "../lib/motor";

export const hoyBogota = () => new Date(Date.now() - 5 * 3600000).toISOString().slice(0, 10);
export const inicioMes = (f = hoyBogota()) => `${f.slice(0, 7)}-01`;
export const finMes = (f = hoyBogota()) => {
  const [y, m] = f.split("-").map(Number) as [number, number];
  return new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10);
};
export const fmt = (n: number) => n.toLocaleString("es-CO", { maximumFractionDigits: 2 });
export const fh = (s: string) => s.replace("T", " ");

export const COLOR_TIPO: Record<TipoHora, string> = {
  HOD: "var(--h-hod)", HON: "var(--h-hon)", HFD: "var(--h-hfd)", HFN: "var(--h-hfn)",
  HED: "var(--h-hed)", HEN: "var(--h-hen)", HEFD: "var(--h-hefd)", HEFN: "var(--h-hefn)",
};

export function Aviso({ tipo = "info", children }: { tipo?: "info" | "error" | "ok" | "alerta"; children: ReactNode }) {
  return <div className={`aviso aviso-${tipo}`} role={tipo === "error" ? "alert" : "status"}>{children}</div>;
}

export function Encabezado({ titulo, detalle, children }: { titulo: string; detalle?: string; children?: ReactNode }) {
  return (
    <div className="encabezado-pag">
      <div>
        <h1>{titulo}</h1>
        {detalle && <p>{detalle}</p>}
      </div>
      {children}
    </div>
  );
}

class Barrera extends Component<{ children: ReactNode; claveReinicio?: unknown }, { error: Error | null; clave: unknown }> {
  state = { error: null as Error | null, clave: this.props.claveReinicio };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  static getDerivedStateFromProps(p: { claveReinicio?: unknown }, s: { error: Error | null; clave: unknown }) {
    return p.claveReinicio !== s.clave ? { error: null, clave: p.claveReinicio } : null;
  }
  render() {
    return this.state.error ? <Aviso tipo="error">{this.state.error.message}</Aviso> : this.props.children;
  }
}

export function Protegido({ children, claveReinicio }: { children: ReactNode; claveReinicio?: unknown }) {
  return (
    <Barrera claveReinicio={claveReinicio}>
      <Suspense fallback={<div className="cargando">Cargando…</div>}>{children}</Suspense>
    </Barrera>
  );
}

export function TablaHoras({ filas, clave, etiqueta }: { filas: Array<{ horas: Record<TipoHora, number>; totalHoras: number; extras: number } & Record<string, unknown>>; clave: string; etiqueta: string }) {
  return (
    <div className="tabla">
      <table>
        <thead>
          <tr>
            <th>{etiqueta}</th>
            {TIPOS_HORA.map((t) => <th key={t} title={NOMBRES_TIPO_HORA[t]} className="num">{t}</th>)}
            <th className="num">Total</th>
            <th className="num">Extras</th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f, i) => (
            <tr key={i}>
              <td>{String(f[clave] ?? "")}</td>
              {TIPOS_HORA.map((t) => <td key={t} className="num">{f.horas[t] ? fmt(f.horas[t]) : "·"}</td>)}
              <td className="num"><b>{fmt(f.totalHoras)}</b></td>
              <td className="num">{fmt(f.extras)}</td>
            </tr>
          ))}
          {!filas.length && <tr><td colSpan={11} className="vacio">Sin datos en el periodo</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

export function Leyenda() {
  return (
    <div className="leyenda">
      {TIPOS_HORA.map((t) => (
        <span key={t}><i style={{ background: COLOR_TIPO[t] }} />{t}: {NOMBRES_TIPO_HORA[t]}</span>
      ))}
    </div>
  );
}

export function IconoApp({ tam = 34 }: { tam?: number }) {
  return (
    <svg className="icono-app" width={tam} height={tam} viewBox="0 0 32 32" aria-hidden="true">
      <rect width="32" height="32" rx="9" fill="var(--epm)" />
      <circle cx="16" cy="16" r="9" fill="none" stroke="var(--sobre-acento)" strokeWidth="2.2" />
      <path d="M16 16V10.5M16 16l4.2 2.2" fill="none" stroke="var(--sobre-acento)" strokeWidth="2.2" strokeLinecap="round" />
    </svg>
  );
}
