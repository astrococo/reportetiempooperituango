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
  HOD: "#2E75B6", HON: "#1F3864", HFD: "#70AD47", HFN: "#375623",
  HED: "#ED7D31", HEN: "#C55A11", HEFD: "#C00000", HEFN: "#7B0000",
};

export function Aviso({ tipo = "info", children }: { tipo?: "info" | "error" | "ok" | "alerta"; children: React.ReactNode }) {
  return <div className={`aviso aviso-${tipo}`}>{children}</div>;
}

export function TablaHoras({ filas, clave, etiqueta }: { filas: Array<{ horas: Record<TipoHora, number>; totalHoras: number; extras: number } & Record<string, unknown>>; clave: string; etiqueta: string }) {
  return (
    <div className="tabla-scroll">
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
