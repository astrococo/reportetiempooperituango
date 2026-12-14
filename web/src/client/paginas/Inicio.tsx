import { useEffect, useState } from "react";
import { TIPOS_HORA } from "../../lib/motor";
import type { Reporte } from "../../worker/reporte";
import { api, type Usuario } from "../api";
import { Aviso, COLOR_TIPO, finMes, fmt, inicioMes, Leyenda } from "../comunes";

export function PaginaInicio({ usuario }: { usuario: Usuario }) {
  const [rep, setRep] = useState<Reporte | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    api<Reporte>("/reporte", { cuerpo: { desde: inicioMes(), hasta: finMes() } }).then(setRep).catch((e) => setError(e.message));
  }, []);

  const mes = new Date().toLocaleDateString("es-CO", { month: "long", year: "numeric", timeZone: "America/Bogota" });
  const maxDia = rep ? Math.max(1, ...rep.porDia.map((d) => d.totalHoras)) : 1;
  const top = rep ? [...rep.porFuncionario].sort((a, b) => b.extras - a.extras).slice(0, 8) : [];

  return (
    <section>
      <h1>Resumen de {mes}</h1>
      {error && <Aviso tipo={usuario.rol === "funcionario" ? "alerta" : "error"}>{error}</Aviso>}
      {rep && (
        <>
          <div className="kpis">
            <div className="kpi"><span>Total horas</span><b>{fmt(rep.total.totalHoras)}</b></div>
            <div className="kpi"><span>Ordinarias</span><b>{fmt(rep.total.horas.HOD + rep.total.horas.HON)}</b></div>
            <div className="kpi"><span>Dominicales/festivas</span><b>{fmt(rep.total.horas.HFD + rep.total.horas.HFN)}</b></div>
            <div className="kpi"><span>Extras</span><b>{fmt(rep.total.extras)}</b></div>
            <div className="kpi"><span>% extras</span><b>{rep.total.totalHoras ? fmt((rep.total.extras / rep.total.totalHoras) * 100) : 0}%</b></div>
            <div className={`kpi ${rep.alertas.length ? "kpi-alerta" : ""}`}><span>Alertas</span><b>{rep.alertas.length}</b></div>
          </div>

          <div className="tarjeta">
            <h3>Horas por día</h3>
            <div className="columnas">
              {rep.porDia.map((d) => (
                <div key={d.fecha} className="columna" title={`${d.fecha}: ${fmt(d.totalHoras)} h`}>
                  <div className="pila" style={{ height: `${(d.totalHoras / maxDia) * 100}%` }}>
                    {TIPOS_HORA.map((t) => d.horas[t] ? <div key={t} style={{ flexGrow: d.horas[t], background: COLOR_TIPO[t] }} /> : null)}
                  </div>
                  <span>{Number(d.fecha.slice(8))}</span>
                </div>
              ))}
              {!rep.porDia.length && <p className="vacio">Aún no hay turnos este mes.</p>}
            </div>
            <Leyenda />
          </div>

          {usuario.rol !== "funcionario" && (
            <div className="dos-col">
              <div className="tarjeta">
                <h3>Funcionarios con más horas extra</h3>
                <table>
                  <tbody>
                    {top.map((f) => <tr key={f.registro}><td>{f.nombre}</td><td>{f.grupo}</td><td className="num"><b>{fmt(f.extras)} h</b></td></tr>)}
                  </tbody>
                </table>
              </div>
              <div className="tarjeta">
                <h3>Últimas alertas</h3>
                <ul className="lista-alertas">
                  {rep.alertas.slice(0, 8).map((a, i) => <li key={i}><b>{a.nombre}</b> · {a.mensaje}</li>)}
                  {!rep.alertas.length && <li className="vacio">Sin alertas este mes</li>}
                </ul>
              </div>
            </div>
          )}
        </>
      )}
    </section>
  );
}
