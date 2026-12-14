import { use } from "react";
import { TIPOS_HORA } from "../../lib/motor";
import type { Reporte } from "../../worker/reporte";
import { api, type Usuario } from "../api";
import { COLOR_TIPO, Encabezado, finMes, fmt, inicioMes, Leyenda } from "../comunes";
import { leer } from "../datos";

function Resumen({ usuario }: { usuario: Usuario }) {
  const desde = inicioMes();
  const hasta = finMes();
  const rep = use(leer(`/reporte#${desde}#${hasta}`, () => api<Reporte>("/reporte", { cuerpo: { desde, hasta } })));
  const maxDia = Math.max(1, ...rep.porDia.map((d) => d.totalHoras));
  const top = [...rep.porFuncionario].sort((a, b) => b.extras - a.extras).slice(0, 8);

  return (
    <>
      <div className="kpis">
        <div className="kpi"><span>Total horas</span><b className="cifra">{fmt(rep.total.totalHoras)}</b></div>
        <div className="kpi"><span>Ordinarias</span><b className="cifra">{fmt(rep.total.horas.HOD + rep.total.horas.HON)}</b></div>
        <div className="kpi"><span>Dominicales y festivas</span><b className="cifra">{fmt(rep.total.horas.HFD + rep.total.horas.HFN)}</b></div>
        <div className="kpi"><span>Extras</span><b className="cifra">{fmt(rep.total.extras)}</b></div>
        <div className="kpi"><span>% extras</span><b className="cifra">{rep.total.totalHoras ? fmt((rep.total.extras / rep.total.totalHoras) * 100) : 0}%</b></div>
        <div className={`kpi ${rep.alertas.length ? "kpi-alerta" : ""}`}><span>Alertas</span><b className="cifra">{rep.alertas.length}</b></div>
      </div>

      <div className="tarjeta">
        <h3>Horas por día</h3>
        <div className="columnas">
          {rep.porDia.map((d) => (
            <div key={d.fecha} className="columna" title={`${d.fecha}: ${fmt(d.totalHoras)} h`}>
              <div className="pila" style={{ height: `${(d.totalHoras / maxDia) * 100}%` }}>
                {TIPOS_HORA.map((t) => (d.horas[t] ? <div key={t} style={{ flexGrow: d.horas[t], background: COLOR_TIPO[t] }} /> : null))}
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
                {top.map((f) => <tr key={f.registro}><td>{f.nombre}</td><td className="sutil">{f.grupo}</td><td className="num"><b>{fmt(f.extras)} h</b></td></tr>)}
                {!top.length && <tr><td className="vacio">Sin datos</td></tr>}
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
  );
}

export function PaginaInicio({ usuario }: { usuario: Usuario }) {
  const mes = new Date().toLocaleDateString("es-CO", { month: "long", year: "numeric", timeZone: "America/Bogota" });
  return (
    <section>
      <Encabezado titulo={`Resumen de ${mes}`} detalle="Horas del mes en curso según las reglas vigentes." />
      <Resumen usuario={usuario} />
    </section>
  );
}
