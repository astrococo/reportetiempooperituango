import { use, useState } from "react";
import { NOMBRES_TIPO_HORA, TIPOS_HORA } from "../../lib/motor";
import type { Reporte } from "../../worker/reporte";
import { api, type Usuario } from "../api";
import { Aviso, COLOR_TIPO, Encabezado, fh, finMes, fmt, inicioMes, Leyenda, Protegido, TablaHoras } from "../comunes";
import { leer } from "../datos";
import { exportarReporte } from "../excel";

const OPCIONES_NOCTURNA = [
  { valor: "", texto: "Según la ley vigente en cada fecha" },
  { valor: "18:00", texto: "6:00 p. m." },
  { valor: "19:00", texto: "7:00 p. m." },
  { valor: "21:00", texto: "9:00 p. m." },
  { valor: "otra", texto: "Otra hora…" },
];

function SelectorGrupo({ valor, alCambiar }: { valor: string; alCambiar: (v: string) => void }) {
  const datos = use(leer<{ grupos: Array<{ nombre: string }> }>("/grupos"));
  return (
    <label>Grupo
      <select value={valor} onChange={(e) => alCambiar(e.target.value)}>
        <option value="">Todos</option>
        {datos.grupos.map((g) => <option key={g.nombre}>{g.nombre}</option>)}
      </select>
    </label>
  );
}

export function PaginaReporte({ usuario }: { usuario: Usuario }) {
  const [desde, setDesde] = useState(inicioMes());
  const [hasta, setHasta] = useState(finMes());
  const [grupo, setGrupo] = useState("");
  const [registro, setRegistro] = useState("");
  const [nocturna, setNocturna] = useState("");
  const [otraHora, setOtraHora] = useState("20:00");
  const [rep, setRep] = useState<Reporte | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [ocupado, setOcupado] = useState(false);
  const [vista, setVista] = useState<"funcionario" | "grupo" | "detalle" | "festivos" | "alertas">("funcionario");

  async function generar() {
    setOcupado(true);
    setError(null);
    try {
      const inicioNocturna = nocturna === "otra" ? otraHora : nocturna;
      setRep(await api<Reporte>("/reporte", { cuerpo: { desde, hasta, grupo, registro, ajusteManual: inicioNocturna ? { inicioNocturna } : undefined } }));
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setOcupado(false);
    }
  }

  const max = rep ? Math.max(1, ...TIPOS_HORA.map((t) => rep.total.horas[t])) : 1;

  return (
    <section>
      <Encabezado titulo="Reporte de horas" detalle="Clasificación por tipo de hora, con alertas de límites legales." />
      <div className="filtros">
        <label>Desde <input type="date" value={desde} onChange={(e) => setDesde(e.target.value)} /></label>
        <label>Hasta <input type="date" value={hasta} onChange={(e) => setHasta(e.target.value)} /></label>
        {usuario.rol !== "funcionario" && (
          <>
            <Protegido><SelectorGrupo valor={grupo} alCambiar={setGrupo} /></Protegido>
            <label>Registro <input value={registro} onChange={(e) => setRegistro(e.target.value)} placeholder="Todos" /></label>
          </>
        )}
        <label>Inicio de la jornada nocturna
          <select value={nocturna} onChange={(e) => setNocturna(e.target.value)}>
            {OPCIONES_NOCTURNA.map((o) => <option key={o.valor} value={o.valor}>{o.texto}</option>)}
          </select>
        </label>
        {nocturna === "otra" && <label>Hora <input type="time" value={otraHora} onChange={(e) => setOtraHora(e.target.value)} /></label>}
        <button className="boton primario" onClick={generar} disabled={ocupado}>{ocupado ? "Calculando…" : "Generar reporte"}</button>
        {rep && <button className="boton" onClick={() => exportarReporte(rep)}>⬇ Exportar Excel</button>}
      </div>
      <p className="sutil">Por defecto la nocturna inicia a las 9:00 p. m. hasta el 24-dic-2025 y a las 7:00 p. m. desde el 25-dic-2025 (Ley 2466 de 2025). Elegir otra hora la aplica a todo el periodo.</p>
      {error && <Aviso tipo="error">{error}</Aviso>}

      {rep && (
        <>
          <div className="kpis">
            <div className="kpi"><span>Total horas</span><b>{fmt(rep.total.totalHoras)}</b></div>
            <div className="kpi"><span>Horas extra</span><b>{fmt(rep.total.extras)}</b></div>
            <div className="kpi"><span>Funcionarios</span><b>{rep.porFuncionario.length}</b></div>
            <div className="kpi"><span>Turnos</span><b>{rep.detalle.length}</b></div>
            <div className={`kpi ${rep.alertas.length ? "kpi-alerta" : ""}`}><span>Alertas</span><b>{rep.alertas.length}</b></div>
          </div>

          <div className="tarjeta">
            <h3>Distribución por tipo de hora</h3>
            <div className="barras">
              {TIPOS_HORA.map((t) => (
                <div key={t} className="barra-fila" title={NOMBRES_TIPO_HORA[t]}>
                  <span className="barra-etq">{t}</span>
                  <div className="barra-pista"><div style={{ width: `${(rep.total.horas[t] / max) * 100}%`, background: COLOR_TIPO[t] }} /></div>
                  <span className="barra-val">{fmt(rep.total.horas[t])} h</span>
                </div>
              ))}
            </div>
            <Leyenda />
          </div>

          <div className="pestanas">
            {([["funcionario", "Por funcionario"], ["grupo", "Por grupo"], ["detalle", "Detalle por turno"], ["festivos", `Dominicales y festivos (${rep.festivosTrabajados.length})`], ["alertas", `Alertas (${rep.alertas.length})`]] as const).map(([id, t]) => (
              <button key={id} className={vista === id ? "on" : ""} onClick={() => setVista(id)}>{t}</button>
            ))}
          </div>

          {vista === "funcionario" && <TablaHoras filas={rep.porFuncionario.map((f) => ({ ...f, etiqueta: `${f.nombre} (${f.registro})` }))} clave="etiqueta" etiqueta="Funcionario" />}
          {vista === "grupo" && <TablaHoras filas={rep.porGrupo} clave="grupo" etiqueta="Grupo" />}
          {vista === "detalle" && (
            <div className="tabla alta">
              <table>
                <thead><tr><th>Funcionario</th><th>Inicio</th><th>Fin</th>{TIPOS_HORA.map((t) => <th key={t} className="num" title={NOMBRES_TIPO_HORA[t]}>{t}</th>)}<th className="num">Almuerzo</th></tr></thead>
                <tbody>
                  {rep.detalle.map((d) => (
                    <tr key={d.turnoId}>
                      <td>{d.nombre}</td><td>{fh(d.inicio)}</td><td>{fh(d.fin)}</td>
                      {TIPOS_HORA.map((t) => <td key={t} className="num">{d.horas[t] ? fmt(d.horas[t]) : "·"}</td>)}
                      <td className="num">{d.almuerzo ? fmt(d.almuerzo) : ""}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {vista === "festivos" && (
            <div className="tabla">
              <table>
                <thead><tr><th>Funcionario</th><th>Fecha</th><th className="num">Horas</th><th>Jornada completa (≥ 4 h)</th></tr></thead>
                <tbody>
                  {rep.festivosTrabajados.map((f) => (
                    <tr key={`${f.funcionarioId}${f.fecha}`}><td>{f.nombre} ({f.funcionarioId})</td><td>{f.fecha}</td><td className="num">{fmt(f.horas)}</td><td>{f.jornadaCompleta ? "Sí" : "No"}</td></tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {vista === "alertas" && (
            <div className="tabla">
              <table>
                <thead><tr><th>Tipo</th><th>Funcionario</th><th>Fecha</th><th>Detalle</th></tr></thead>
                <tbody>
                  {rep.alertas.map((a, i) => (
                    <tr key={i}><td><span className="etiqueta">{a.tipo.replace(/_/g, " ")}</span></td><td>{a.nombre} ({a.funcionarioId})</td><td>{a.fecha}</td><td>{a.mensaje}</td></tr>
                  ))}
                  {!rep.alertas.length && <tr><td colSpan={4} className="vacio">Sin alertas</td></tr>}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}
    </section>
  );
}
