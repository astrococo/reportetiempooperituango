import { use, useState } from "react";
import type { Reglas, VersionReglas } from "../../lib/motor";
import { api } from "../api";
import { Aviso, Encabezado, hoyBogota, Protegido } from "../comunes";
import { invalidar, leer } from "../datos";
import { leerMaestros } from "../excel";

interface InfoReglas { fecha: string; vigentes: Reglas; legales: VersionReglas[]; ajustes: Array<{ id: number; desde: string; nombre: string; cambios: string; creado_por: string }> }
interface UsuarioFila { email: string; rol: string; registro: string | null; nombre_funcionario: string | null; ultimo_acceso: string | null }
interface Festivos { oficiales: Array<{ fecha: string; nombre: string }>; extra: Array<{ fecha: string; nombre: string }> }
interface Grupos { grupos: Array<{ nombre: string; total_semanal: number | null }>; jornadas: Array<{ grupo: string; dia: string; horas: number; hora_inicio: string | null; hora_fin: string | null }> }
type Avisar = (tipo: "ok" | "error", texto: string) => void;

const DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"];
const ETIQUETAS: Record<keyof Reglas, string> = {
  inicioNocturna: "Inicio jornada nocturna",
  finNocturna: "Fin jornada nocturna",
  topeSemanalLegal: "Tope semanal (h)",
  horasBaseFestivo: "Horas festivas antes de extra festiva",
  minimoJornadaCompletaFestivo: "Mínimo jornada completa en festivo (h)",
  maxExtrasDia: "Máximo extras por día (h)",
  maxExtrasSemana: "Máximo extras por semana (h)",
  domingoEsFestivo: "Domingo se liquida como festivo",
};

function Maestros({ avisar, alCambiar }: { avisar: Avisar; alCambiar: () => void }) {
  const grupos = use(leer<Grupos>("/grupos"));
  const reglas = use(leer<InfoReglas>("/reglas"));
  async function importar(f?: File) {
    if (!f) return;
    try {
      const datos = await leerMaestros(f);
      const r = await api<{ grupos: number; personal: number; errores: string[] }>("/maestros/importar", { cuerpo: datos });
      avisar("ok", `Importados ${r.personal} funcionarios y ${r.grupos} grupos.${r.errores.length ? ` Avisos: ${r.errores.join("; ")}` : ""}`);
      invalidar("/grupos", "/reporte", "/usuarios");
      alCambiar();
    } catch (e) {
      avisar("error", (e as Error).message);
    }
  }
  return (
    <div className="tarjeta">
      <h3>1. Personal, grupos y jornadas</h3>
      <p className="sutil">Suba el Excel base (<code>TablasReporteTiempoOperaciones.xlsx</code>) con las hojas Personal, JornadaSemanal, JornadaDiaria y JornadaHoraria. Los registros existentes se actualizan. Para excluir directivos de horas extra agregue a Personal la columna <b>Excluido Extras</b> con SI.</p>
      <input type="file" accept=".xlsx" onChange={(e) => importar(e.target.files?.[0])} />
      <div className="tabla" style={{ marginTop: 12 }}>
        <table>
          <thead><tr><th>Grupo</th><th className="num">Semanal pactado</th>{DIAS.map((d) => <th key={d} className="num">{d.slice(0, 3)}</th>)}</tr></thead>
          <tbody>
            {grupos.grupos.map((g) => (
              <tr key={g.nombre}>
                <td>{g.nombre}</td>
                <td className="num">{g.total_semanal ?? "—"}{g.total_semanal && g.total_semanal > reglas.vigentes.topeSemanalLegal ? <span className="txt-alerta" title="Supera el tope legal vigente; el cálculo usa el tope legal"> ⚠</span> : null}</td>
                {DIAS.map((d) => {
                  const j = grupos.jornadas.find((x) => x.grupo === g.nombre && x.dia === d);
                  return <td key={d} className="num" title={j?.hora_inicio ? `${j.hora_inicio}–${j.hora_fin}` : ""}>{j?.horas ?? "—"}</td>;
                })}
              </tr>
            ))}
            {!grupos.grupos.length && <tr><td colSpan={9} className="vacio">Aún no hay grupos; suba el Excel base.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function ReglasCalculo({ avisar, alCambiar }: { avisar: Avisar; alCambiar: () => void }) {
  const reglas = use(leer<InfoReglas>("/reglas"));
  const [nuevo, setNuevo] = useState({ desde: hoyBogota(), nombre: "", inicioNocturna: "", otra: "20:00", topeSemanalLegal: "" });
  const refrescar = () => {
    invalidar("/reglas", "/reporte");
    alCambiar();
  };
  async function crear() {
    const inicio = nuevo.inicioNocturna === "otra" ? nuevo.otra : nuevo.inicioNocturna;
    const cambios: Partial<Reglas> = {};
    if (inicio) cambios.inicioNocturna = inicio;
    if (nuevo.topeSemanalLegal) cambios.topeSemanalLegal = Number(nuevo.topeSemanalLegal);
    try {
      await api("/reglas", { cuerpo: { desde: nuevo.desde, nombre: nuevo.nombre, cambios } });
      avisar("ok", "Ajuste guardado");
      refrescar();
    } catch (e) {
      avisar("error", (e as Error).message);
    }
  }
  return (
    <div className="tarjeta">
      <h3>2. Reglas de cálculo</h3>
      <p className="sutil">Vigentes hoy ({reglas.fecha}):</p>
      <div className="reglas">
        {(Object.keys(ETIQUETAS) as Array<keyof Reglas>).map((k) => (
          <div key={k}><span>{ETIQUETAS[k]}</span><b>{String(reglas.vigentes[k]).replace("true", "Sí").replace("false", "No")}</b></div>
        ))}
      </div>
      <details>
        <summary>Cambios legales incluidos</summary>
        <ul className="compacta">{reglas.legales.map((l) => <li key={l.desde + l.nombre}>{l.desde}: {l.nombre}</li>)}</ul>
      </details>
      <h4>Ajustes de la empresa</h4>
      <div className="tabla">
        <table>
          <thead><tr><th>Desde</th><th>Nombre</th><th>Cambios</th><th>Creado por</th><th /></tr></thead>
          <tbody>
            {reglas.ajustes.map((a) => (
              <tr key={a.id}><td>{a.desde}</td><td>{a.nombre}</td><td><code>{a.cambios}</code></td><td>{a.creado_por}</td>
                <td><button className="boton peligro chico" onClick={() => api(`/reglas/${a.id}`, { metodo: "DELETE" }).then(refrescar, (e: Error) => avisar("error", e.message))}>Eliminar</button></td></tr>
            ))}
            {!reglas.ajustes.length && <tr><td colSpan={5} className="vacio">Sin ajustes; se aplica la ley vigente.</td></tr>}
          </tbody>
        </table>
      </div>
      <div className="filtros">
        <label>Vigente desde <input type="date" value={nuevo.desde} onChange={(e) => setNuevo({ ...nuevo, desde: e.target.value })} /></label>
        <label>Nombre <input value={nuevo.nombre} placeholder="Ej.: Acuerdo nocturna 6 p. m." onChange={(e) => setNuevo({ ...nuevo, nombre: e.target.value })} /></label>
        <label>Inicio nocturna
          <select value={nuevo.inicioNocturna} onChange={(e) => setNuevo({ ...nuevo, inicioNocturna: e.target.value })}>
            <option value="">Sin cambio</option><option value="18:00">6:00 p. m.</option><option value="19:00">7:00 p. m.</option><option value="21:00">9:00 p. m.</option><option value="otra">Otra…</option>
          </select>
        </label>
        {nuevo.inicioNocturna === "otra" && <label>Hora <input type="time" value={nuevo.otra} onChange={(e) => setNuevo({ ...nuevo, otra: e.target.value })} /></label>}
        <label>Tope semanal (h) <input type="number" min={1} max={60} value={nuevo.topeSemanalLegal} placeholder="Sin cambio" onChange={(e) => setNuevo({ ...nuevo, topeSemanalLegal: e.target.value })} /></label>
        <button className="boton primario" onClick={crear}>Guardar ajuste</button>
      </div>
    </div>
  );
}

function ListaFestivos({ anio, avisar, alCambiar }: { anio: number; avisar: Avisar; alCambiar: () => void }) {
  const festivos = use(leer<Festivos>(`/festivos?anio=${anio}`));
  const [fest, setFest] = useState({ fecha: "", nombre: "" });
  const refrescar = () => {
    invalidar("/festivos", "/reporte");
    alCambiar();
  };
  return (
    <div className="dos-col">
      <div>
        <h4>Oficiales de Colombia (automáticos)</h4>
        <ul className="compacta">{festivos.oficiales.map((f) => <li key={f.fecha}>{f.fecha} · {f.nombre}</li>)}</ul>
      </div>
      <div>
        <h4>Días adicionales de la empresa</h4>
        <ul className="compacta">
          {festivos.extra.map((f) => <li key={f.fecha}>{f.fecha} · {f.nombre} <button className="boton peligro chico" onClick={() => api(`/festivos/${f.fecha}`, { metodo: "DELETE" }).then(refrescar, (e: Error) => avisar("error", e.message))}>×</button></li>)}
          {!festivos.extra.length && <li className="sutil">Ninguno</li>}
        </ul>
        <div className="filtros">
          <input type="date" value={fest.fecha} onChange={(e) => setFest({ ...fest, fecha: e.target.value })} />
          <input value={fest.nombre} placeholder="Ej.: Miércoles Santo (jornada familiar)" onChange={(e) => setFest({ ...fest, nombre: e.target.value })} />
          <button className="boton" onClick={() => api("/festivos", { cuerpo: fest }).then(refrescar, (e: Error) => avisar("error", e.message))}>Agregar</button>
        </div>
      </div>
    </div>
  );
}

function Usuarios({ avisar, alCambiar }: { avisar: Avisar; alCambiar: () => void }) {
  const usuarios = use(leer<UsuarioFila[]>("/usuarios"));
  const [usr, setUsr] = useState({ email: "", rol: "supervisor", registro: "" });
  const guardar = (email: string, cuerpo: Record<string, unknown>) =>
    api(`/usuarios/${encodeURIComponent(email)}`, { metodo: "PUT", cuerpo }).then(() => {
      invalidar("/usuarios");
      alCambiar();
    }, (e: Error) => avisar("error", e.message));
  return (
    <>
      <div className="tabla">
        <table>
          <thead><tr><th>Correo</th><th>Rol</th><th>Registro vinculado</th><th>Último acceso</th></tr></thead>
          <tbody>
            {usuarios.map((u) => (
              <tr key={u.email}>
                <td>{u.email}</td>
                <td>
                  <select value={u.rol} onChange={(e) => guardar(u.email, { rol: e.target.value })}>
                    <option value="funcionario">funcionario</option><option value="supervisor">supervisor</option><option value="admin">admin</option>
                  </select>
                </td>
                <td>
                  <input defaultValue={u.registro ?? ""} placeholder="Registro" style={{ width: 110 }} onBlur={(e) => e.target.value !== (u.registro ?? "") && guardar(u.email, { registro: e.target.value || null })} />
                  {u.nombre_funcionario && <span className="sutil"> {u.nombre_funcionario}</span>}
                </td>
                <td>{u.ultimo_acceso}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="filtros">
        <input value={usr.email} placeholder="correo@epm.com.co" onChange={(e) => setUsr({ ...usr, email: e.target.value })} />
        <select value={usr.rol} onChange={(e) => setUsr({ ...usr, rol: e.target.value })}><option value="funcionario">funcionario</option><option value="supervisor">supervisor</option><option value="admin">admin</option></select>
        <input value={usr.registro} placeholder="Registro (opcional)" onChange={(e) => setUsr({ ...usr, registro: e.target.value })} />
        <button className="boton" onClick={() => guardar(usr.email.trim().toLowerCase(), { rol: usr.rol, registro: usr.registro || null }).then(() => setUsr({ email: "", rol: "supervisor", registro: "" }))}>Agregar o actualizar usuario</button>
      </div>
    </>
  );
}

export function PaginaConfiguracion() {
  const [msg, setMsg] = useState<{ tipo: "ok" | "error"; texto: string } | null>(null);
  const [anio, setAnio] = useState(Number(hoyBogota().slice(0, 4)));
  const [version, setVersion] = useState(0);
  const avisar: Avisar = (tipo, texto) => setMsg({ tipo, texto });
  const alCambiar = () => setVersion((v) => v + 1);

  return (
    <section>
      <Encabezado titulo="Configuración" detalle="Maestros, reglas de cálculo, festivos y permisos." />
      {msg && <Aviso tipo={msg.tipo}>{msg.texto}</Aviso>}
      <Protegido claveReinicio={`m${version}`}><Maestros key={`m${version}`} avisar={avisar} alCambiar={alCambiar} /></Protegido>
      <Protegido claveReinicio={`r${version}`}><ReglasCalculo key={`r${version}`} avisar={avisar} alCambiar={alCambiar} /></Protegido>
      <div className="tarjeta">
        <h3>3. Festivos</h3>
        <label className="sutil">Año <input type="number" value={anio} onChange={(e) => setAnio(Number(e.target.value))} style={{ width: 90 }} /></label>
        <Protegido claveReinicio={`f${anio}${version}`}><ListaFestivos key={`f${anio}${version}`} anio={anio} avisar={avisar} alCambiar={alCambiar} /></Protegido>
      </div>
      <div className="tarjeta">
        <h3>4. Usuarios y permisos</h3>
        <p className="sutil"><b>Funcionario:</b> ve sus propios turnos y reporte (debe estar vinculado a su registro). <b>Supervisor:</b> carga turnos y ve todo. <b>Admin:</b> además configura.</p>
        <Protegido claveReinicio={`u${version}`}><Usuarios key={`u${version}`} avisar={avisar} alCambiar={alCambiar} /></Protegido>
      </div>
    </section>
  );
}
