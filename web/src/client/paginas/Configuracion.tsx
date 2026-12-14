import { useEffect, useState } from "react";
import type { Reglas, VersionReglas } from "../../lib/motor";
import { api } from "../api";
import { Aviso, hoyBogota } from "../comunes";
import { leerMaestros } from "../excel";

interface InfoReglas { fecha: string; vigentes: Reglas; legales: VersionReglas[]; ajustes: Array<{ id: number; desde: string; nombre: string; cambios: string; creado_por: string }> }
interface UsuarioFila { email: string; rol: string; registro: string | null; nombre_funcionario: string | null; ultimo_acceso: string | null }
interface Festivos { oficiales: Array<{ fecha: string; nombre: string }>; extra: Array<{ fecha: string; nombre: string }> }
interface Grupos { grupos: Array<{ nombre: string; total_semanal: number | null }>; jornadas: Array<{ grupo: string; dia: string; horas: number; hora_inicio: string | null; hora_fin: string | null }> }

const ETIQUETAS: Record<keyof Reglas, string> = {
  inicioNocturna: "Inicio jornada nocturna",
  finNocturna: "Fin jornada nocturna",
  topeSemanalLegal: "Tope semanal (h)",
  horasBaseFestivo: "Horas festivas antes de extra festiva",
  minimoJornadaCompletaFestivo: "Mínimo para jornada completa en festivo (h)",
  maxExtrasDia: "Máximo extras por día (h)",
  maxExtrasSemana: "Máximo extras por semana (h)",
  domingoEsFestivo: "Domingo se liquida como festivo",
};

export function PaginaConfiguracion() {
  const [msg, setMsg] = useState<{ tipo: "ok" | "error"; texto: string } | null>(null);
  const [reglas, setReglas] = useState<InfoReglas | null>(null);
  const [usuarios, setUsuarios] = useState<UsuarioFila[]>([]);
  const [festivos, setFestivos] = useState<Festivos | null>(null);
  const [grupos, setGrupos] = useState<Grupos | null>(null);
  const [anio, setAnio] = useState(Number(hoyBogota().slice(0, 4)));
  const [nuevo, setNuevo] = useState({ desde: hoyBogota(), nombre: "", inicioNocturna: "", otra: "20:00", topeSemanalLegal: "" });
  const [fest, setFest] = useState({ fecha: "", nombre: "" });
  const [usr, setUsr] = useState({ email: "", rol: "supervisor", registro: "" });

  const ok = (texto: string) => setMsg({ tipo: "ok", texto });
  const fallo = (e: unknown) => setMsg({ tipo: "error", texto: (e as Error).message });
  const refrescar = () => {
    api<InfoReglas>("/reglas").then(setReglas).catch(fallo);
    api<UsuarioFila[]>("/usuarios").then(setUsuarios).catch(fallo);
    api<Grupos>("/grupos").then(setGrupos).catch(fallo);
  };
  useEffect(refrescar, []);
  useEffect(() => void api<Festivos>(`/festivos?anio=${anio}`).then(setFestivos).catch(fallo), [anio]);

  async function importarMaestros(f?: File) {
    if (!f) return;
    try {
      const datos = await leerMaestros(f);
      const r = await api<{ grupos: number; personal: number; errores: string[] }>("/maestros/importar", { cuerpo: datos });
      ok(`Importados ${r.personal} funcionarios y ${r.grupos} grupos.${r.errores.length ? ` Avisos: ${r.errores.join("; ")}` : ""}`);
      refrescar();
    } catch (e) { fallo(e); }
  }

  async function crearAjuste() {
    const inicio = nuevo.inicioNocturna === "otra" ? nuevo.otra : nuevo.inicioNocturna;
    const cambios: Partial<Reglas> = {};
    if (inicio) cambios.inicioNocturna = inicio;
    if (nuevo.topeSemanalLegal) cambios.topeSemanalLegal = Number(nuevo.topeSemanalLegal);
    try {
      await api("/reglas", { cuerpo: { desde: nuevo.desde, nombre: nuevo.nombre, cambios } });
      ok("Ajuste guardado");
      setNuevo({ ...nuevo, nombre: "" });
      refrescar();
    } catch (e) { fallo(e); }
  }

  return (
    <section>
      <h1>Configuración</h1>
      {msg && <Aviso tipo={msg.tipo}>{msg.texto}</Aviso>}

      <div className="tarjeta">
        <h3>1. Personal, grupos y jornadas</h3>
        <p>Suba el Excel base (<code>TablasReporteTiempoOperaciones.xlsx</code>) con las hojas <i>Personal</i>, <i>JornadaSemanal</i>, <i>JornadaDiaria</i> y <i>JornadaHoraria</i>. Los registros existentes se actualizan. Para excluir directivos de horas extra agregue a <i>Personal</i> la columna <b>Excluido Extras</b> con SI.</p>
        <input type="file" accept=".xlsx" onChange={(e) => importarMaestros(e.target.files?.[0])} />
        {grupos && (
          <div className="tabla-scroll">
            <table>
              <thead><tr><th>Grupo</th><th className="num">Semanal pactado</th>{["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"].map((d) => <th key={d} className="num">{d.slice(0, 3)}</th>)}</tr></thead>
              <tbody>
                {grupos.grupos.map((g) => (
                  <tr key={g.nombre}>
                    <td>{g.nombre}</td>
                    <td className="num">{g.total_semanal ?? "—"}{reglas && g.total_semanal && g.total_semanal > reglas.vigentes.topeSemanalLegal ? <span className="txt-alerta" title="Supera el tope legal vigente; el cálculo usa el tope legal"> ⚠</span> : null}</td>
                    {["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"].map((d) => {
                      const j = grupos.jornadas.find((x) => x.grupo === g.nombre && x.dia === d);
                      return <td key={d} className="num" title={j?.hora_inicio ? `${j.hora_inicio}–${j.hora_fin}` : ""}>{j?.horas ?? "—"}</td>;
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      <div className="tarjeta">
        <h3>2. Reglas de cálculo</h3>
        {reglas && (
          <>
            <p className="sutil">Vigentes hoy ({reglas.fecha}):</p>
            <div className="reglas">
              {(Object.keys(ETIQUETAS) as Array<keyof Reglas>).map((k) => (
                <div key={k}><span>{ETIQUETAS[k]}</span><b>{String(reglas.vigentes[k]).replace("true", "Sí").replace("false", "No")}</b></div>
              ))}
            </div>
            <details>
              <summary>Cambios legales incluidos</summary>
              <ul>{reglas.legales.map((l) => <li key={l.desde + l.nombre}>{l.desde}: {l.nombre}</li>)}</ul>
            </details>
            <h4>Ajustes de la empresa</h4>
            <table>
              <thead><tr><th>Desde</th><th>Nombre</th><th>Cambios</th><th>Creado por</th><th></th></tr></thead>
              <tbody>
                {reglas.ajustes.map((a) => (
                  <tr key={a.id}><td>{a.desde}</td><td>{a.nombre}</td><td><code>{a.cambios}</code></td><td>{a.creado_por}</td>
                    <td><button className="boton peligro chico" onClick={() => api(`/reglas/${a.id}`, { metodo: "DELETE" }).then(refrescar).catch(fallo)}>Eliminar</button></td></tr>
                ))}
                {!reglas.ajustes.length && <tr><td colSpan={5} className="vacio">Sin ajustes; se aplica la ley vigente.</td></tr>}
              </tbody>
            </table>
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
              <button className="boton primario" onClick={crearAjuste}>Guardar ajuste</button>
            </div>
          </>
        )}
      </div>

      <div className="tarjeta">
        <h3>3. Festivos</h3>
        <label>Año <input type="number" value={anio} onChange={(e) => setAnio(Number(e.target.value))} style={{ width: 90 }} /></label>
        {festivos && (
          <div className="dos-col">
            <div>
              <h4>Oficiales de Colombia (automáticos)</h4>
              <ul className="compacta">{festivos.oficiales.map((f) => <li key={f.fecha}>{f.fecha} · {f.nombre}</li>)}</ul>
            </div>
            <div>
              <h4>Días adicionales de la empresa</h4>
              <ul className="compacta">
                {festivos.extra.map((f) => <li key={f.fecha}>{f.fecha} · {f.nombre} <button className="boton peligro chico" onClick={() => api(`/festivos/${f.fecha}`, { metodo: "DELETE" }).then(() => setAnio(anio)).then(() => api<Festivos>(`/festivos?anio=${anio}`).then(setFestivos)).catch(fallo)}>×</button></li>)}
              </ul>
              <div className="filtros">
                <input type="date" value={fest.fecha} onChange={(e) => setFest({ ...fest, fecha: e.target.value })} />
                <input value={fest.nombre} placeholder="Ej.: Miércoles Santo (jornada familiar)" onChange={(e) => setFest({ ...fest, nombre: e.target.value })} />
                <button className="boton" onClick={() => api("/festivos", { cuerpo: fest }).then(() => api<Festivos>(`/festivos?anio=${anio}`).then(setFestivos)).then(() => setFest({ fecha: "", nombre: "" })).catch(fallo)}>Agregar</button>
              </div>
            </div>
          </div>
        )}
      </div>

      <div className="tarjeta">
        <h3>4. Usuarios y permisos</h3>
        <p className="sutil"><b>Funcionario:</b> ve sus propios turnos y reporte (debe estar vinculado a su registro). <b>Supervisor:</b> carga turnos y ve todo. <b>Admin:</b> además configura.</p>
        <div className="tabla-scroll">
          <table>
            <thead><tr><th>Correo</th><th>Rol</th><th>Registro vinculado</th><th>Último acceso</th></tr></thead>
            <tbody>
              {usuarios.map((u) => (
                <tr key={u.email}>
                  <td>{u.email}</td>
                  <td>
                    <select value={u.rol} onChange={(e) => api(`/usuarios/${encodeURIComponent(u.email)}`, { metodo: "PUT", cuerpo: { rol: e.target.value } }).then(refrescar).catch(fallo)}>
                      <option value="funcionario">funcionario</option><option value="supervisor">supervisor</option><option value="admin">admin</option>
                    </select>
                  </td>
                  <td>
                    <input defaultValue={u.registro ?? ""} placeholder="Registro" style={{ width: 110 }}
                      onBlur={(e) => e.target.value !== (u.registro ?? "") && api(`/usuarios/${encodeURIComponent(u.email)}`, { metodo: "PUT", cuerpo: { registro: e.target.value || null } }).then(refrescar).catch(fallo)} />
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
          <button className="boton" onClick={() => api(`/usuarios/${encodeURIComponent(usr.email.trim().toLowerCase())}`, { metodo: "PUT", cuerpo: { rol: usr.rol, registro: usr.registro || null } }).then(() => { setUsr({ email: "", rol: "supervisor", registro: "" }); refrescar(); }).catch(fallo)}>Agregar o actualizar usuario</button>
        </div>
      </div>
    </section>
  );
}
