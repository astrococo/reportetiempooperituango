import { use, useState, type FormEvent } from "react";
import { api, ErrorApi, type Usuario } from "../api";
import { Aviso, Encabezado, fh, finMes, hoyBogota, inicioMes, Protegido } from "../comunes";
import { invalidar, leer } from "../datos";

interface FilaTurno { id: string; registro: string; nombre: string; grupo: string; inicio: string; fin: string; descontar_almuerzo: number; festivo_manual: number; actividad: string | null; creado_por: string }

function Lista({ consulta, usuario, alCambiar }: { consulta: string; usuario: Usuario; alCambiar: () => void }) {
  const turnos = use(leer<FilaTurno[]>(`/turnos?${consulta}`));
  const [error, setError] = useState<string | null>(null);
  const borrar = async (t: FilaTurno) => {
    if (!window.confirm(`¿Eliminar el turno de ${t.nombre} (${fh(t.inicio)})?`)) return;
    try {
      await api(`/turnos/${t.id}`, { metodo: "DELETE" });
      invalidar("/turnos", "/reporte");
      alCambiar();
    } catch (e) {
      setError((e as Error).message);
    }
  };
  return (
    <>
      {error && <Aviso tipo="error">{error}</Aviso>}
      <p className="sutil">{turnos.length} turnos{turnos.length === 2000 ? " (se muestran los primeros 2.000)" : ""}</p>
      <div className="tabla alta">
        <table>
          <thead><tr><th>Registro</th><th>Nombre</th><th>Grupo</th><th>Inicio</th><th>Fin</th><th>Almuerzo</th><th>Festivo</th><th>Actividad</th>{usuario.rol !== "funcionario" && <th />}</tr></thead>
          <tbody>
            {turnos.map((t) => (
              <tr key={t.id}>
                <td>{t.registro}</td><td>{t.nombre}</td><td>{t.grupo}</td><td>{fh(t.inicio)}</td><td>{fh(t.fin)}</td>
                <td>{t.descontar_almuerzo ? "Sí" : "No"}</td><td>{t.festivo_manual ? "Sí" : ""}</td><td>{t.actividad}</td>
                {usuario.rol !== "funcionario" && <td>{(usuario.rol === "admin" || t.creado_por === usuario.email) && <button className="boton peligro chico" onClick={() => borrar(t)}>Eliminar</button>}</td>}
              </tr>
            ))}
            {!turnos.length && <tr><td colSpan={9} className="vacio">Sin turnos en el rango</td></tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}

interface Funcionario { registro: string; nombre: string; grupo: string | null; activo: number }

function ListaFuncionarios() {
  const personal = use(leer<Funcionario[]>("/funcionarios"));
  return (
    <datalist id="lista-funcionarios">
      {personal.filter((f) => f.activo !== 0).map((f) => <option key={f.registro} value={f.registro}>{f.nombre}{f.grupo ? ` · ${f.grupo}` : ""}</option>)}
    </datalist>
  );
}

const FORMULARIO_VACIO = { registro: "", fechaInicio: "", horaInicio: "", fechaFin: "", horaFin: "", descontarAlmuerzo: true, festivo: false, actividad: "", observacion: "" };

function RegistroIndividual({ alGuardar }: { alGuardar: () => void }) {
  const [datos, setDatos] = useState({ ...FORMULARIO_VACIO, fechaInicio: hoyBogota() });
  const [estado, setEstado] = useState<{ tipo: "ok" | "error" | "alerta"; texto: string } | null>(null);
  const [enviando, setEnviando] = useState(false);
  const campo = (clave: keyof typeof datos) => ({
    value: String(datos[clave]),
    onChange: (e: { target: { value: string } }) => setDatos({ ...datos, [clave]: e.target.value }),
  });
  const guardar = async (e: FormEvent) => {
    e.preventDefault();
    setEnviando(true);
    setEstado(null);
    try {
      const r = await api<{ turno: { registro: string; inicio: string; fin: string }; advertencias: string[] }>("/turnos", { cuerpo: datos });
      setEstado({ tipo: r.advertencias.length ? "alerta" : "ok", texto: `Turno registrado: ${r.turno.registro}, ${fh(r.turno.inicio)} a ${fh(r.turno.fin)}.${r.advertencias.length ? ` ${r.advertencias.join(". ")}.` : ""}` });
      setDatos({ ...FORMULARIO_VACIO, fechaInicio: datos.fechaInicio, registro: datos.registro });
      invalidar("/turnos", "/reporte");
      alGuardar();
    } catch (err) {
      const errores = err instanceof ErrorApi ? (err.datos as { errores?: string[] } | undefined)?.errores : undefined;
      setEstado({ tipo: "error", texto: errores?.length ? errores.join(". ") : (err as Error).message });
    } finally {
      setEnviando(false);
    }
  };
  return (
    <form className="tarjeta" onSubmit={guardar} aria-label="Registrar turno individual">
      <h3>Registrar un turno</h3>
      <p className="sutil">Para uno o pocos turnos. Se aplican las mismas validaciones que en la carga masiva. Si deja vacía la fecha fin y la hora fin es menor que la de inicio, se asume que termina al día siguiente.</p>
      <div className="filtros">
        <label>Registro <input required list="lista-funcionarios" {...campo("registro")} placeholder="Ej. 113363" /></label>
        <label>Fecha inicio <input required type="date" {...campo("fechaInicio")} /></label>
        <label>Hora inicio <input required type="time" {...campo("horaInicio")} /></label>
        <label>Fecha fin <input type="date" {...campo("fechaFin")} /></label>
        <label>Hora fin <input required type="time" {...campo("horaFin")} /></label>
      </div>
      <div className="filtros">
        <label>Actividad / Frente <input {...campo("actividad")} /></label>
        <label>Observación <input {...campo("observacion")} /></label>
        <label className="en-linea"><input type="checkbox" checked={datos.descontarAlmuerzo} onChange={(e) => setDatos({ ...datos, descontarAlmuerzo: e.target.checked })} /> Descontar almuerzo</label>
        <label className="en-linea"><input type="checkbox" checked={datos.festivo} onChange={(e) => setDatos({ ...datos, festivo: e.target.checked })} /> Tratar como festivo</label>
        <button className="boton primario" type="submit" disabled={enviando}>{enviando ? "Guardando…" : "Guardar turno"}</button>
      </div>
      {estado && <Aviso tipo={estado.tipo}>{estado.texto}</Aviso>}
      <Protegido><ListaFuncionarios /></Protegido>
    </form>
  );
}

export function PaginaTurnos({ usuario }: { usuario: Usuario }) {
  const [desde, setDesde] = useState(inicioMes());
  const [hasta, setHasta] = useState(finMes());
  const [registro, setRegistro] = useState("");
  const armar = () => new URLSearchParams({ desde, hasta, ...(registro ? { registro } : {}) }).toString();
  const [consulta, setConsulta] = useState(armar);
  const [version, setVersion] = useState(0);

  return (
    <section>
      <Encabezado titulo="Turnos registrados" detalle="Registre turnos uno a uno, o consulte y depure los cargados." />
      {usuario.rol !== "funcionario" && <RegistroIndividual alGuardar={() => setVersion(version + 1)} />}
      {usuario.rol === "funcionario" && !usuario.registro && <Aviso tipo="alerta">Su usuario aún no está vinculado a un registro de personal. Pida al administrador que lo vincule para ver sus turnos.</Aviso>}
      <div className="filtros">
        <label>Desde <input type="date" value={desde} onChange={(e) => setDesde(e.target.value)} /></label>
        <label>Hasta <input type="date" value={hasta} onChange={(e) => setHasta(e.target.value)} /></label>
        {usuario.rol !== "funcionario" && <label>Registro <input value={registro} onChange={(e) => setRegistro(e.target.value)} placeholder="Todos" /></label>}
        <button className="boton primario" onClick={() => { invalidar("/turnos"); setConsulta(armar()); setVersion(version + 1); }}>Buscar</button>
      </div>
      <Protegido claveReinicio={`${consulta}${version}`}>
        <Lista key={`${consulta}${version}`} consulta={consulta} usuario={usuario} alCambiar={() => setVersion(version + 1)} />
      </Protegido>
    </section>
  );
}
