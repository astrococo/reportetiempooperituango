import { useEffect, useState } from "react";
import { api, type Usuario } from "../api";
import { Aviso, fh, finMes, inicioMes } from "../comunes";

interface FilaTurno { id: string; registro: string; nombre: string; grupo: string; inicio: string; fin: string; descontar_almuerzo: number; festivo_manual: number; actividad: string | null; creado_por: string }

export function PaginaTurnos({ usuario }: { usuario: Usuario }) {
  const [desde, setDesde] = useState(inicioMes());
  const [hasta, setHasta] = useState(finMes());
  const [registro, setRegistro] = useState("");
  const [turnos, setTurnos] = useState<FilaTurno[]>([]);
  const [error, setError] = useState<string | null>(null);

  const buscar = () => {
    const q = new URLSearchParams({ desde, hasta, ...(registro ? { registro } : {}) });
    api<FilaTurno[]>(`/turnos?${q}`).then((t) => { setTurnos(t); setError(null); }).catch((e) => setError(e.message));
  };
  useEffect(buscar, []);

  const borrar = async (t: FilaTurno) => {
    if (!window.confirm(`¿Eliminar el turno de ${t.nombre} (${fh(t.inicio)})?`)) return;
    await api(`/turnos/${t.id}`, { metodo: "DELETE" }).catch((e) => setError(e.message));
    buscar();
  };

  return (
    <section>
      <h1>Turnos registrados</h1>
      {usuario.rol === "funcionario" && !usuario.registro && <Aviso tipo="alerta">Su usuario aún no está vinculado a un registro de personal. Pida al administrador que lo vincule para ver sus turnos.</Aviso>}
      <div className="filtros">
        <label>Desde <input type="date" value={desde} onChange={(e) => setDesde(e.target.value)} /></label>
        <label>Hasta <input type="date" value={hasta} onChange={(e) => setHasta(e.target.value)} /></label>
        {usuario.rol !== "funcionario" && <label>Registro <input value={registro} onChange={(e) => setRegistro(e.target.value)} placeholder="Todos" /></label>}
        <button className="boton primario" onClick={buscar}>Buscar</button>
      </div>
      {error && <Aviso tipo="error">{error}</Aviso>}
      <p className="sutil">{turnos.length} turnos{turnos.length === 2000 ? " (se muestran los primeros 2.000)" : ""}</p>
      <div className="tabla-scroll alto">
        <table>
          <thead><tr><th>Registro</th><th>Nombre</th><th>Grupo</th><th>Inicio</th><th>Fin</th><th>Almuerzo</th><th>Festivo</th><th>Actividad</th>{usuario.rol !== "funcionario" && <th></th>}</tr></thead>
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
    </section>
  );
}
