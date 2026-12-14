import { useEffect, useState } from "react";
import type { FilaCruda, ResultadoFila } from "../../lib/carga";
import { api, ErrorApi } from "../api";
import { Aviso, fh } from "../comunes";
import { descargarPlantilla, leerTurnos } from "../excel";

interface Carga { id: string; archivo: string | null; filas: number; creado_por: string; creado_en: string }

export function PaginaCarga() {
  const [archivo, setArchivo] = useState<File | null>(null);
  const [filas, setFilas] = useState<FilaCruda[]>([]);
  const [validacion, setValidacion] = useState<ResultadoFila[] | null>(null);
  const [mensaje, setMensaje] = useState<{ tipo: "ok" | "error" | "info"; texto: string } | null>(null);
  const [ocupado, setOcupado] = useState(false);
  const [cargas, setCargas] = useState<Carga[]>([]);
  const [soloErrores, setSoloErrores] = useState(false);

  const refrescarCargas = () => api<Carga[]>("/cargas").then(setCargas).catch(() => {});
  useEffect(() => void refrescarCargas(), []);

  async function alSeleccionar(f: File | undefined) {
    setValidacion(null);
    setMensaje(null);
    if (!f) return;
    setArchivo(f);
    setOcupado(true);
    try {
      const { filas, faltantes } = await leerTurnos(f);
      if (faltantes.length) {
        setMensaje({ tipo: "error", texto: `Faltan columnas: ${faltantes.join(", ")}. Use la plantilla.` });
        return;
      }
      if (!filas.length) {
        setMensaje({ tipo: "error", texto: "El archivo no tiene filas con datos." });
        return;
      }
      setFilas(filas);
      setValidacion(await api<ResultadoFila[]>("/turnos/validar", { cuerpo: { filas } }));
    } catch (e) {
      setMensaje({ tipo: "error", texto: (e as Error).message });
    } finally {
      setOcupado(false);
    }
  }

  async function cargar() {
    setOcupado(true);
    try {
      const r = await api<{ filas: number }>("/turnos/cargar", { cuerpo: { filas, archivo: archivo?.name } });
      setMensaje({ tipo: "ok", texto: `Se cargaron ${r.filas} turnos.` });
      setValidacion(null);
      setFilas([]);
      setArchivo(null);
      refrescarCargas();
    } catch (e) {
      const err = e as ErrorApi;
      const d = err.datos as { filas?: ResultadoFila[] } | undefined;
      if (d?.filas) setValidacion(d.filas);
      setMensaje({ tipo: "error", texto: err.message });
    } finally {
      setOcupado(false);
    }
  }

  async function deshacer(c: Carga) {
    if (!window.confirm(`¿Eliminar los ${c.filas} turnos de la carga "${c.archivo ?? c.id}"?`)) return;
    await api(`/cargas/${c.id}`, { metodo: "DELETE" });
    refrescarCargas();
  }

  const errores = validacion?.filter((v) => v.errores.length).length ?? 0;
  const advert = validacion?.filter((v) => v.advertencias.length).length ?? 0;
  const mostrar = (validacion ?? []).filter((v) => !soloErrores || v.errores.length);

  return (
    <section>
      <h1>Carga masiva de turnos</h1>
      <div className="tarjeta pasos">
        <div><b>1.</b> Descargue la plantilla y diligencie una fila por turno. <button className="boton" onClick={descargarPlantilla}>⬇ Descargar plantilla Excel</button></div>
        <div><b>2.</b> Suba el archivo; la app valida cada fila antes de guardar.
          <input type="file" accept=".xlsx" disabled={ocupado} onChange={(e) => alSeleccionar(e.target.files?.[0])} />
        </div>
        <div><b>3.</b> Si no hay errores, confirme la carga.</div>
      </div>

      {ocupado && <Aviso>Procesando…</Aviso>}
      {mensaje && <Aviso tipo={mensaje.tipo}>{mensaje.texto}</Aviso>}

      {validacion && (
        <div className="tarjeta">
          <div className="fila-acciones">
            <span><b>{validacion.length}</b> filas · <span className="txt-error">{errores} con errores</span> · <span className="txt-alerta">{advert} con advertencias</span></span>
            <label><input type="checkbox" checked={soloErrores} onChange={(e) => setSoloErrores(e.target.checked)} /> Ver solo errores</label>
            <button className="boton primario" disabled={ocupado || errores > 0} onClick={cargar}>
              {errores > 0 ? "Corrija los errores en el Excel y vuelva a subirlo" : `Cargar ${validacion.length} turnos`}
            </button>
          </div>
          <div className="tabla-scroll alto">
            <table>
              <thead><tr><th>Fila</th><th>Registro</th><th>Inicio</th><th>Fin</th><th>Almuerzo</th><th>Festivo</th><th>Observaciones</th></tr></thead>
              <tbody>
                {mostrar.map((v) => (
                  <tr key={v.fila} className={v.errores.length ? "fila-error" : v.advertencias.length ? "fila-alerta" : ""}>
                    <td>{v.fila}</td>
                    <td>{v.datos?.registro ?? String(filas[v.fila - 2]?.registro ?? "")}</td>
                    <td>{v.datos ? fh(v.datos.inicio) : ""}</td>
                    <td>{v.datos ? fh(v.datos.fin) : ""}</td>
                    <td>{v.datos ? (v.datos.descontarAlmuerzo ? "Sí" : "No") : ""}</td>
                    <td>{v.datos?.festivoManual ? "Sí" : ""}</td>
                    <td>{[...v.errores, ...v.advertencias].join(" · ")}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      <h2>Historial de cargas</h2>
      <div className="tabla-scroll">
        <table>
          <thead><tr><th>Fecha</th><th>Archivo</th><th className="num">Turnos</th><th>Cargado por</th><th></th></tr></thead>
          <tbody>
            {cargas.map((c) => (
              <tr key={c.id}>
                <td>{c.creado_en}</td><td>{c.archivo}</td><td className="num">{c.filas}</td><td>{c.creado_por}</td>
                <td><button className="boton peligro chico" onClick={() => deshacer(c)}>Deshacer</button></td>
              </tr>
            ))}
            {!cargas.length && <tr><td colSpan={5} className="vacio">Aún no hay cargas</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}
