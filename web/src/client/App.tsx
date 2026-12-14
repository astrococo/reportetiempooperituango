import { useEffect, useState } from "react";
import { api, ErrorApi, type Usuario } from "./api";
import { PaginaCarga } from "./paginas/Carga";
import { PaginaConfiguracion } from "./paginas/Configuracion";
import { PaginaInicio } from "./paginas/Inicio";
import { PaginaReporte } from "./paginas/Reporte";
import { PaginaTurnos } from "./paginas/Turnos";

const PAGINAS = [
  { id: "inicio", titulo: "Inicio", rol: "funcionario" },
  { id: "carga", titulo: "Carga masiva", rol: "supervisor" },
  { id: "turnos", titulo: "Turnos", rol: "funcionario" },
  { id: "reporte", titulo: "Reporte", rol: "funcionario" },
  { id: "configuracion", titulo: "Configuración", rol: "admin" },
] as const;
type IdPagina = (typeof PAGINAS)[number]["id"];
const NIVEL = { funcionario: 0, supervisor: 1, admin: 2 } as const;

function paginaDeHash(): IdPagina {
  const h = location.hash.replace("#/", "") as IdPagina;
  return PAGINAS.some((p) => p.id === h) ? h : "inicio";
}

export function App() {
  const [usuario, setUsuario] = useState<Usuario | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [pagina, setPagina] = useState<IdPagina>(paginaDeHash());

  useEffect(() => {
    api<Usuario>("/yo").then(setUsuario).catch((e: ErrorApi) => setError(e.message));
    const f = () => setPagina(paginaDeHash());
    window.addEventListener("hashchange", f);
    return () => window.removeEventListener("hashchange", f);
  }, []);

  if (error) return <div className="centro"><div className="tarjeta"><h2>No fue posible ingresar</h2><p>{error}</p><a className="boton" href="/cdn-cgi/access/logout">Ingresar con otro correo</a></div></div>;
  if (!usuario) return <div className="centro">Cargando…</div>;

  const visibles = PAGINAS.filter((p) => NIVEL[usuario.rol] >= NIVEL[p.rol]);
  const actual = visibles.some((p) => p.id === pagina) ? pagina : "inicio";

  return (
    <div className="app">
      <header className="barra">
        <div className="marca">⏱ Reporte de Tiempo <span>Operaciones</span></div>
        <nav>
          {visibles.map((p) => (
            <a key={p.id} href={`#/${p.id}`} className={p.id === actual ? "activo" : ""}>{p.titulo}</a>
          ))}
        </nav>
        <div className="quien">
          <span title={usuario.email}>{usuario.email}</span>
          <span className={`rol rol-${usuario.rol}`}>{usuario.rol}</span>
          <a href="/cdn-cgi/access/logout" className="salir">Salir</a>
        </div>
      </header>
      <main>
        {actual === "inicio" && <PaginaInicio usuario={usuario} />}
        {actual === "carga" && <PaginaCarga />}
        {actual === "turnos" && <PaginaTurnos usuario={usuario} />}
        {actual === "reporte" && <PaginaReporte usuario={usuario} />}
        {actual === "configuracion" && <PaginaConfiguracion />}
      </main>
    </div>
  );
}
