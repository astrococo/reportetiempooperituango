import { use } from "react";
import type { Usuario } from "./api";
import { IconoApp, Protegido } from "./comunes";
import { leer } from "./datos";
import { cambiarTema, TEMAS, useRuta, useTema, type Tema } from "./navegacion";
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
const NIVEL = { funcionario: 0, supervisor: 1, admin: 2 } as const;

function Marca() {
  return (
    <a href="#/inicio" className="marca">
      <img src="/marca/logo-epm.png" alt="EPM" className="logo-epm" />
      <span className="sep" aria-hidden="true" />
      <IconoApp />
      <div style={{ minWidth: 0 }}>
        <h1>Reporte de Tiempo</h1>
        <div className="sub">Horas ordinarias, extras, nocturnas y festivas · Operaciones Ituango</div>
      </div>
    </a>
  );
}

function SelectorTema() {
  const tema = useTema();
  return (
    <select className="selector-tema" aria-label="Tema de la app" value={tema} onChange={(e) => cambiarTema(e.target.value as Tema)}>
      {TEMAS.map((t) => <option key={t.id} value={t.id}>{t.nombre}</option>)}
    </select>
  );
}

function Contenido() {
  const usuario = use(leer<Usuario>("/yo"));
  const ruta = useRuta();
  const visibles = PAGINAS.filter((p) => NIVEL[usuario.rol] >= NIVEL[p.rol]);
  const actual = visibles.find((p) => p.id === ruta)?.id ?? "inicio";

  return (
    <>
      <header className="top">
        <div className="top-int">
          <div className="fila-top">
            <Marca />
            <div className="acciones">
              <span className="est est-correo" title={usuario.email}><span className="punto" />{usuario.email}</span>
              <span className={`rol rol-${usuario.rol}`}>{usuario.rol}</span>
              <SelectorTema />
              <a href="/cdn-cgi/access/logout" className="boton chico fantasma">Salir</a>
            </div>
          </div>
          <nav className="grupos" role="tablist" aria-label="Secciones">
            {visibles.map((p) => (
              <a key={p.id} href={`#/${p.id}`} role="tab" aria-selected={p.id === actual} className={p.id === actual ? "on" : ""}>{p.titulo}</a>
            ))}
          </nav>
        </div>
      </header>
      <main>
        <Protegido claveReinicio={actual}>
          {actual === "inicio" && <PaginaInicio usuario={usuario} />}
          {actual === "carga" && <PaginaCarga />}
          {actual === "turnos" && <PaginaTurnos usuario={usuario} />}
          {actual === "reporte" && <PaginaReporte usuario={usuario} />}
          {actual === "configuracion" && <PaginaConfiguracion />}
        </Protegido>
      </main>
    </>
  );
}

function ErrorIngreso() {
  return (
    <div className="ingreso-error">
      <div className="tarjeta">
        <img src="/marca/logo-epm.png" alt="EPM" className="logo-epm" />
        <h2>No fue posible ingresar</h2>
        <p className="sutil">Ingrese con su correo de la organización (@epm.com.co).</p>
        <a className="boton primario" href="/cdn-cgi/access/logout">Ingresar con otro correo</a>
      </div>
    </div>
  );
}

export function App() {
  return (
    <div className="raiz">
      <div className="fondo" aria-hidden="true" />
      <Protegido>
        <ConIngreso />
      </Protegido>
    </div>
  );
}

function ConIngreso() {
  const estado = use(leer("/yo#estado", () => leer<Usuario>("/yo").then(() => "ok" as const, () => "error" as const)));
  return estado === "ok" ? <Contenido /> : <ErrorIngreso />;
}
