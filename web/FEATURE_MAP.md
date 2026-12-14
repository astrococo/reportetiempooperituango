# Mapa funcional (Feature Map)

Dónde vive cada funcionalidad, para ubicar y reproducir una falla sin recorrer todo el árbol. Ruta base: `web/`.

| Funcionalidad | Interfaz | API (Worker) | Lógica de dominio | Pruebas |
|---|---|---|---|---|
| Clasificación de horas (8 tipos, nocturna, festivos, topes) | `src/client/paginas/Reporte.tsx` | `POST /api/reporte` → `src/worker/reporte.ts` | `src/lib/motor/clasificador.ts` | `tests/motor.test.ts`, `e2e/flujo.spec.ts` (clasifica las horas) |
| Reglas legales con vigencia (Ley 2101, Ley 2466) y ajustes de la empresa | `src/client/paginas/Configuracion.tsx` (Reglas de cálculo) | `GET/POST/DELETE /api/reglas` | `src/lib/motor/reglas.ts` | `tests/motor.test.ts` (reglas vigentes) |
| Festivos de Colombia y días adicionales | `Configuracion.tsx` (Festivos) | `GET/POST/DELETE /api/festivos` | `src/lib/motor/festivos.ts` | `tests/motor.test.ts` (festivos) |
| Carga masiva de turnos (plantilla, validación, cruces, deshacer) | `src/client/paginas/Carga.tsx`, `src/client/excel.ts` | `POST /api/turnos/validar`, `POST /api/turnos/cargar`, `GET/DELETE /api/cargas` | `src/lib/carga.ts` | `tests/carga.test.ts`, `e2e/flujo.spec.ts` (rechaza filas, carga un lote) |
| Registro individual de turnos (formulario, mismas validaciones que la carga) | `src/client/paginas/Turnos.tsx` (`RegistroIndividual`) | `POST /api/turnos` | `src/lib/carga.ts` (`normalizarFila`) | `e2e/flujo.spec.ts` (registra un turno individual) |
| Consulta y borrado de turnos | `src/client/paginas/Turnos.tsx` | `GET /api/turnos`, `DELETE /api/turnos/:id` | — | — |
| Resumen del mes e indicadores | `src/client/paginas/Inicio.tsx` | `POST /api/reporte` | `src/worker/reporte.ts` | — |
| Exportación a Excel | `src/client/excel.ts` (`exportarReporte`) | — | — | `e2e/flujo.spec.ts` (descarga) |
| Maestros: personal, grupos y jornadas | `Configuracion.tsx` (Personal), `excel.ts` (`leerMaestros`) | `POST /api/maestros/importar`, `GET /api/grupos`, `GET/PUT /api/funcionarios` | — | `e2e/flujo.spec.ts` (importa el Excel base) |
| Usuarios, roles y auditoría | `Configuracion.tsx` (Usuarios) | `GET/PUT /api/usuarios`, `GET /api/auditoria` | — | — |
| Ingreso (Cloudflare Access, dominio @epm.com.co) | `src/client/App.tsx` (`ErrorIngreso`) | middleware en `src/worker/index.ts`, `src/worker/auth.ts` | — | — |
| Esquema y migraciones de base de datos | — | `src/worker/migraciones.ts` | `migrations/*.sql` | — |
| Estilo visual EPM y temas | `src/client/estilos.css`, `src/client/navegacion.ts`, `public/tema-inicial.js`, `public/marca/` | — | — | `e2e/flujo.spec.ts` (tema) |
| Lectura de datos en la interfaz (sin useEffect) | `src/client/datos.ts` (`leer`, `invalidar`) + `Protegido` en `src/client/comunes.tsx` | — | — | — |

## Fronteras entre módulos (las aplica `npm run lint`)

- `src/lib/**` no importa nada de `worker` ni de `client`.
- `src/worker/**` no importa nada de `client`.
- `src/client/**` solo importa tipos de `worker` (`import type`).

## Reproducir una falla

1. Ubique la funcionalidad en la tabla.
2. `npm run dev` (ingresa como `admin.prueba@epm.com.co`) y abra la ruta de interfaz indicada.
3. Escriba primero la prueba que falla en `tests/` (lógica) o `e2e/` (interfaz) y luego corrija.
