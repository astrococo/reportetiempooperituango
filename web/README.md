# Reporte de Tiempo EPM — nueva app web

Nueva versión de la app de reporte de tiempo: React + Cloudflare Workers + base de datos D1, con ingreso por correo @epm.com.co (Cloudflare Access). La app Streamlit original sigue en la raíz del repositorio.

## Funciones

- **Roles:** funcionario (ve sus turnos y su reporte), supervisor (carga turnos y ve todo), administrador (además configura).
- **Carga masiva:** plantilla Excel descargable, validación fila por fila (registros inexistentes, fechas/horas inválidas, turnos cruzados con el archivo o con lo ya cargado), historial de cargas y opción de deshacer.
- **Reporte:** por funcionario, grupo, turno, dominicales/festivos y alertas, con exportación a Excel. Inicio de la nocturna seleccionable (6, 7, 9 p. m. u otra hora).
- **Configuración:** importación del Excel base actual (Personal, JornadaSemanal, JornadaDiaria, JornadaHoraria), ajustes de reglas con vigencia, festivos adicionales, usuarios y permisos. Toda acción queda en auditoría.

## Desarrollo local

```bash
npm install
npm run dev      # http://localhost:5173 — simula el ingreso como admin.prueba@epm.com.co (cambie con DEV_EMAIL)
npm test         # pruebas del motor y de la carga
npm run typecheck
```

Las migraciones de `migrations/` se aplican solas al primer uso.

## Despliegue

`npm run deploy` (requiere `cf auth login`). Después: crear la aplicación de Cloudflare Access con código de un solo uso, restringida a `@epm.com.co`, y completar `ACCESS_TEAM_DOMAIN`, `ACCESS_AUD` y `ADMIN_EMAILS` en `cloudflare.config.ts`.

## Motor de cálculo

`src/lib/motor/` clasifica turnos en 8 tipos de hora:

| Código | Tipo |
|---|---|
| HOD / HON | Ordinaria diurna / nocturna |
| HFD / HFN | Dominical o festiva diurna / nocturna |
| HED / HEN | Extra diurna / nocturna |
| HEFD / HEFN | Extra dominical o festiva diurna / nocturna |

Reglas configurables con vigencia por fecha (`reglas.ts`):

- Inicio de la nocturna: 21:00 (Ley 1846/2017) → 19:00 desde 25-dic-2025 (Ley 2466/2025). Se puede forzar 18:00 u otra hora.
- Tope semanal: 47 → 46 → 44 → 42 h (Ley 2101/2021). Se usa el menor entre este y el pactado del grupo.
- Domingo/festivo: 8 h festivas base y el resto extra festiva; jornada completa con ≥ 4 h (Convención SINPRO‑EPM 2025‑2028, cl. 6ª).
- Alertas: más de 2 h extra al día o 12 h a la semana, turnos inválidos, solapados o de más de 24 h.
- Festivos de Colombia calculados automáticamente (Ley Emiliani + Pascua).
- Funcionarios excluidos de extras (directivos niveles 0–6): las extras se reportan como no reconocidas.


## Estilo visual

Mismo sistema visual de Turbinas Ituango: logo EPM, fondo de la presa, tipografías Source Sans 3 y Nunito, paleta verde EPM y tres temas (oscuro, claro y gris de operación) que se recuerdan por usuario.

## Guardianes

Ver `../AGENTS.md` y `FEATURE_MAP.md`. Verificación completa: `npm run verificar && npm run test:e2e`.
