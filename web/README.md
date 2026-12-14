# Reporte de Tiempo EPM — nueva app web

Nueva versión de la app de reporte de tiempo (Next.js + Supabase). La app Streamlit original sigue en la raíz del repositorio.

## Paso 1 (este directorio hoy): motor de cálculo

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

```bash
npm install
npm test        # pruebas del motor
npm run typecheck
```
