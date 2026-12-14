# Reglas para agentes y personas que modifican este repositorio

La app nueva vive en `web/`. La app Streamlit de la raíz es la versión anterior.

## Guardianes (bloquean la integración; no se negocian)

Se ejecutan en cada pull request (`.github/workflows/guardianes.yml`) y `main` solo acepta cambios con todos en verde. Localmente: `cd web && npm run verificar && npm run test:e2e`.

| Guardián | Qué bloquea | Dónde |
|---|---|---|
| Secretos | Llaves, tokens, contraseñas en texto plano, archivos `.env` versionados | `web/guardianes/revisar.mjs` |
| Sin comentarios | Cualquier comentario en `.ts`, `.tsx`, `.mjs`, `.css`, `.sql`, `.html` | `web/guardianes/reglas-eslint.mjs`, `revisar.mjs` |
| Sin useEffect | `useEffect`, `useLayoutEffect`, `useInsertionEffect` | `web/eslint.config.mjs` |
| Fronteras entre módulos | Importar entre `lib`, `worker` y `client` fuera de lo permitido | `web/eslint.config.mjs` |
| Tipos y compilación | Errores de TypeScript o de build | `npm run typecheck`, `npm run build` |
| Pruebas | Motor de cálculo, carga masiva e interfaz de punta a punta | `web/tests/`, `web/e2e/` |

## Ciclo de trabajo (feedback loop)

1. Ubique la funcionalidad en `web/FEATURE_MAP.md`.
2. Escriba o ajuste la prueba que demuestra el cambio o reproduce la falla.
3. Cambie el código.
4. Ejecute `npm run verificar` y `npm run test:e2e`; si algo falla, use el mensaje y repita hasta tener todo en verde.

## Convenciones

- Datos en la interfaz: `use(leer(clave))` dentro de `Protegido`; después de una mutación, `invalidar(prefijo)` y cambiar la `key`.
- Suscripciones del navegador: `useSyncExternalStore` (ver `src/client/navegacion.ts`).
- La intención se expresa con nombres claros y en `FEATURE_MAP.md`, no con comentarios.
- Normativa laboral: cada cambio de ley se agrega como versión con fecha en `src/lib/motor/reglas.ts`, con su prueba.
