import js from "@eslint/js";
import tseslint from "typescript-eslint";
import reactHooks from "eslint-plugin-react-hooks";
import globals from "globals";
import guardianes from "./guardianes/reglas-eslint.mjs";

const efectosProhibidos = {
  name: "react",
  importNames: ["useEffect", "useLayoutEffect", "useInsertionEffect"],
  message: "Guardián: useEffect está prohibido. Use use() con Suspense para leer datos, useSyncExternalStore para suscripciones y manejadores de eventos para acciones.",
};

const frontera = (zona, prohibidas) => ({
  files: [`src/${zona}/**/*.{ts,tsx}`],
  rules: {
    "@typescript-eslint/no-restricted-imports": ["error", {
      paths: [efectosProhibidos],
      patterns: prohibidas.map((p) => ({ group: [`**/${p}`, `**/${p}/**`], allowTypeImports: zona === "client" && p === "worker", message: `Guardián de fronteras: el módulo ${zona} no puede importar código de ${p}.` })),
    }],
  },
});

export default tseslint.config(
  { ignores: ["node_modules", "dist", ".cloudflare", ".wrangler", "playwright-report", "test-results"] },
  js.configs.recommended,
  ...tseslint.configs.recommended,
  {
    files: ["**/*.{ts,tsx,mjs,js}"],
    languageOptions: { globals: { ...globals.browser, ...globals.node } },
    plugins: { "react-hooks": reactHooks, guardianes },
    rules: {
      ...reactHooks.configs.recommended.rules,
      "guardianes/sin-comentarios": "error",
      "no-empty": ["error", { allowEmptyCatch: false }],
      "no-restricted-syntax": ["error",
        { selector: "MemberExpression[object.name='React'][property.name=/^use(Layout|Insertion)?Effect$/]", message: "Guardián: useEffect está prohibido." },
        { selector: "CallExpression[callee.name='eval']", message: "Guardián: eval está prohibido." },
      ],
      "no-restricted-imports": ["error", { paths: [efectosProhibidos] }],
    },
  },
  frontera("lib", ["worker", "client"]),
  frontera("worker", ["client"]),
  frontera("client", ["worker"]),
);
