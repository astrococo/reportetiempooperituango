const sinComentarios = {
  meta: {
    type: "problem",
    fixable: "code",
    messages: { prohibido: "Guardián: los comentarios están prohibidos en el código fuente. Exprese la intención con nombres claros o documente en FEATURE_MAP.md." },
    schema: [],
  },
  create(context) {
    const fuente = context.sourceCode;
    return {
      Program() {
        for (const c of fuente.getAllComments()) {
          context.report({
            loc: c.loc,
            messageId: "prohibido",
            fix(fixer) {
              const texto = fuente.text;
              let ini = c.range[0];
              let fin = c.range[1];
              const iniLinea = texto.lastIndexOf("\n", ini - 1) + 1;
              let finLinea = texto.indexOf("\n", fin);
              if (finLinea === -1) finLinea = texto.length;
              const antes = texto.slice(iniLinea, ini);
              const despues = texto.slice(fin, finLinea);
              if (!antes.trim() && !despues.trim()) {
                ini = iniLinea;
                fin = Math.min(texto.length, finLinea + 1);
              } else {
                while (ini > iniLinea && /[ \t]/.test(texto[ini - 1])) ini--;
              }
              return fixer.removeRange([ini, fin]);
            },
          });
        }
      },
    };
  },
};

export default { rules: { "sin-comentarios": sinComentarios } };
