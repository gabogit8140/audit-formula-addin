/** Regex that matches Excel cell references including cross-sheet references with quoted sheet names. */
export const CELL_REF_REGEX = /((?:'[^']+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]+\$?[0-9]+(:\$?[A-Za-z]+\$?[0-9]+)?(#)?/g;

export interface FormulaToken {
  type: "text" | "ref";
  value: string;
}

/**
 * Tokenizes an Excel formula string into text and cell-reference segments.
 * Returns an array of tokens with `type` and `value`.
 */
export const tokenizeFormula = (formula: string): FormulaToken[] => {
  if (!formula || !formula.startsWith("=")) {
    return [{ type: "text", value: formula || "" }];
  }

  const tokens: FormulaToken[] = [];
  let lastIndex = 0;
  const matches = Array.from(formula.matchAll(CELL_REF_REGEX));

  for (const match of matches) {
    if (match.index! > lastIndex) {
      tokens.push({ type: "text", value: formula.substring(lastIndex, match.index) });
    }
    tokens.push({ type: "ref", value: match[0] });
    lastIndex = match.index! + match[0].length;
  }

  if (lastIndex < formula.length) {
    tokens.push({ type: "text", value: formula.substring(lastIndex) });
  }

  return tokens;
};
