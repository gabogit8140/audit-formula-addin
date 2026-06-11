/** Regex that matches Excel cell references including cross-sheet references with quoted sheet names. */
export const CELL_REF_REGEX = /((?:'[^']+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]+\$?[0-9]+(:\$?[A-Za-z]+\$?[0-9]+)?(#)?/g;

export interface FormulaToken {
  type: "text" | "ref" | "name";
  value: string;
}

/**
 * Scans text tokens and splits them when they match a list of defined names.
 */
export const tokenizeDefinedNames = (
  initialTokens: FormulaToken[],
  definedNames: string[]
): FormulaToken[] => {
  if (definedNames.length === 0) {
    return initialTokens;
  }

  const finalTokens: FormulaToken[] = [];
  const sortedNames = [...definedNames].sort((a, b) => b.length - a.length);

  for (const token of initialTokens) {
    if (token.type !== "text") {
      finalTokens.push(token);
      continue;
    }

    const textVal = token.value;
    const escapedNames = sortedNames.map((name) => name.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'));
    const namesRegex = new RegExp(`\\b(${escapedNames.join("|")})\\b`, "gi");

    let textLastIndex = 0;
    namesRegex.lastIndex = 0;
    const textMatches = Array.from(textVal.matchAll(namesRegex));

    if (textMatches.length === 0) {
      finalTokens.push(token);
      continue;
    }

    for (const textMatch of textMatches) {
      if (textMatch.index! > textLastIndex) {
        finalTokens.push({ type: "text", value: textVal.substring(textLastIndex, textMatch.index) });
      }

      const matchedName = sortedNames.find((n) => n.toLowerCase() === textMatch[0].toLowerCase()) || textMatch[0];
      finalTokens.push({ type: "name", value: matchedName });
      textLastIndex = textMatch.index! + textMatch[0].length;
    }

    if (textLastIndex < textVal.length) {
      finalTokens.push({ type: "text", value: textVal.substring(textLastIndex) });
    }
  }

  return finalTokens;
};

/**
 * Tokenizes an Excel formula string into text, cell-reference, and defined name segments.
 * Returns an array of tokens with `type` and `value`.
 */
export const tokenizeFormula = (formula: string, definedNames: string[] = []): FormulaToken[] => {
  if (!formula || !formula.startsWith("=")) {
    return [{ type: "text", value: formula || "" }];
  }

  // 1. Initial tokenization for standard cell references
  const initialTokens: FormulaToken[] = [];
  let lastIndex = 0;
  const matches = Array.from(formula.matchAll(CELL_REF_REGEX));

  for (const match of matches) {
    if (match.index! > lastIndex) {
      initialTokens.push({ type: "text", value: formula.substring(lastIndex, match.index) });
    }
    initialTokens.push({ type: "ref", value: match[0] });
    lastIndex = match.index! + match[0].length;
  }

  if (lastIndex < formula.length) {
    initialTokens.push({ type: "text", value: formula.substring(lastIndex) });
  }

  // 2. Scan text tokens for defined names
  return tokenizeDefinedNames(initialTokens, definedNames);
};

export interface LambdaExplanation {
  parameters: string[];
  body: string;
  explanation: string;
}

/**
 * Parses an Excel LAMBDA formula (e.g. "=LAMBDA(x, y, x + y)")
 * and extracts its parameters and body.
 */
export const parseLambdaFormula = (formula: string): LambdaExplanation | null => {
  let clean = formula.trim();
  if (clean.startsWith("=")) {
    clean = clean.substring(1);
  }

  const lambdaMatch = clean.match(/^LAMBDA\s*\((.*)\)$/i);
  if (!lambdaMatch) {
    return null;
  }

  const content = lambdaMatch[1].trim();

  // Parse arguments handling nested parentheses / brackets / quotes
  const args: string[] = [];
  let currentArg = "";
  let parenLevel = 0;
  let bracketLevel = 0;
  let inQuotes = false;

  for (let i = 0; i < content.length; i++) {
    const char = content[i];
    if (char === '"') {
      inQuotes = !inQuotes;
      currentArg += char;
    } else if (inQuotes) {
      currentArg += char;
    } else if (char === "(") {
      parenLevel++;
      currentArg += char;
    } else if (char === ")") {
      parenLevel--;
      currentArg += char;
    } else if (char === "[") {
      bracketLevel++;
      currentArg += char;
    } else if (char === "]") {
      bracketLevel--;
      currentArg += char;
    } else if (char === "," && parenLevel === 0 && bracketLevel === 0) {
      args.push(currentArg.trim());
      currentArg = "";
    } else {
      currentArg += char;
    }
  }
  if (currentArg.trim()) {
    args.push(currentArg.trim());
  }

  if (args.length === 0) {
    return null;
  }

  const body = args[args.length - 1];
  const parameters = args.slice(0, -1);

  let explanation = "";
  if (parameters.length === 0) {
    explanation = `A custom function that returns: ${body}`;
  } else {
    explanation = `A custom function taking ${parameters.length} parameter${
      parameters.length > 1 ? "s" : ""
    } (${parameters.join(", ")}). It calculates: ${body}`;
  }

  return {
    parameters,
    body,
    explanation,
  };
};
