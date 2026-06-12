/** Regex that matches Excel cell references including cross-sheet references with quoted sheet names. */
export const CELL_REF_REGEX = /((?:'[^']+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]+\$?[0-9]+(:\$?[A-Za-z]+\$?[0-9]+)?(#)?/g;

export interface FormulaToken {
  type: "text" | "ref" | "name" | "function";
  value: string;
  children?: FormulaToken[];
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
 * Helper to find the matching closing parenthesis of a function call.
 */
const findMatchingClosingParen = (text: string, startIndex: number): number => {
  let parenLevel = 0;
  let inQuotes = false;

  for (let idx = startIndex; idx < text.length; idx++) {
    const char = text[idx];
    if (char === '"') {
      inQuotes = !inQuotes;
    } else if (!inQuotes) {
      if (char === '(') {
        parenLevel++;
      } else if (char === ')') {
        if (parenLevel === 0) {
          return idx;
        }
        parenLevel--;
      }
    }
  }
  return -1;
};

/**
 * Tokenizes a segment of text (not containing function calls) for cell references and defined names.
 */
const tokenizeSimpleSegment = (text: string, definedNames: string[]): FormulaToken[] => {
  if (!text) return [];

  const initialTokens: FormulaToken[] = [];
  let lastIndex = 0;
  const matches = Array.from(text.matchAll(CELL_REF_REGEX));

  for (const match of matches) {
    if (match.index! > lastIndex) {
      initialTokens.push({ type: "text", value: text.substring(lastIndex, match.index) });
    }
    initialTokens.push({ type: "ref", value: match[0] });
    lastIndex = match.index! + match[0].length;
  }

  if (lastIndex < text.length) {
    initialTokens.push({ type: "text", value: text.substring(lastIndex) });
  }

  return tokenizeDefinedNames(initialTokens, definedNames);
};

/**
 * Recursively parses a formula expression to build a hierarchical token tree.
 */
const parseExpression = (text: string, definedNames: string[]): FormulaToken[] => {
  const tokens: FormulaToken[] = [];
  let i = 0;

  while (i < text.length) {
    // 1. Check if a function starts at i
    const funcMatch = text.substring(i).match(/^([A-Za-z0-9_.]+)\s*\(/);
    if (funcMatch) {
      const openParenIndex = i + funcMatch[0].length - 1; // index of "("
      const closingParenIndex = findMatchingClosingParen(text, openParenIndex + 1);

      if (closingParenIndex !== -1) {
        const fullFuncString = text.substring(i, closingParenIndex + 1);
        const funcBody = text.substring(openParenIndex + 1, closingParenIndex);

        // Parse children recursively: function name + body + closing paren
        const children: FormulaToken[] = [
          { type: "text", value: text.substring(i, openParenIndex + 1) }, // e.g. "SUM("
          ...parseExpression(funcBody, definedNames),
          { type: "text", value: ")" }
        ];

        tokens.push({
          type: "function",
          value: fullFuncString,
          children
        });

        i = closingParenIndex + 1;
        continue;
      }
    }

    // 2. Consume characters until next function call or end of string
    let j = i;
    while (j < text.length) {
      const nextFuncMatch = text.substring(j).match(/^([A-Za-z0-9_.]+)\s*\(/);
      if (nextFuncMatch && j > i) {
        break; // found next function start
      }
      j++;
    }

    const textSegment = text.substring(i, j);
    tokens.push(...tokenizeSimpleSegment(textSegment, definedNames));
    i = j;
  }

  return tokens;
};

/**
 * Tokenizes an Excel formula string into a hierarchical token tree.
 * Supports nesting of function calls (like SUM) inside standard formulas.
 */
export const tokenizeFormula = (formula: string, definedNames: string[] = []): FormulaToken[] => {
  if (!formula || !formula.startsWith("=")) {
    return [{ type: "text", value: formula || "" }];
  }

  const expr = formula.substring(1); // remove leading "="
  return [
    { type: "text", value: "=" },
    ...parseExpression(expr, definedNames)
  ];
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
