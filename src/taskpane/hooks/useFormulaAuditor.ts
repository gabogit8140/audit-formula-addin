import { useState, useEffect, useRef } from "react";
import { tokenizeFormula, FormulaToken, parseLambdaFormula } from "../utils/formulaParser";
import { formatNumber } from "../utils/formatNumber";
import { navigateToRange } from "../utils/excelUtils";

export interface CellContext {
  address: string;
  formula: string;
  value: any;
}

export interface LambdaDetails {
  name: string;
  formula: string;
  parameters: string[];
  body: string;
  explanation: string;
}

interface BorderFormat {
  style: string;
  color: string;
  weight: string;
}

interface SavedBorders {
  address: string;
  borders: {
    EdgeTop?: BorderFormat;
    EdgeBottom?: BorderFormat;
    EdgeLeft?: BorderFormat;
    EdgeRight?: BorderFormat;
  };
}

export interface FormulaAuditorState {
  allCells: CellContext[];
  currentCell: CellContext | null;
  formulaTokens: FormulaToken[];
  activeIndex: number;
  activeTokenValue: string | null;
  lambdaDetails: LambdaDetails | null;
  canMoveLeft: boolean;
  canMoveRight: boolean;
  auditActiveCell: () => Promise<void>;
  drillDown: (ref: string) => Promise<void>;
  drillUp: () => Promise<void>;
  jumpToIndex: (index: number) => Promise<void>;
  selectCurrentCell: () => Promise<void>;
  moveLeft: () => void;
  moveRight: () => void;
  setActiveIndex: (index: number) => void;
}

/**
 * Helper to fetch both workbook-scoped and active-sheet-scoped defined names from Excel.
 */
const fetchDefinedNames = async (context: Excel.RequestContext): Promise<string[]> => {
  const nameList: string[] = [];
  try {
    const workbookNames = context.workbook.names;
    workbookNames.load("items/name");

    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    const sheetNames = activeSheet.names;
    sheetNames.load("items/name");

    await context.sync();

    for (const item of workbookNames.items) {
      if (!nameList.includes(item.name)) {
        nameList.push(item.name);
      }
    }
    for (const item of sheetNames.items) {
      if (!nameList.includes(item.name)) {
        nameList.push(item.name);
      }
    }
  } catch (e) {
    console.error("Error fetching defined names:", e);
  }
  return nameList;
};

/**
 * Resolves a full Excel address without activating the worksheet (useful for background formatting).
 */
const getRangeWithoutActivation = (context: Excel.RequestContext, fullAddress: string): Excel.Range => {
  const hasHash = fullAddress.endsWith("#");
  const addressWithoutHash = hasHash ? fullAddress.slice(0, -1) : fullAddress;
  const match = addressWithoutHash.match(/^(?:'([^']+)'|([^!]+))!(.+)$/);
  if (match) {
    const sheetName = match[1] ?? match[2];
    const rangeAddress = match[3];
    return context.workbook.worksheets.getItem(sheetName).getRange(rangeAddress);
  }
  return context.workbook.worksheets.getActiveWorksheet().getRange(addressWithoutHash);
};

export const useFormulaAuditor = (): FormulaAuditorState => {
  const [allCells, setAllCells] = useState<CellContext[]>([]);
  const currentCell = allCells.length > 0 ? allCells[allCells.length - 1] : null;

  const [formulaTokens, setFormulaTokens] = useState<FormulaToken[]>([]);
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [activeTokenValue, setActiveTokenValue] = useState<string | null>(null);
  const [lambdaDetails, setLambdaDetails] = useState<LambdaDetails | null>(null);
  const [definedNames, setDefinedNames] = useState<string[]>([]);

  const activeHighlightRef = useRef<SavedBorders | null>(null);

  const clearActiveHighlight = async () => {
    const saved = activeHighlightRef.current;
    if (!saved) return;
    activeHighlightRef.current = null;
    try {
      await Excel.run(async (context) => {
        const range = getRangeWithoutActivation(context, saved.address);
        const edges: Excel.BorderIndex[] = [
          Excel.BorderIndex.edgeTop,
          Excel.BorderIndex.edgeBottom,
          Excel.BorderIndex.edgeLeft,
          Excel.BorderIndex.edgeRight
        ];
        edges.forEach((edge) => {
          const borderFormat = saved.borders[edge];
          if (borderFormat) {
            const border = range.format.borders.getItem(edge);
            border.style = borderFormat.style;
            border.color = borderFormat.color;
            border.weight = borderFormat.weight;
          }
        });
        await context.sync();
      });
    } catch (e) {
      console.error("Error clearing highlight for", saved.address, e);
    }
  };

  const parseFormula = (formula: string, nameList: string[] = definedNames) => {
    const tokens = tokenizeFormula(formula, nameList);
    setFormulaTokens(tokens);
    setActiveIndex(tokens.findIndex((t) => t.type === "ref" || t.type === "name"));
  };

  useEffect(() => {
    const token = activeIndex >= 0 ? formulaTokens[activeIndex] : null;
    if (token && (token.type === "ref" || token.type === "name")) {
      evaluateToken(token.value);
    } else {
      setActiveTokenValue(null);
      setLambdaDetails(null);
      clearActiveHighlight();
    }
  }, [activeIndex, formulaTokens]);

  useEffect(() => {
    return () => {
      // Revert highlight on unmount
      clearActiveHighlight();
    };
  }, []);

  const evaluateToken = async (ref: string) => {
    try {
      await clearActiveHighlight();
      await Excel.run(async (context) => {
        try {
          // Check if this ref is a defined name first (workbook or sheet scoped)
          let namedItem = context.workbook.names.getItemOrNullObject(ref);
          namedItem.load("formula, value, isNullObject");
          await context.sync();

          if (namedItem.isNullObject) {
            const activeSheet = context.workbook.worksheets.getActiveWorksheet();
            namedItem = activeSheet.names.getItemOrNullObject(ref);
            namedItem.load("formula, value, isNullObject");
            await context.sync();
          }

          if (!namedItem.isNullObject) {
            if (namedItem.formula.toLowerCase().includes("lambda")) {
              setActiveTokenValue(`[Lambda Function]`);
              const parsed = parseLambdaFormula(namedItem.formula);
              if (parsed) {
                setLambdaDetails({
                  name: ref,
                  formula: namedItem.formula,
                  parameters: parsed.parameters,
                  body: parsed.body,
                  explanation: parsed.explanation,
                });
              } else {
                setLambdaDetails(null);
              }
            } else {
              setLambdaDetails(null);
              try {
                const range = namedItem.getRangeOrNullObject();
                range.load("address, values");
                await context.sync();
                if (!range.isNullObject) {
                  // Highlight named range
                  const finalRange = await navigateToRange(context, range.address);
                  finalRange.select();

                  const edges: Excel.BorderIndex[] = [
                    Excel.BorderIndex.edgeTop,
                    Excel.BorderIndex.edgeBottom,
                    Excel.BorderIndex.edgeLeft,
                    Excel.BorderIndex.edgeRight
                  ];
                  for (const edge of edges) {
                    finalRange.format.borders.getItem(edge).load("style, color, weight");
                  }
                  await context.sync();

                  const saved: SavedBorders = {
                    address: finalRange.address,
                    borders: {}
                  };
                  edges.forEach((edge) => {
                    const border = finalRange.format.borders.getItem(edge);
                    saved.borders[edge] = {
                      style: border.style,
                      color: border.color,
                      weight: border.weight
                    };
                  });
                  activeHighlightRef.current = saved;

                  const rainbowColors = ["#FF3B30", "#34C759", "#007AFF", "#AF52DE"];
                  edges.forEach((edge, index) => {
                    const border = finalRange.format.borders.getItem(edge);
                    border.style = "Continuous";
                    border.color = rainbowColors[index];
                    border.weight = "Thick";
                  });

                  const vals = finalRange.values;
                  if (vals.length === 1 && vals[0].length === 1) {
                    setActiveTokenValue(formatNumber(vals[0][0]));
                  } else {
                    setActiveTokenValue(`[Spilled Array: ${vals.length} rows, ${vals[0].length} cols]`);
                  }
                  await context.sync();
                } else {
                  setActiveTokenValue(namedItem.value);
                }
              } catch (e) {
                setActiveTokenValue(namedItem.formula);
              }
            }
            return;
          }

          // Fallback to standard range navigation (which supports spilling #)
          setLambdaDetails(null);
          const range = await navigateToRange(context, ref);
          range.select();

          const edges: Excel.BorderIndex[] = [
            Excel.BorderIndex.edgeTop,
            Excel.BorderIndex.edgeBottom,
            Excel.BorderIndex.edgeLeft,
            Excel.BorderIndex.edgeRight
          ];
          for (const edge of edges) {
            range.format.borders.getItem(edge).load("style, color, weight");
          }
          range.load("values");
          await context.sync();

          const saved: SavedBorders = {
            address: range.address,
            borders: {}
          };
          edges.forEach((edge) => {
            const border = range.format.borders.getItem(edge);
            saved.borders[edge] = {
              style: border.style,
              color: border.color,
              weight: border.weight
            };
          });
          activeHighlightRef.current = saved;

          const rainbowColors = ["#FF3B30", "#34C759", "#007AFF", "#AF52DE"];
          edges.forEach((edge, index) => {
            const border = range.format.borders.getItem(edge);
            border.style = "Continuous";
            border.color = rainbowColors[index];
            border.weight = "Thick";
          });

          const vals = range.values;
          if (vals.length === 1 && vals[0].length === 1) {
            setActiveTokenValue(formatNumber(vals[0][0]));
          } else {
            setActiveTokenValue(`[Spilled Array: ${vals.length} rows, ${vals[0].length} cols]`);
          }
          await context.sync();
        } catch (e) {
          setActiveTokenValue(`[Invalid Range: ${ref}]`);
          setLambdaDetails(null);
        }
      });
    } catch (error) {
      setActiveTokenValue("Error evaluating");
      setLambdaDetails(null);
    }
  };

  const auditActiveCell = async () => {
    try {
      await clearActiveHighlight();
      setLambdaDetails(null);
      await Excel.run(async (context) => {
        const range = context.workbook.getActiveCell();
        range.load("address, formulas, values");

        const parentRange = range.getSpillParentOrNullObject();
        parentRange.load("address, formulas, values, isNullObject");

        const nameList = await fetchDefinedNames(context);
        setDefinedNames(nameList);

        await context.sync();

        let targetRange = range;
        if (!parentRange.isNullObject) {
          targetRange = parentRange;
        }

        const cellInfo: CellContext = {
          address: targetRange.address,
          formula: targetRange.formulas[0][0],
          value: targetRange.values[0][0],
        };
        setAllCells([cellInfo]);
        parseFormula(cellInfo.formula, nameList);
      });
    } catch (error) {
      console.error("auditActiveCell error:", error);
    }
  };

  const drillDown = async (ref: string) => {
    try {
      await clearActiveHighlight();
      setLambdaDetails(null);
      await Excel.run(async (context) => {
        const nameList = await fetchDefinedNames(context);
        setDefinedNames(nameList);

        // Check if ref is a defined name (workbook or worksheet scoped)
        let namedItem = context.workbook.names.getItemOrNullObject(ref);
        namedItem.load("formula, isNullObject");
        await context.sync();

        if (namedItem.isNullObject) {
          const activeSheet = context.workbook.worksheets.getActiveWorksheet();
          namedItem = activeSheet.names.getItemOrNullObject(ref);
          namedItem.load("formula, isNullObject");
          await context.sync();
        }

        if (!namedItem.isNullObject) {
          let isRange = false;
          let rangeAddress = "";
          try {
            const range = namedItem.getRangeOrNullObject();
            range.load("address, isNullObject");
            await context.sync();
            if (!range.isNullObject) {
              isRange = true;
              rangeAddress = range.address;
            }
          } catch (e) {
            // Not a range
          }

          if (isRange) {
            const range = await navigateToRange(context, rangeAddress);
            range.select();
            range.load("address, formulas, values");
            await context.sync();
            const cellInfo: CellContext = {
              address: range.address,
              formula: range.formulas[0][0],
              value: range.values[0][0],
            };
            setAllCells((prev) => [...prev, cellInfo]);
            parseFormula(cellInfo.formula, nameList);
          } else {
            // Virtual context for lambda / formula
            const cellInfo: CellContext = {
              address: `Name: ${ref}`,
              formula: namedItem.formula,
              value: `[Lambda Function]`,
            };
            setAllCells((prev) => [...prev, cellInfo]);
            parseFormula(cellInfo.formula, nameList);
          }
          return;
        }

        // Standard range navigation (which supports spilling #)
        const range = await navigateToRange(context, ref);
        range.select();
        range.load("address, formulas, values");
        await context.sync();

        const cellInfo: CellContext = {
          address: range.address,
          formula: range.formulas[0][0],
          value: range.values[0][0],
        };
        setAllCells((prev) => [...prev, cellInfo]);
        parseFormula(cellInfo.formula, nameList);
      });
    } catch (error) {
      console.error("drillDown error:", error);
    }
  };

  const jumpToIndex = async (index: number) => {
    const targetCell = allCells[index];
    if (!targetCell) return;
    try {
      await clearActiveHighlight();
      setLambdaDetails(null);
      await Excel.run(async (context) => {
        const nameList = await fetchDefinedNames(context);
        setDefinedNames(nameList);

        if (targetCell.address.startsWith("Name: ")) {
          // Virtual cell, no Excel selection
        } else {
          const range = await navigateToRange(context, targetCell.address);
          range.select();
          await context.sync();
        }
        setAllCells((prev) => prev.slice(0, index + 1));
        parseFormula(targetCell.formula, nameList);
      });
    } catch (error) {
      console.error("jumpToIndex error:", error);
    }
  };

  const drillUp = async () => {
    if (allCells.length <= 1) return;
    await jumpToIndex(allCells.length - 2);
  };

  const selectCurrentCell = async () => {
    if (!currentCell) return;
    if (currentCell.address.startsWith("Name: ")) return;
    try {
      await Excel.run(async (context) => {
        const range = await navigateToRange(context, currentCell.address);
        range.select();
        await context.sync();
      });
    } catch (error) {
      console.error("selectCurrentCell error:", error);
    }
  };

  const moveLeft = () => {
    let newIndex = activeIndex - 1;
    while (newIndex >= 0 && formulaTokens[newIndex].type !== "ref" && formulaTokens[newIndex].type !== "name") newIndex--;
    if (newIndex >= 0) setActiveIndex(newIndex);
  };

  const moveRight = () => {
    let newIndex = activeIndex + 1;
    while (newIndex < formulaTokens.length && formulaTokens[newIndex].type !== "ref" && formulaTokens[newIndex].type !== "name") newIndex++;
    if (newIndex < formulaTokens.length) setActiveIndex(newIndex);
  };

  const refIndices = formulaTokens
    .map((t, idx) => (t.type === "ref" || t.type === "name" ? idx : -1))
    .filter((idx) => idx !== -1);
  const canMoveLeft = activeIndex > (refIndices[0] ?? -1);
  const canMoveRight = activeIndex >= 0 && activeIndex < (refIndices[refIndices.length - 1] ?? -1);

  return {
    allCells,
    currentCell,
    formulaTokens,
    activeIndex,
    activeTokenValue,
    lambdaDetails,
    canMoveLeft,
    canMoveRight,
    auditActiveCell,
    drillDown,
    drillUp,
    jumpToIndex,
    selectCurrentCell,
    moveLeft,
    moveRight,
    setActiveIndex,
  };
};
