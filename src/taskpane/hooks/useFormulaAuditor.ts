import { useState, useEffect } from "react";
import { tokenizeFormula, FormulaToken, parseLambdaFormula } from "../utils/formulaParser";
import { formatNumber } from "../utils/formatNumber";
import { navigateToRange, parseAndCleanExcelAddress, parseExcelAddress, isCellReference } from "../utils/excelUtils";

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

export interface FormulaAuditorState {
  allCells: CellContext[];
  currentCell: CellContext | null;
  formulaTokens: FormulaToken[];
  selectableTokens: FormulaToken[];
  activeIndex: number;
  activeToken: FormulaToken | null;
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
  setActiveToken: (token: FormulaToken) => void;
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
  const { sheetName, cleanRangeAddress } = parseAndCleanExcelAddress(fullAddress);
  if (sheetName) {
    return context.workbook.worksheets.getItem(sheetName).getRange(cleanRangeAddress);
  }
  return context.workbook.worksheets.getActiveWorksheet().getRange(cleanRangeAddress);
};

const flattenSelectable = (tokens: FormulaToken[]): FormulaToken[] => {
  const result: FormulaToken[] = [];
  const traverse = (tList: FormulaToken[]) => {
    for (const t of tList) {
      if (t.type === "ref" || t.type === "name" || t.type === "function") {
        result.push(t);
      }
      if (t.children) {
        traverse(t.children);
      }
    }
  };
  traverse(tokens);
  return result;
};

export const useFormulaAuditor = (): FormulaAuditorState => {
  const [allCells, setAllCells] = useState<CellContext[]>([]);
  const currentCell = allCells.length > 0 ? allCells[allCells.length - 1] : null;

  const [formulaTokens, setFormulaTokens] = useState<FormulaToken[]>([]);
  const [selectableTokens, setSelectableTokens] = useState<FormulaToken[]>([]);
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [activeTokenValue, setActiveTokenValue] = useState<string | null>(null);
  const [lambdaDetails, setLambdaDetails] = useState<LambdaDetails | null>(null);
  const [definedNames, setDefinedNames] = useState<string[]>([]);

  const parseFormula = (formula: string, nameList: string[] = definedNames) => {
    const tree = tokenizeFormula(formula, nameList);
    setFormulaTokens(tree);
    const flat = flattenSelectable(tree);
    setSelectableTokens(flat);
    setActiveIndex(flat.length > 0 ? 0 : -1);
  };

  useEffect(() => {
    const token = activeIndex >= 0 ? selectableTokens[activeIndex] : null;
    if (token) {
      evaluateToken(token);
    } else {
      setActiveTokenValue(null);
      setLambdaDetails(null);
    }
  }, [activeIndex, selectableTokens]);

  const evaluateToken = async (token: FormulaToken) => {
    try {
      // 1. Evaluate function expressions using temporary override on the audited cell
      if (token.type === "function") {
        setLambdaDetails(null);
        if (currentCell && !currentCell.address.startsWith("Name: ")) {
          await Excel.run(async (context) => {
            const range = getRangeWithoutActivation(context, currentCell.address);
            range.load("formulas");
            await context.sync();

            const originalFormula = range.formulas[0][0];
            try {
              range.formulas = [["=" + token.value]];
              range.load("values");
              await context.sync();

              const val = range.values[0][0];
              setActiveTokenValue(formatNumber(val));
            } catch (err) {
              const errorMsg = err instanceof Error ? err.message : String(err);
              setActiveTokenValue(`Error evaluating: ${errorMsg}`);
            } finally {
              range.formulas = [[originalFormula]];
              await context.sync();
            }
          });
        } else {
          setActiveTokenValue("Cannot evaluate in virtual context");
        }
        return;
      }

      const ref = token.value;
      await Excel.run(async (context) => {
        try {
          let isName = false;
          let namedItem: Excel.NamedItem | null = null;

          if (!isCellReference(ref)) {
            namedItem = context.workbook.names.getItemOrNullObject(ref);
            namedItem.load("formula, value, isNullObject");
            await context.sync();

            if (namedItem.isNullObject) {
              const activeSheet = context.workbook.worksheets.getActiveWorksheet();
              namedItem = activeSheet.names.getItemOrNullObject(ref);
              namedItem.load("formula, value, isNullObject");
              await context.sync();
            }

            if (!namedItem.isNullObject) {
              isName = true;
            }
          }

          if (isName && namedItem) {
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
                  // Highlight named range via Excel native selection only
                  const finalRange = await navigateToRange(context, range.address);
                  finalRange.select();
                  await context.sync();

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

          // Fallback to standard range navigation (selects the range natively in Excel)
          setLambdaDetails(null);
          const currentSheetName = currentCell ? parseExcelAddress(currentCell.address)?.sheetName : undefined;
          const range = await navigateToRange(context, ref, currentSheetName);
          range.select();
          range.load("address, values");
          await context.sync();

          const vals = range.values;
          if (vals.length === 1 && vals[0].length === 1) {
            setActiveTokenValue(formatNumber(vals[0][0]));
          } else {
            setActiveTokenValue(`[Spilled Array: ${vals.length} rows, ${vals[0].length} cols]`);
          }
          await context.sync();
        } catch (e) {
          const errorMsg = e instanceof Error ? e.message : String(e);
          setActiveTokenValue(`[Invalid Range: ${ref}] (${errorMsg})`);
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
      setLambdaDetails(null);
      await Excel.run(async (context) => {
        const nameList = await fetchDefinedNames(context);
        setDefinedNames(nameList);

        let isName = false;
        let namedItem: Excel.NamedItem | null = null;

        if (!isCellReference(ref)) {
          namedItem = context.workbook.names.getItemOrNullObject(ref);
          namedItem.load("formula, isNullObject");
          await context.sync();

          if (namedItem.isNullObject) {
            const activeSheet = context.workbook.worksheets.getActiveWorksheet();
            namedItem = activeSheet.names.getItemOrNullObject(ref);
            namedItem.load("formula, isNullObject");
            await context.sync();
          }

          if (!namedItem.isNullObject) {
            isName = true;
          }
        }

        if (isName && namedItem) {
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
        const currentSheetName = currentCell ? parseExcelAddress(currentCell.address)?.sheetName : undefined;
        const range = await navigateToRange(context, ref, currentSheetName);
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
    if (activeIndex > 0) {
      setActiveIndex(activeIndex - 1);
    }
  };

  const moveRight = () => {
    if (activeIndex < selectableTokens.length - 1) {
      setActiveIndex(activeIndex + 1);
    }
  };

  const canMoveLeft = activeIndex > 0;
  const canMoveRight = activeIndex >= 0 && activeIndex < selectableTokens.length - 1;

  const activeToken = activeIndex >= 0 ? selectableTokens[activeIndex] : null;

  return {
    allCells,
    currentCell,
    formulaTokens,
    selectableTokens,
    activeIndex,
    activeToken,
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
    setActiveToken: (token: FormulaToken) => {
      const idx = selectableTokens.indexOf(token);
      if (idx >= 0) {
        setActiveIndex(idx);
      }
    },
  };
};
