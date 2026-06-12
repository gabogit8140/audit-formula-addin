import { useState, useEffect } from "react";
import { tokenizeFormula, FormulaToken, parseLambdaFormula } from "../utils/formulaParser";
import { formatNumber } from "../utils/formatNumber";
import { navigateToRange, parseAndCleanExcelAddress, parseExcelAddress, isCellReference, fetchDefinedNames, getRangeWithoutActivation, getCellsInRange } from "../utils/excelUtils";
import { useFormulaEditor } from "./useFormulaEditor";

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

  activeTarget: CellContext | null;
  rangeCells: string[];
  selectTargetCell: (address: string) => Promise<void>;

  // Editing functionality
  isEditing: boolean;
  editedFormula: string;
  cursorPosition: { start: number; end: number };
  previewValue: string | null;
  previewStatus: "idle" | "evaluating" | "success" | "error";
  previewError: string | null;
  textareaRef: React.RefObject<HTMLTextAreaElement>;
  startEditing: () => void;
  cancelEditing: () => void;
  updateEditedFormula: (formula: string) => void;
  setCursorPosition: (pos: { start: number; end: number }) => void;
  validateChange: () => Promise<void>;
}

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
  const [activeTarget, setActiveTarget] = useState<CellContext | null>(null);
  const [rangeCells, setRangeCells] = useState<string[]>([]);

  const currentCell = allCells.length > 0 ? allCells[allCells.length - 1] : null;
  const effectiveCell = activeTarget || currentCell;

  const [formulaTokens, setFormulaTokens] = useState<FormulaToken[]>([]);
  const [selectableTokens, setSelectableTokens] = useState<FormulaToken[]>([]);
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [activeTokenValue, setActiveTokenValue] = useState<string | null>(null);
  const [lambdaDetails, setLambdaDetails] = useState<LambdaDetails | null>(null);
  const [definedNames, setDefinedNames] = useState<string[]>([]);

  // Editing functionality delegated to a modular hook
  const onValidateSuccess = async (newFormula: string, newValue: any) => {
    if (!currentCell) return;

    if (currentCell.address.startsWith("Name: ")) {
      const newCellInfo: CellContext = {
        address: currentCell.address,
        formula: newFormula,
        value: newValue,
      };
      setAllCells((prev) => {
        const updated = [...prev];
        updated[updated.length - 1] = newCellInfo;
        return updated;
      });
      setActiveTarget(null);
      return;
    }

    try {
      await Excel.run(async (context) => {
        const fullRange = getRangeWithoutActivation(context, currentCell.address);
        fullRange.load("formulas, values");
        await context.sync();

        const newCellInfo: CellContext = {
          address: currentCell.address,
          formula: String(fullRange.formulas[0][0] || ""),
          value: fullRange.values[0][0],
        };

        setAllCells((prev) => {
          const updated = [...prev];
          updated[updated.length - 1] = newCellInfo;
          return updated;
        });

        if (activeTarget) {
          const targetRange = getRangeWithoutActivation(context, activeTarget.address);
          targetRange.load("formulas, values");
          await context.sync();

          const updatedTarget: CellContext = {
            address: activeTarget.address,
            formula: String(targetRange.formulas[0][0] || ""),
            value: targetRange.values[0][0],
          };
          setActiveTarget(updatedTarget);
        }
      });
    } catch (e) {
      console.error("onValidateSuccess error:", e);
    }
  };

  const editor = useFormulaEditor(effectiveCell, onValidateSuccess);

  const parseFormula = (formula: string, nameList: string[] = definedNames) => {
    const tree = tokenizeFormula(formula, nameList);
    setFormulaTokens(tree);
    const flat = flattenSelectable(tree);
    setSelectableTokens(flat);
    setActiveIndex(flat.length > 0 ? 0 : -1);
  };

  useEffect(() => {
    if (effectiveCell) {
      parseFormula(effectiveCell.formula, definedNames);
    } else {
      setFormulaTokens([]);
      setSelectableTokens([]);
      setActiveIndex(-1);
    }
  }, [effectiveCell?.address, effectiveCell?.formula, definedNames]);

  useEffect(() => {
    if (currentCell) {
      setRangeCells(getCellsInRange(currentCell.address));
    } else {
      setRangeCells([]);
    }
  }, [currentCell?.address]);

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
        if (effectiveCell && !effectiveCell.address.startsWith("Name: ")) {
          await Excel.run(async (context) => {
            const fullRange = getRangeWithoutActivation(context, effectiveCell.address);
            const range = fullRange.getCell(0, 0);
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
          const currentSheetName = effectiveCell ? parseExcelAddress(effectiveCell.address)?.sheetName : undefined;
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
          formula: String(targetRange.formulas[0][0] || ""),
          value: targetRange.values[0][0],
        };

        const targetInfo: CellContext = {
          address: range.address,
          formula: String(range.formulas[0][0] || ""),
          value: range.values[0][0],
        };

        setAllCells([cellInfo]);
        setActiveTarget(targetInfo);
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
            const parentRange = range.getSpillParentOrNullObject();
            parentRange.load("address, formulas, values, isNullObject");

            // Get top left cell of range
            const topLeft = range.getCell(0, 0);
            topLeft.load("address, formulas, values");
            range.load("address, formulas, values");
            await context.sync();

            let targetRange = range;
            if (!parentRange.isNullObject) {
              targetRange = parentRange;
            }

            const cellInfo: CellContext = {
              address: targetRange.address,
              formula: String(targetRange.formulas[0][0] || ""),
              value: targetRange.values[0][0],
            };
            const targetInfo: CellContext = {
              address: topLeft.address,
              formula: String(topLeft.formulas[0][0] || ""),
              value: topLeft.values[0][0],
            };
            setAllCells((prev) => [...prev, cellInfo]);
            setActiveTarget(targetInfo);
          } else {
            // Virtual context for lambda / formula
            const cellInfo: CellContext = {
              address: `Name: ${ref}`,
              formula: namedItem.formula,
              value: `[Lambda Function]`,
            };
            setAllCells((prev) => [...prev, cellInfo]);
            setActiveTarget(null);
          }
          return;
        }

        // Standard range navigation (which supports spilling #)
        const currentSheetName = effectiveCell ? parseExcelAddress(effectiveCell.address)?.sheetName : undefined;
        const range = await navigateToRange(context, ref, currentSheetName);
        range.select();

        const parentRange = range.getSpillParentOrNullObject();
        parentRange.load("address, formulas, values, isNullObject");

        const topLeft = range.getCell(0, 0);
        topLeft.load("address, formulas, values");
        range.load("address, formulas, values");
        await context.sync();

        let targetRange = range;
        if (!parentRange.isNullObject) {
          targetRange = parentRange;
        }

        const cellInfo: CellContext = {
          address: targetRange.address,
          formula: String(targetRange.formulas[0][0] || ""),
          value: targetRange.values[0][0],
        };
        const targetInfo: CellContext = {
          address: topLeft.address,
          formula: String(topLeft.formulas[0][0] || ""),
          value: topLeft.values[0][0],
        };
        setAllCells((prev) => [...prev, cellInfo]);
        setActiveTarget(targetInfo);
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
          setActiveTarget(null);
        } else {
          const range = await navigateToRange(context, targetCell.address);
          range.select();

          const topLeft = range.getCell(0, 0);
          topLeft.load("address, formulas, values");
          await context.sync();

          setActiveTarget({
            address: topLeft.address,
            formula: String(topLeft.formulas[0][0] || ""),
            value: topLeft.values[0][0],
          });
        }
        setAllCells((prev) => prev.slice(0, index + 1));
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
    if (!effectiveCell) return;
    if (effectiveCell.address.startsWith("Name: ")) return;
    try {
      await Excel.run(async (context) => {
        const range = await navigateToRange(context, effectiveCell.address);
        range.select();
        await context.sync();
      });
    } catch (error) {
      console.error("selectCurrentCell error:", error);
    }
  };

  const selectTargetCell = async (address: string) => {
    try {
      await Excel.run(async (context) => {
        const range = await navigateToRange(context, address);
        range.select();

        range.load("address, formulas, values");
        await context.sync();

        setActiveTarget({
          address: range.address,
          formula: String(range.formulas[0][0] || ""),
          value: range.values[0][0],
        });
      });
    } catch (error) {
      console.error("selectTargetCell error:", error);
    }
  };

  // Excel selection change listener to update activeTarget (when not editing)
  useEffect(() => {
    if (editor.isEditing || !currentCell || currentCell.address.startsWith("Name: ")) {
      return () => {};
    }

    let eventResult: OfficeExtension.EventHandlerResult<Excel.SelectionChangedEventArgs>;

    const handleSelectionChange = async () => {
      try {
        await Excel.run(async (context) => {
          const selectedRange = context.workbook.getSelectedRange();
          const currentCellRange = getRangeWithoutActivation(context, currentCell.address);

          const intersection = selectedRange.getIntersectionOrNullObject(currentCellRange);
          intersection.load("address, isNullObject");
          await context.sync();

          if (!intersection.isNullObject) {
            const targetCell = intersection.getCell(0, 0);
            targetCell.load("address, formulas, values");
            await context.sync();

            setActiveTarget({
              address: targetCell.address,
              formula: String(targetCell.formulas[0][0] || ""),
              value: targetCell.values[0][0],
            });
          }
        });
      } catch (err) {
        console.error("Error handling auditing selection change:", err);
      }
    };

    const registerListener = async () => {
      try {
        await Excel.run(async (context) => {
          eventResult = context.workbook.onSelectionChanged.add(handleSelectionChange);
          await context.sync();
        });
      } catch (err) {
        console.error("Error registering selection listener:", err);
      }
    };

    registerListener();

    return () => {
      if (eventResult) {
        Excel.run(eventResult.context, async (context) => {
          eventResult.remove();
          await context.sync();
        }).catch((err) => console.error("Error removing selection listener:", err));
      }
    };
  }, [editor.isEditing, currentCell?.address]);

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
    activeTarget,
    rangeCells,
    selectTargetCell,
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
    ...editor,
  };
};
