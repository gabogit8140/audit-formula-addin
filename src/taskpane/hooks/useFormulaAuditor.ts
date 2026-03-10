import { useState, useEffect } from "react";
import { tokenizeFormula, FormulaToken } from "../utils/formulaParser";
import { formatNumber } from "../utils/formatNumber";
import { navigateToRange } from "../utils/excelUtils";

export interface CellContext {
  address: string;
  formula: string;
  value: any;
}

export interface FormulaAuditorState {
  allCells: CellContext[];
  currentCell: CellContext | null;
  formulaTokens: FormulaToken[];
  activeIndex: number;
  activeTokenValue: string | null;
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

export const useFormulaAuditor = (): FormulaAuditorState => {
  // allCells[0] = root (first audited cell), allCells[last] = currently viewed cell
  const [allCells, setAllCells] = useState<CellContext[]>([]);
  const currentCell = allCells.length > 0 ? allCells[allCells.length - 1] : null;

  const [formulaTokens, setFormulaTokens] = useState<FormulaToken[]>([]);
  const [activeIndex, setActiveIndex] = useState<number>(-1);
  const [activeTokenValue, setActiveTokenValue] = useState<string | null>(null);

  const parseFormula = (formula: string) => {
    const tokens = tokenizeFormula(formula);
    setFormulaTokens(tokens);
    setActiveIndex(tokens.findIndex((t) => t.type === "ref"));
  };

  useEffect(() => {
    if (activeIndex >= 0 && formulaTokens[activeIndex]?.type === "ref") {
      evaluateToken(formulaTokens[activeIndex].value);
    } else {
      setActiveTokenValue(null);
    }
  }, [activeIndex, formulaTokens]);

  const evaluateToken = async (ref: string) => {
    try {
      await Excel.run(async (context) => {
        try {
          const range = await navigateToRange(context, ref);
          range.select();
          range.load("values");
          await context.sync();
          const vals = range.values;
          if (vals.length === 1 && vals[0].length === 1) {
            setActiveTokenValue(formatNumber(vals[0][0]));
          } else {
            setActiveTokenValue(`[Spilled Array: ${vals.length} rows, ${vals[0].length} cols]`);
          }
        } catch (e) {
          setActiveTokenValue(`[Invalid Range: ${ref}]`);
        }
      });
    } catch (error) {
      setActiveTokenValue("Error evaluating");
    }
  };

  const auditActiveCell = async () => {
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getActiveCell();
        range.load("address, formulas, values");
        await context.sync();
        const cellInfo: CellContext = {
          address: range.address,
          formula: range.formulas[0][0],
          value: range.values[0][0],
        };
        setAllCells([cellInfo]);
        parseFormula(cellInfo.formula);
      });
    } catch (error) {
      console.error("auditActiveCell error:", error);
    }
  };

  const drillDown = async (ref: string) => {
    try {
      await Excel.run(async (context) => {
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
        parseFormula(cellInfo.formula);
      });
    } catch (error) {
      console.error("drillDown error:", error);
    }
  };

  const jumpToIndex = async (index: number) => {
    const targetCell = allCells[index];
    if (!targetCell) return;
    try {
      await Excel.run(async (context) => {
        const range = await navigateToRange(context, targetCell.address);
        range.select();
        await context.sync();
      });
    } catch (error) {
      console.error("jumpToIndex error:", error);
    }
    setAllCells((prev) => prev.slice(0, index + 1));
    parseFormula(targetCell.formula);
  };

  const drillUp = async () => {
    if (allCells.length <= 1) return;
    await jumpToIndex(allCells.length - 2);
  };

  const selectCurrentCell = async () => {
    if (!currentCell) return;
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
    while (newIndex >= 0 && formulaTokens[newIndex].type !== "ref") newIndex--;
    if (newIndex >= 0) setActiveIndex(newIndex);
  };

  const moveRight = () => {
    let newIndex = activeIndex + 1;
    while (newIndex < formulaTokens.length && formulaTokens[newIndex].type !== "ref") newIndex++;
    if (newIndex < formulaTokens.length) setActiveIndex(newIndex);
  };

  const canMoveLeft = activeIndex > formulaTokens.findIndex((t) => t.type === "ref");
  const canMoveRight =
    activeIndex >= 0 && activeIndex < formulaTokens.map((t) => t.type).lastIndexOf("ref");

  return {
    allCells,
    currentCell,
    formulaTokens,
    activeIndex,
    activeTokenValue,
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
