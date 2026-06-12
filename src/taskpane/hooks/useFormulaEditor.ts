import { useState, useEffect, useRef } from "react";
import { formatNumber } from "../utils/formatNumber";
import {
  fetchDefinedNames,
  getRangeWithoutActivation,
} from "../utils/excelUtils";
import { CellContext } from "./useFormulaAuditor";

export interface FormulaEditorState {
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

export const useFormulaEditor = (
  currentCell: CellContext | null,
  onValidateSuccess: (newFormula: string, newValue: any) => void
): FormulaEditorState => {
  const [isEditing, setIsEditing] = useState<boolean>(false);
  const [editedFormula, setEditedFormula] = useState<string>("");
  const [cursorPosition, setCursorPosition] = useState<{ start: number; end: number }>({ start: 0, end: 0 });
  const [previewValue, setPreviewValue] = useState<string | null>(null);
  const [previewStatus, setPreviewStatus] = useState<"idle" | "evaluating" | "success" | "error">("idle");
  const [previewError, setPreviewError] = useState<string | null>(null);

  const textareaRef = useRef<HTMLTextAreaElement>(null);

  const cursorRef = useRef(cursorPosition);
  useEffect(() => {
    cursorRef.current = cursorPosition;
  }, [cursorPosition]);

  const startEditing = () => {
    if (!currentCell) return;
    const formulaStr = String(currentCell.formula || "");
    setIsEditing(true);
    setEditedFormula(formulaStr);
    setPreviewValue(formatNumber(currentCell.value));
    setPreviewStatus("idle");
    setPreviewError(null);
    const initialPos = formulaStr.length;
    setCursorPosition({ start: initialPos, end: initialPos });
  };

  const cancelEditing = () => {
    setIsEditing(false);
  };

  const updateEditedFormula = (formula: string) => {
    setEditedFormula(formula);
  };

  const assessFormula = async (formulaText: string) => {
    if (!currentCell) return;
    if (currentCell.address.startsWith("Name: ")) {
      setPreviewStatus("success");
      setPreviewValue("[Lambda/Defined Name - Validation Required to Assess]");
      setPreviewError(null);
      return;
    }

    const formattedFormula = formulaText.startsWith("=") ? formulaText : "=" + formulaText;
    setPreviewStatus("evaluating");
    setPreviewError(null);

    try {
      await Excel.run(async (context) => {
        const fullRange = getRangeWithoutActivation(context, currentCell.address);
        const range = fullRange.getCell(0, 0);
        range.load("formulas");
        await context.sync();

        const originalFormula = range.formulas[0][0];
        try {
          range.formulas = [[formattedFormula]];
          range.load("values");
          await context.sync();

          const val = range.values[0][0];
          setPreviewValue(formatNumber(val));
          setPreviewStatus("success");
        } catch (err) {
          const errorMsg = err instanceof Error ? err.message : String(err);
          setPreviewError(errorMsg);
          setPreviewStatus("error");
        } finally {
          range.formulas = [[originalFormula]];
          await context.sync();
        }
      });
    } catch (error) {
      const errorMsg = error instanceof Error ? error.message : String(error);
      setPreviewError(errorMsg);
      setPreviewStatus("error");
    }
  };

  const validateChange = async () => {
    if (!currentCell) return;
    const formulaText = editedFormula;
    const formattedFormula = formulaText.startsWith("=") ? formulaText : "=" + formulaText;

    try {
      await Excel.run(async (context) => {
        if (currentCell.address.startsWith("Name: ")) {
          const refName = currentCell.address.substring(6);
          let namedItem = context.workbook.names.getItemOrNullObject(refName);
          namedItem.load("formula, isNullObject");
          await context.sync();

          if (namedItem.isNullObject) {
            const activeSheet = context.workbook.worksheets.getActiveWorksheet();
            namedItem = activeSheet.names.getItemOrNullObject(refName);
            namedItem.load("formula, isNullObject");
            await context.sync();
          }

          if (!namedItem.isNullObject) {
            namedItem.formula = formattedFormula;
            await context.sync();
            onValidateSuccess(formattedFormula, `[Lambda Function]`);
            setIsEditing(false);
          } else {
            throw new Error(`Could not find defined name: ${refName}`);
          }
          return;
        }

        const fullRange = getRangeWithoutActivation(context, currentCell.address);
        const range = fullRange.getCell(0, 0);
        range.formulas = [[formattedFormula]];
        range.load("formulas, values");
        await context.sync();

        onValidateSuccess(String(range.formulas[0][0] || ""), range.values[0][0]);
        setIsEditing(false);
      });
    } catch (error) {
      const errorMsg = error instanceof Error ? error.message : String(error);
      setPreviewError(errorMsg);
      setPreviewStatus("error");
      console.error("validateChange error:", error);
    }
  };

  // Debounced formula assessment
  useEffect(() => {
    if (!isEditing) {
      return () => {};
    }

    const formulaStr = String(editedFormula || "");
    if (!formulaStr.trim()) {
      setPreviewValue(null);
      setPreviewError("Formula is empty");
      setPreviewStatus("error");
      return () => {};
    }

    const timer = setTimeout(() => {
      assessFormula(formulaStr);
    }, 600);

    return () => clearTimeout(timer);
  }, [editedFormula, isEditing]);

  // Excel selection change listener to insert reference into edited formula
  useEffect(() => {
    if (!isEditing || !currentCell) {
      return () => {};
    }

    let eventResult: OfficeExtension.EventHandlerResult<Excel.SelectionChangedEventArgs>;

    const handleExcelSelectionChange = async () => {
      try {
        await Excel.run(async (context) => {
          const range = context.workbook.getSelectedRange();
          range.load("address");
          const worksheet = context.workbook.worksheets.getActiveWorksheet();
          worksheet.load("name");
          await context.sync();

          let insertedRef = "";
          if (range.address.includes("!")) {
            insertedRef = range.address;
          } else {
            const escapedSheet = worksheet.name.replace(/'/g, "''");
            insertedRef = `'${escapedSheet}'!${range.address}`;
          }

          setEditedFormula((prevFormula) => {
            const { start, end } = cursorRef.current;
            const before = prevFormula.substring(0, start);
            const after = prevFormula.substring(end);
            const newFormula = before + insertedRef + after;

            const newPos = start + insertedRef.length;
            setCursorPosition({ start: newPos, end: newPos });

            if (textareaRef.current) {
              textareaRef.current.focus();
              setTimeout(() => {
                if (textareaRef.current) {
                  textareaRef.current.setSelectionRange(newPos, newPos);
                }
              }, 0);
            }

            return newFormula;
          });
        });
      } catch (err) {
        console.error("Error handling Excel selection change:", err);
      }
    };

    const registerSelectionChange = async () => {
      try {
        await Excel.run(async (context) => {
          eventResult = context.workbook.onSelectionChanged.add(handleExcelSelectionChange);
          await context.sync();
        });
      } catch (err) {
        console.error("Error registering selection change listener:", err);
      }
    };

    registerSelectionChange();

    return () => {
      if (eventResult) {
        Excel.run(eventResult.context, async (context) => {
          eventResult.remove();
          await context.sync();
        }).catch((err) => console.error("Error removing Excel selection change listener:", err));
      }
    };
  }, [isEditing]);

  return {
    isEditing,
    editedFormula,
    cursorPosition,
    previewValue,
    previewStatus,
    previewError,
    textareaRef,
    startEditing,
    cancelEditing,
    updateEditedFormula,
    setCursorPosition,
    validateChange,
  };
};
