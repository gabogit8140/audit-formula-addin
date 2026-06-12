import * as React from "react";
import { Button, Text, makeStyles, Card, tokens, Field, Textarea, Dropdown, Option } from "@fluentui/react-components";
import { SearchRegular, EditRegular, CheckmarkRegular, DismissRegular } from "@fluentui/react-icons";
import { useFormulaAuditor } from "../hooks/useFormulaAuditor";
import { formatNumber } from "../utils/formatNumber";
import { DrillTree } from "./DrillTree";
import { FormulaDisplay } from "./FormulaDisplay";
import { ReferencePanel } from "./ReferencePanel";
import { parseAndCleanExcelAddress } from "../utils/excelUtils";

const useStyles = makeStyles({
  container: {
    padding: "16px",
    display: "flex",
    flexDirection: "column",
    gap: "12px",
  },
  card: {
    padding: "12px",
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow2,
    borderRadius: "8px",
  },
  cardHeader: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: "8px",
  },
  textarea: {
    fontFamily: "monospace",
    fontSize: "14px",
    width: "100%",
  },
  previewBox: {
    padding: "8px 12px",
    borderRadius: "4px",
    marginTop: "4px",
    fontSize: "13px",
  },
  previewIdle: {
    backgroundColor: tokens.colorNeutralBackground2,
    borderLeft: `4px solid ${tokens.colorNeutralStroke2}`,
  },
  previewEvaluating: {
    backgroundColor: tokens.colorNeutralBackground2,
    borderLeft: `4px solid ${tokens.colorBrandBackground}`,
    color: tokens.colorNeutralForeground4,
    fontStyle: "italic",
  },
  previewSuccess: {
    backgroundColor: tokens.colorBrandBackground2,
    borderLeft: `4px solid ${tokens.colorBrandBackground}`,
    fontWeight: "semibold",
  },
  previewError: {
    backgroundColor: tokens.colorPaletteRedBackground2,
    borderLeft: `4px solid ${tokens.colorPaletteRedBorderActive}`,
    color: tokens.colorPaletteRedForeground2,
    fontFamily: "monospace",
    fontSize: "12px",
    whiteSpace: "pre-wrap",
    wordBreak: "break-all",
  },
  buttonRow: {
    display: "flex",
    gap: "8px",
    marginTop: "8px",
    justifyContent: "flex-end",
  },
  tipText: {
    fontSize: "11px",
    color: tokens.colorNeutralForeground3,
    fontStyle: "italic",
    marginTop: "4px",
    display: "block",
  },
  editHeaderActions: {
    display: "flex",
    gap: "6px",
    alignItems: "center",
  },
});

const FormulaAuditor: React.FC = () => {
  const styles = useStyles();
  const {
    allCells,
    currentCell,
    activeTarget,
    rangeCells,
    selectTargetCell,
    formulaTokens,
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
    setActiveToken,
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
  } = useFormulaAuditor();

  return (
    <div className={styles.container}>
      <Button icon={<SearchRegular />} appearance="primary" onClick={auditActiveCell}>
        Audit Active Cell
      </Button>

      <DrillTree allCells={allCells} onJumpToIndex={jumpToIndex} onDrillUp={drillUp} />

      {currentCell && isEditing ? (
        <Card className={styles.card}>
          <div className={styles.cardHeader}>
            <div>
              <strong>Editing Cell: {activeTarget ? activeTarget.address : currentCell.address}</strong>
              <span className={styles.tipText}>
                💡 Select cells/ranges in the Excel sheet to insert them into your formula.
              </span>
            </div>
          </div>

          <Field label="Formula Editor">
            <Textarea
              ref={textareaRef}
              className={styles.textarea}
              rows={4}
              value={String(editedFormula || "")}
              onChange={(e) => updateEditedFormula(e.target.value)}
              onKeyUp={(e) => {
                const target = e.currentTarget;
                setCursorPosition({ start: target.selectionStart, end: target.selectionEnd });
              }}
              onMouseUp={(e) => {
                const target = e.currentTarget;
                setCursorPosition({ start: target.selectionStart, end: target.selectionEnd });
              }}
              onBlur={(e) => {
                const target = e.currentTarget;
                setCursorPosition({ start: target.selectionStart, end: target.selectionEnd });
              }}
            />
          </Field>

          <div>
            <strong>Assessed Result:</strong>
            {previewStatus === "idle" && (
              <div className={`${styles.previewBox} ${styles.previewIdle}`}>
                No changes evaluated yet.
              </div>
            )}
            {previewStatus === "evaluating" && (
              <div className={`${styles.previewBox} ${styles.previewEvaluating}`}>
                Evaluating in sheet...
              </div>
            )}
            {previewStatus === "success" && (
              <div className={`${styles.previewBox} ${styles.previewSuccess}`}>
                {previewValue}
              </div>
            )}
            {previewStatus === "error" && (
              <div className={`${styles.previewBox} ${styles.previewError}`}>
                {previewError}
              </div>
            )}
          </div>

          <div className={styles.buttonRow}>
            <Button
              appearance="outline"
              icon={<DismissRegular />}
              onClick={cancelEditing}
            >
              Cancel
            </Button>
            <Button
              appearance="primary"
              icon={<CheckmarkRegular />}
              disabled={previewStatus === "evaluating" || !String(editedFormula || "").trim()}
              onClick={validateChange}
            >
              Validate Change
            </Button>
          </div>
        </Card>
      ) : (
        currentCell && (
          <Card className={styles.card}>
            <div className={styles.cardHeader}>
              <div>
                <strong>Cell: {currentCell.address}</strong>
                {activeTarget && activeTarget.address !== currentCell.address && (
                  <span style={{ display: "block", fontSize: "12px", color: tokens.colorBrandForeground1, fontWeight: "bold", marginTop: "2px" }}>
                    Focusing cell: {parseAndCleanExcelAddress(activeTarget.address).cleanRangeAddress}
                  </span>
                )}
                <Text size={200} style={{ display: "block", color: tokens.colorNeutralForeground3, marginTop: "2px" }}>
                  Value: {formatNumber(activeTarget ? activeTarget.value : currentCell.value)}
                </Text>
              </div>
              <div className={styles.editHeaderActions}>
                <Button
                  appearance="outline"
                  size="small"
                  onClick={selectCurrentCell}
                  title="Select this cell in Excel"
                >
                  ↩ Select Cell
                </Button>
                <Button
                  appearance="primary"
                  size="small"
                  icon={<EditRegular />}
                  onClick={startEditing}
                  title="Edit this formula directly"
                >
                  Edit
                </Button>
              </div>
            </div>

            {/* Target Cell Selector for Multi-Cell Range */}
            {rangeCells.length > 1 && (
              <div style={{ padding: "8px 0", borderTop: `1px solid ${tokens.colorNeutralStroke3}`, borderBottom: `1px solid ${tokens.colorNeutralStroke3}`, display: "flex", flexDirection: "column", gap: "6px" }}>
                {rangeCells.length <= 6 ? (
                  <div style={{ display: "flex", flexWrap: "wrap", gap: "6px", alignItems: "center" }}>
                    <span style={{ fontSize: "11px", fontWeight: "semibold", color: tokens.colorNeutralForeground2 }}>Target:</span>
                    {rangeCells.map((cellAddr) => {
                      const isSelected = activeTarget ? activeTarget.address === cellAddr : cellAddr === rangeCells[0];
                      return (
                        <Button
                          key={cellAddr}
                          size="small"
                          appearance={isSelected ? "primary" : "outline"}
                          onClick={() => selectTargetCell(cellAddr)}
                          style={{ height: "24px", padding: "0 8px", fontSize: "11px" }}
                        >
                          {parseAndCleanExcelAddress(cellAddr).cleanRangeAddress}
                        </Button>
                      );
                    })}
                  </div>
                ) : (
                  <div style={{ display: "flex", gap: "8px", alignItems: "center" }}>
                    <span style={{ fontSize: "11px", fontWeight: "semibold", color: tokens.colorNeutralForeground2 }}>Target Cell:</span>
                    <Dropdown
                      size="small"
                      value={activeTarget ? parseAndCleanExcelAddress(activeTarget.address).cleanRangeAddress : parseAndCleanExcelAddress(rangeCells[0]).cleanRangeAddress}
                      selectedOptions={[activeTarget ? activeTarget.address : rangeCells[0]]}
                      onOptionSelect={(_ev, data) => {
                        if (data.optionValue) {
                          selectTargetCell(data.optionValue);
                        }
                      }}
                      style={{ minWidth: "100px" }}
                    >
                      {rangeCells.map((cellAddr) => (
                        <Option key={cellAddr} value={cellAddr}>
                          {parseAndCleanExcelAddress(cellAddr).cleanRangeAddress}
                        </Option>
                      ))}
                    </Dropdown>
                  </div>
                )}
              </div>
            )}

            <FormulaDisplay
              tokens={formulaTokens}
              activeToken={activeToken}
              onSelectToken={setActiveToken}
              onDrillDown={drillDown}
            />

            <ReferencePanel
              activeToken={activeToken}
              activeTokenValue={activeTokenValue}
              lambdaDetails={lambdaDetails}
              canMoveLeft={canMoveLeft}
              canMoveRight={canMoveRight}
              onMoveLeft={moveLeft}
              onMoveRight={moveRight}
              onDrillDown={drillDown}
            />
          </Card>
        )
      )}
    </div>
  );
};

export default FormulaAuditor;
