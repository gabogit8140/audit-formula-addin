import * as React from "react";
import { Button, Text, makeStyles, Card, tokens } from "@fluentui/react-components";
import { SearchRegular } from "@fluentui/react-icons";
import { useFormulaAuditor } from "../hooks/useFormulaAuditor";
import { formatNumber } from "../utils/formatNumber";
import { DrillTree } from "./DrillTree";
import { FormulaDisplay } from "./FormulaDisplay";
import { ReferencePanel } from "./ReferencePanel";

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
});

const FormulaAuditor: React.FC = () => {
  const styles = useStyles();
  const {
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
  } = useFormulaAuditor();

  const activeToken = activeIndex >= 0 ? formulaTokens[activeIndex] : null;

  return (
    <div className={styles.container}>
      <Button icon={<SearchRegular />} appearance="primary" onClick={auditActiveCell}>
        Audit Active Cell
      </Button>

      <DrillTree allCells={allCells} onJumpToIndex={jumpToIndex} onDrillUp={drillUp} />

      {currentCell && (
        <Card className={styles.card}>
          <div className={styles.cardHeader}>
            <div>
              <strong>Cell: {currentCell.address}</strong>
              <Text size={200} style={{ display: "block", color: tokens.colorNeutralForeground3 }}>
                Value: {formatNumber(currentCell.value)}
              </Text>
            </div>
            <Button
              appearance="outline"
              size="small"
              onClick={selectCurrentCell}
              title="Select this cell in Excel"
            >
              ↩ Select the initial cell
            </Button>
          </div>

          <FormulaDisplay
            tokens={formulaTokens}
            activeIndex={activeIndex}
            onSelectToken={setActiveIndex}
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
      )}
    </div>
  );
};

export default FormulaAuditor;
