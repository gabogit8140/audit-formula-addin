import * as React from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { ArrowLeftRegular, ArrowRightRegular, ArrowDownRegular } from "@fluentui/react-icons";
import { FormulaToken } from "../utils/formulaParser";

const useStyles = makeStyles({
  valueDisplay: {
    marginTop: "8px",
    padding: "8px",
    backgroundColor: tokens.colorBrandBackground2,
    borderRadius: "4px",
    borderLeft: `4px solid ${tokens.colorBrandBackground}`,
  },
  navigationRow: {
    display: "flex",
    gap: "8px",
    alignItems: "center",
    marginTop: "8px",
  },
});

interface ReferencePanelProps {
  activeToken: FormulaToken | null;
  activeTokenValue: string | null;
  canMoveLeft: boolean;
  canMoveRight: boolean;
  onMoveLeft: () => void;
  onMoveRight: () => void;
  onDrillDown: (ref: string) => void;
}

export const ReferencePanel: React.FC<ReferencePanelProps> = ({
  activeToken,
  activeTokenValue,
  canMoveLeft,
  canMoveRight,
  onMoveLeft,
  onMoveRight,
  onDrillDown,
}) => {
  const styles = useStyles();

  if (!activeToken) return null;

  return (
    <div className={styles.valueDisplay}>
      <strong>Selected Reference: {activeToken.value}</strong>
      <br />
      <Text>Value: {activeTokenValue || "Loading..."}</Text>

      <div className={styles.navigationRow}>
        <Button icon={<ArrowLeftRegular />} disabled={!canMoveLeft} onClick={onMoveLeft} size="small">
          Left
        </Button>
        <Button icon={<ArrowRightRegular />} disabled={!canMoveRight} onClick={onMoveRight} size="small">
          Right
        </Button>
        <Button
          icon={<ArrowDownRegular />}
          appearance="primary"
          onClick={() => onDrillDown(activeToken.value)}
          size="small"
        >
          Drill Down
        </Button>
      </div>
    </div>
  );
};
