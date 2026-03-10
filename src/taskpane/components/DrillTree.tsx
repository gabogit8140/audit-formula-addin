import * as React from "react";
import { makeStyles, tokens } from "@fluentui/react-components";
import { Button } from "@fluentui/react-components";
import { ArrowUpRegular } from "@fluentui/react-icons";
import { CellContext } from "../hooks/useFormulaAuditor";

const useStyles = makeStyles({
  treeContainer: {
    display: "flex",
    flexDirection: "column",
    margin: "0 0 12px 0",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: "8px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    gap: "0",
  },
  treeNode: {
    display: "flex",
    flexDirection: "row",
    alignItems: "stretch",
    position: "relative",
  },
  treeLine: {
    width: "20px",
    flexShrink: 0,
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
  },
  treeConnector: {
    width: "2px",
    flexGrow: 1,
    backgroundColor: tokens.colorNeutralStroke1,
  },
  treeDot: {
    width: "8px",
    height: "8px",
    borderRadius: "50%",
    backgroundColor: tokens.colorBrandBackground,
    flexShrink: 0,
    margin: "6px 0 0 0",
  },
  treeCurrentDot: {
    width: "10px",
    height: "10px",
    borderRadius: "50%",
    backgroundColor: tokens.colorBrandBackgroundSelected,
    flexShrink: 0,
    boxShadow: `0 0 0 3px ${tokens.colorBrandBackground2}`,
    margin: "6px 0 0 0",
  },
  treeLabel: {
    flex: 1,
    padding: "4px 8px 12px 8px",
    cursor: "pointer",
    color: tokens.colorBrandForeground1,
    fontSize: "13px",
    fontWeight: "600",
    fontFamily: "monospace",
    textDecoration: "underline",
    "&:hover": {
      color: tokens.colorBrandForeground2,
    },
  },
  treeCurrentLabel: {
    flex: 1,
    padding: "4px 8px",
    color: tokens.colorNeutralForegroundInverted,
    fontSize: "13px",
    fontWeight: "700",
    fontFamily: "monospace",
    backgroundColor: tokens.colorBrandBackgroundSelected,
    borderRadius: "6px",
    margin: "0 0 4px 0",
  },
  treeActions: {
    display: "flex",
    gap: "8px",
    marginTop: "8px",
    paddingLeft: "28px",
  },
});

interface DrillTreeProps {
  allCells: CellContext[];
  onJumpToIndex: (index: number) => void;
  onDrillUp: () => void;
}

export const DrillTree: React.FC<DrillTreeProps> = ({ allCells, onJumpToIndex, onDrillUp }) => {
  const styles = useStyles();
  const currentCell = allCells[allCells.length - 1];

  if (allCells.length <= 1) return null;

  return (
    <div className={styles.treeContainer}>
      <div className={styles.treeActions}>
        <Button icon={<ArrowUpRegular />} appearance="subtle" size="small" onClick={onDrillUp}>
          Drill Up
        </Button>
      </div>

      {allCells.slice(0, -1).map((cell, i) => (
        <div key={i} className={styles.treeNode}>
          <div className={styles.treeLine}>
            <div className={styles.treeDot} style={{ marginLeft: `${i * 12}px` }} />
            <div className={styles.treeConnector} />
          </div>
          <span
            className={styles.treeLabel}
            title={cell.formula}
            onClick={() => onJumpToIndex(i)}
            style={{ paddingLeft: `${i * 12 + 8}px` }}
          >
            {cell.address}
          </span>
        </div>
      ))}

      {/* Current (active) node */}
      <div className={styles.treeNode}>
        <div className={styles.treeLine}>
          <div
            className={styles.treeCurrentDot}
            style={{ marginLeft: `${(allCells.length - 1) * 12}px` }}
          />
        </div>
        <span
          className={styles.treeCurrentLabel}
          style={{ marginLeft: `${(allCells.length - 1) * 12}px` }}
        >
          {currentCell?.address}
        </span>
      </div>
    </div>
  );
};
