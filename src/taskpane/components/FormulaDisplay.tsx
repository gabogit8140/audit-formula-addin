import * as React from "react";
import { makeStyles, tokens } from "@fluentui/react-components";
import { FormulaToken } from "../utils/formulaParser";

const useStyles = makeStyles({
  formulaDisplay: {
    fontFamily: "monospace",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground1Selected,
    borderRadius: "6px",
    wordBreak: "break-word",
    lineHeight: "2.2",
    fontSize: "14px",
  },
  refToken: {
    cursor: "pointer",
    color: tokens.colorBrandForeground1,
    textDecorationLine: "underline",
    margin: "0 2px",
    fontWeight: "bold",
    transition: "background-color 0.2s",
    padding: "2px 0",
    WebkitBoxDecorationBreak: "clone",
    boxDecorationBreak: "clone",
    "&:hover": {
      backgroundColor: tokens.colorBrandBackground2,
    },
  },
  activeRefToken: {
    backgroundColor: tokens.colorBrandBackgroundSelected,
    color: tokens.colorNeutralForegroundInverted,
    borderRadius: "4px",
    padding: "4px 6px",
    margin: "0",
    fontWeight: "bold",
    cursor: "pointer",
    WebkitBoxDecorationBreak: "clone",
    boxDecorationBreak: "clone",
  },
});

interface FormulaDisplayProps {
  tokens: FormulaToken[];
  activeIndex: number;
  onSelectToken: (index: number) => void;
  onDrillDown: (ref: string) => void;
}

export const FormulaDisplay: React.FC<FormulaDisplayProps> = ({
  tokens,
  activeIndex,
  onSelectToken,
  onDrillDown,
}) => {
  const styles = useStyles();

  return (
    <div className={styles.formulaDisplay}>
      {tokens.map((token, index) => {
        if (token.type === "ref" || token.type === "name") {
          const isActive = index === activeIndex;
          return (
            <span
              key={index}
              className={isActive ? styles.activeRefToken : styles.refToken}
              onClick={() => onSelectToken(index)}
              onDoubleClick={() => onDrillDown(token.value)}
              title="Double-click to drill down"
            >
              {token.value}
            </span>
          );
        }
        return <span key={index}>{token.value}</span>;
      })}
    </div>
  );
};
