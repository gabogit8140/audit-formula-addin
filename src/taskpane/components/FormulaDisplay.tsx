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
    color: `${tokens.colorNeutralForegroundInverted} !important`,
    borderRadius: "4px",
    padding: "4px 6px",
    margin: "0",
    fontWeight: "bold",
    cursor: "pointer",
    WebkitBoxDecorationBreak: "clone",
    boxDecorationBreak: "clone",
    // Ensure all nested children inherit the active color and drop underlines when parent is active
    "& span": {
      color: "inherit !important",
      textDecorationLine: "none !important",
    },
  },
});

interface FormulaDisplayProps {
  tokens: FormulaToken[];
  activeToken: FormulaToken | null;
  onSelectToken: (token: FormulaToken) => void;
  onDrillDown: (ref: string) => void;
}

export const FormulaDisplay: React.FC<FormulaDisplayProps> = ({
  tokens,
  activeToken,
  onSelectToken,
  onDrillDown,
}) => {
  const styles = useStyles();

  const renderToken = (token: FormulaToken, keyIndex: number): React.ReactNode => {
    if (token.type === "ref" || token.type === "name" || token.type === "function") {
      const isActive = token === activeToken;

      const handleClick = (e: React.MouseEvent) => {
        e.stopPropagation(); // Prevent parent functions from catching this click
        onSelectToken(token);
      };

      const handleDoubleClick = (e: React.MouseEvent) => {
        e.stopPropagation();
        onDrillDown(token.value);
      };

      return (
        <span
          key={keyIndex}
          className={isActive ? styles.activeRefToken : styles.refToken}
          onClick={handleClick}
          onDoubleClick={handleDoubleClick}
          title={
            token.type === "function"
              ? "Click to evaluate function, double-click to drill down"
              : "Double-click to drill down"
          }
        >
          {token.children ? token.children.map((child, idx) => renderToken(child, idx)) : token.value}
        </span>
      );
    }

    return <span key={keyIndex}>{token.value}</span>;
  };

  return (
    <div className={styles.formulaDisplay}>
      {tokens.map((token, index) => renderToken(token, index))}
    </div>
  );
};
