import * as React from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { ArrowLeftRegular, ArrowRightRegular, ArrowDownRegular } from "@fluentui/react-icons";
import { FormulaToken } from "../utils/formulaParser";
import { LambdaDetails } from "../hooks/useFormulaAuditor";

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
  lambdaCard: {
    marginTop: "12px",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground3,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: "6px",
    boxShadow: tokens.shadow4,
  },
  lambdaTitle: {
    fontSize: "11px",
    fontWeight: "bold",
    color: tokens.colorBrandForeground1,
    textTransform: "uppercase",
    letterSpacing: "0.5px",
    marginBottom: "4px",
    display: "block",
  },
  lambdaFormulaText: {
    fontFamily: "monospace",
    fontSize: "12px",
    padding: "6px 8px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: "4px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    display: "block",
    marginTop: "6px",
    overflowX: "auto",
    whiteSpace: "pre-wrap",
    wordBreak: "break-all",
  },
  lambdaBadge: {
    display: "inline-block",
    padding: "2px 6px",
    backgroundColor: tokens.colorBrandBackgroundSelected,
    color: tokens.colorNeutralForegroundInverted,
    borderRadius: "4px",
    fontSize: "10px",
    fontWeight: "bold",
    marginBottom: "8px",
    textTransform: "uppercase",
  },
  lambdaParamsList: {
    marginTop: "4px",
    paddingLeft: "16px",
    fontSize: "12px",
    color: tokens.colorNeutralForeground2,
  },
});

interface ReferencePanelProps {
  activeToken: FormulaToken | null;
  activeTokenValue: string | null;
  lambdaDetails: LambdaDetails | null;
  canMoveLeft: boolean;
  canMoveRight: boolean;
  onMoveLeft: () => void;
  onMoveRight: () => void;
  onDrillDown: (ref: string) => void;
}

export const ReferencePanel: React.FC<ReferencePanelProps> = ({
  activeToken,
  activeTokenValue,
  lambdaDetails,
  canMoveLeft,
  canMoveRight,
  onMoveLeft,
  onMoveRight,
  onDrillDown,
}) => {
  const styles = useStyles();
  const [aiExplanation, setAiExplanation] = React.useState<string | null>(null);
  const [aiLoading, setAiLoading] = React.useState<boolean>(false);
  const [aiError, setAiError] = React.useState<string | null>(null);

  React.useEffect(() => {
    setAiExplanation(null);
    setAiLoading(false);
    setAiError(null);
  }, [lambdaDetails]);

  const handleExplainWithAI = async () => {
    if (!lambdaDetails) return;
    setAiLoading(true);
    setAiError(null);
    try {
      // 1. Fetch available models from local Ollama
      const tagsRes = await fetch("http://localhost:11434/api/tags");
      if (!tagsRes.ok) {
        throw new Error("Ollama returned an error status.");
      }
      const tagsData = await tagsRes.json();
      if (!tagsData.models || tagsData.models.length === 0) {
        throw new Error("No local models found in Ollama. Pull a model (e.g. llama3) first.");
      }

      // Use the first available model
      const modelName = tagsData.models[0].name;

      // 2. Call generate endpoint
      const response = await fetch("http://localhost:11434/api/generate", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          model: modelName,
          prompt: `Explain this Excel lambda formula in plain, concise English. Focus on its business or mathematical purpose (e.g. what financial calculation it performs). Do not list the parameters, just explain the logic in 2-3 sentences.
          
Formula: ${lambdaDetails.formula}`,
          stream: false,
        }),
      });

      if (!response.ok) {
        throw new Error("Generate request failed.");
      }

      const result = await response.json();
      setAiExplanation(result.response?.trim() || "No explanation returned.");
    } catch (err: any) {
      console.error(err);
      setAiError(
        "Could not connect to Ollama. Ensure Ollama is running and CORS is enabled (e.g., set OLLAMA_ORIGINS=*)."
      );
    } finally {
      setAiLoading(false);
    }
  };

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
          disabled={activeToken.type === "function"}
          size="small"
        >
          Drill Down
        </Button>
      </div>

      {lambdaDetails && (
        <div className={styles.lambdaCard}>
          <div className={styles.lambdaBadge}>Lambda Explainer</div>
          <Text size={200} style={{ display: "block", marginBottom: "8px", lineHeight: "1.4" }}>
            {lambdaDetails.explanation}
          </Text>

          {/* AI Explainer Section */}
          <div style={{ marginTop: "12px", borderTop: `1px dashed ${tokens.colorNeutralStroke2}`, paddingTop: "8px" }}>
            <span className={styles.lambdaTitle}>AI Explainer (Ollama)</span>
            {aiLoading ? (
              <Text size={200} italic style={{ color: tokens.colorNeutralForeground4 }}>Querying local Ollama...</Text>
            ) : aiError ? (
              <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                <Text size={100} style={{ color: tokens.colorPaletteRedForeground1, lineHeight: "1.3" }}>
                  {aiError}
                </Text>
                <Button size="small" appearance="subtle" onClick={handleExplainWithAI}>
                  Try again
                </Button>
              </div>
            ) : aiExplanation ? (
              <Text size={200} style={{ display: "block", color: tokens.colorNeutralForeground2, fontStyle: "italic", lineHeight: "1.4" }}>
                "{aiExplanation}"
              </Text>
            ) : (
              <Button size="small" appearance="outline" onClick={handleExplainWithAI}>
                Explain with Local AI (Ollama)
              </Button>
            )}
          </div>

          <div style={{ marginTop: "12px" }}>
            <span className={styles.lambdaTitle}>Parameters</span>
            {lambdaDetails.parameters.length === 0 ? (
              <Text size={200} italic style={{ color: tokens.colorNeutralForeground4 }}>None</Text>
            ) : (
              <ul className={styles.lambdaParamsList}>
                {lambdaDetails.parameters.map((param, i) => (
                  <li key={i}>
                    <strong>{param}</strong>: Input parameter {i + 1}
                  </li>
                ))}
              </ul>
            )}
          </div>
          <div style={{ marginTop: "8px" }}>
            <span className={styles.lambdaTitle}>Calculated Expression</span>
            <code className={styles.lambdaFormulaText}>{lambdaDetails.body}</code>
          </div>
        </div>
      )}
    </div>
  );
};
