import * as React from "react";
import FormulaAuditor from "./FormulaAuditor";
import { makeStyles } from "@fluentui/react-components";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
    width: "100%",
    boxSizing: "border-box",
  },
});

const App: React.FC<AppProps> = () => {
  const styles = useStyles();

  return (
    <div className={styles.root}>
      <FormulaAuditor />
    </div>
  );
};

export default App;
