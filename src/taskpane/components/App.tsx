import * as React from "react";
import Header from "./Header";
import HeroList, { HeroListItem } from "./HeroList";
import TextInsertion from "./TextInsertion";
import { makeStyles } from "@fluentui/react-components";
import { Ribbon24Regular, LockOpen24Regular, DesignIdeas24Regular } from "@fluentui/react-icons";
import { insertText } from "../taskpane";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
  },
});

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();
  // The list items are static and won't change at runtime,
  // so this should be an ordinary const, not a part of state.
  const listItems: HeroListItem[] = [
    {
      icon: <Ribbon24Regular />,
      primaryText: "Achieve more with Office integration",
    },
    {
      icon: <LockOpen24Regular />,
      primaryText: "Unlock features and functionality",
    },
    {
      icon: <DesignIdeas24Regular />,
      primaryText: "Create and visualize like a pro",
    },
  ];

  async function convertUsdToEur() {
    try {
      await Excel.run(async (context) => {
        // 1) Read the selected cell
        const range = context.workbook.getSelectedRange();
        range.load(["values", "address", "rowCount", "columnCount"]);
        await context.sync();

        if (range.rowCount !== 1 || range.columnCount !== 1) {
          throw new Error("Please select exactly one cell that contains a USD amount.");
        }

        const raw = range.values?.[0]?.[0];
        const amount = typeof raw === "number" ? raw : parseFloat(String(raw).replace(/[, ]/g, ""));
        if (!isFinite(amount)) {
          throw new Error("Selected cell does not contain a number.");
        }

        // 2) Call Frankfurter API
        const url = `https://api.frankfurter.dev/latest?amount=${encodeURIComponent(
          amount
        )}&from=USD&to=EUR`; // public, CORS-enabled
        const res = await fetch(url);
        if (!res.ok) throw new Error(`FX API error: ${res.status}`);
        const data = await res.json(); // { amount, base, date, rates: { EUR: number } }
        const eur = data?.rates?.EUR;
        if (!isFinite(eur)) throw new Error("EUR rate not found.");

        // 3) Compute target (cell to the right)
        const target = range.getOffsetRange(0, 1);
        target.load(["values"]);
        await context.sync();

        // 4) (optional) prompt if target not empty
        const targetHasValue =
          Array.isArray(target.values) &&
          target.values.length &&
          target.values[0].length &&
          target.values[0][0] !== null &&
          target.values[0][0] !== "";

        if (targetHasValue) {
          const confirmOverwrite = window.confirm(
            "The cell to the right is not empty. Overwrite with EUR value?"
          );
          if (!confirmOverwrite) return;
        }

        // 5) Write and format
        target.values = [[eur]];
        // EUR formatting; Excel expects a 2D array for numberFormat
        target.numberFormat = [["€#,##0.00"]];
        await context.sync();
      });
    } catch (err: any) {
      console.error(err);
      alert(err?.message ?? "Conversion failed.");
    }
  }

  return (
    <div className={styles.root}>
      <Header logo="assets/logo-filled.png" title={props.title} message="Hello, world!" />
      <HeroList message="Discover what this add-in can do for you today!" items={listItems} />
      <TextInsertion insertText={insertText} />
    </div>
  );
};

export default App;
