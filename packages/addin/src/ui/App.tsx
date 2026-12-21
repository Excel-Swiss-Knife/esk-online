import { useEffect, useState } from "react";
import { Tab, TabList, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { getTool, setTool, subscribeTool, type ToolId } from "../store";
import { TrimTool } from "./TrimTool";
import { SplitTool } from "./SplitTool";
import { DuplicatesTool } from "./DuplicatesTool";

const useStyles = makeStyles({
  root: { padding: tokens.spacingHorizontalM, display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
});

const TOOLS: Array<{ id: ToolId; label: "tool.trim" | "tool.split" | "tool.duplicates" }> = [
  { id: "trim", label: "tool.trim" },
  { id: "split", label: "tool.split" },
  { id: "duplicates", label: "tool.duplicates" },
];

export function App({ inExcel }: { inExcel: boolean }) {
  const s = useStyles();
  const [tool, setLocalTool] = useState<ToolId>(getTool());
  useEffect(() => subscribeTool(setLocalTool), []);

  if (!inExcel) {
    return (
      <div className={s.root}>
        <Text size={500} weight="semibold">
          {t("app.title")}
        </Text>
        <Text>{t("app.outsideOffice")}</Text>
      </div>
    );
  }

  return (
    <div className={s.root}>
      <TabList selectedValue={tool} onTabSelect={(_, d) => setTool(d.value as ToolId)} size="small">
        {TOOLS.map((x) => (
          <Tab key={x.id} value={x.id}>
            {t(x.label)}
          </Tab>
        ))}
      </TabList>
      {/* key: ogni strumento riparte pulito quando si cambia scheda */}
      {tool === "trim" && <TrimTool key="trim" />}
      {tool === "split" && <SplitTool key="split" />}
      {tool === "duplicates" && <DuplicatesTool key="duplicates" />}
    </div>
  );
}
