import { Text } from "@fluentui/react-components";
import { createSheetIndex } from "../excel/sheetIndex";
import { t } from "../i18n";
import { Description, RunBar, useRunner, useStyles } from "./common";

export function SheetIndexTool() {
  const s = useStyles();
  const runner = useRunner();
  const onRun = () => runner.run(async () => ({ kind: "success", text: t("index.done", { count: await createSheetIndex() }) }));
  return (
    <div className={s.form}>
      <Description text={t("index.description")} />
      <Text size={200}>{t("index.warning")}</Text>
      <RunBar busy={runner.busy} onRun={onRun} outcome={runner.outcome} label={t("index.run")} />
    </div>
  );
}
