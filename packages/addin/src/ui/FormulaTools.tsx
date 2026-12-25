/** Aggiungi SE.ERRORE, Sostituisci il risultato delle formule, Percentuali in numeri. */
import { Checkbox, Field, Input } from "@fluentui/react-components";
import { ifErrorTransform, percentTransform, replaceResultTransform, type IfErrorOptions, type PercentOptions, type ReplaceResultOptions } from "@esk/core";
import { t } from "../i18n";
import { CellTool } from "./CellTool";
import { useStyles } from "./common";

export function IfErrorTool() {
  const s = useStyles();
  return (
    <CellTool<IfErrorOptions> id="ifError" description={t("ifError.description")} defaults={{ value: "" }} transform={ifErrorTransform} includeErrors>
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("ifError.value")} hint={t("formulas.emptyValue")}>
            <Input value={o.value} onChange={(_, d) => set({ value: d.value })} />
          </Field>
        </div>
      )}
    </CellTool>
  );
}

export function ReplaceResultTool() {
  const s = useStyles();
  return (
    <CellTool<ReplaceResultOptions>
      id="replaceResult"
      description={t("replaceResult.description")}
      defaults={{ result: "0", value: "" }}
      transform={replaceResultTransform}
      problem={(o) => (o.result.trim() === o.value.trim() ? t("replaceResult.same") : undefined)}
    >
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("replaceResult.result")} hint={t("replaceResult.emptyResult")}>
            <Input value={o.result} onChange={(_, d) => set({ result: d.value })} />
          </Field>
          <Field label={t("replaceResult.value")} hint={t("formulas.emptyValue")}>
            <Input value={o.value} onChange={(_, d) => set({ value: d.value })} />
          </Field>
        </div>
      )}
    </CellTool>
  );
}

export function PercentTool() {
  const s = useStyles();
  return (
    <CellTool<PercentOptions> id="percent" description={t("percent.description")} defaults={{ keepFormulas: true }} transform={percentTransform}>
      {(o, set) => (
        <div className={s.section}>
          <Checkbox label={t("common.keepFormulas")} checked={o.keepFormulas} onChange={(_, d) => set({ keepFormulas: !!d.checked })} />
        </div>
      )}
    </CellTool>
  );
}
