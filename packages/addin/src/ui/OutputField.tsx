/** Dove scrivere il risultato: un nuovo foglio oppure a partire da una cella. */
import { Button, Checkbox, Field, Input, Radio, RadioGroup } from "@fluentui/react-components";
import { selectedCellAddress } from "../excel/range";
import { t } from "../i18n";
import { Description, useStyles } from "./common";

export function OutputField(props: {
  label: string;
  newSheet: boolean;
  dest: string;
  overwrite: boolean;
  onChange: (patch: { newSheet?: boolean; overwrite?: boolean }) => void;
  /** Il consenso a sovrascrivere vale solo per la destinazione corrente: chi riceve la nuova deve toglierlo. */
  onDest: (dest: string) => void;
}) {
  const s = useStyles();
  return (
    <div className={s.section}>
      <Field label={props.label}>
        <RadioGroup value={props.newSheet ? "sheet" : "cell"} onChange={(_, d) => props.onChange({ newSheet: d.value === "sheet" })}>
          <Radio value="sheet" label={t("uniqueList.output.sheet")} />
          <Radio value="cell" label={t("uniqueList.output.cell")} />
        </RadioGroup>
      </Field>
      {!props.newSheet && (
        <>
          <div className={s.row}>
            <Field label={t("copyVisible.dest")} className={s.grow}>
              <Input value={props.dest} placeholder="Foglio2!A1" onChange={(_, d) => props.onDest(d.value)} />
            </Field>
            <Button onClick={() => void selectedCellAddress().then(props.onDest, () => undefined)}>{t("common.useSelection")}</Button>
          </div>
          <Description text={t("copyVisible.destHint")} />
          <Checkbox label={t("copyVisible.overwrite")} checked={props.overwrite} onChange={(_, d) => props.onChange({ overwrite: !!d.checked })} />
        </>
      )}
    </div>
  );
}
