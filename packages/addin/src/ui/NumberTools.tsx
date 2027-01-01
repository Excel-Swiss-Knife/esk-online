/** Maschere degli strumenti sui numeri: testo ↔ numeri, zeri iniziali, arrotonda. */
import { Checkbox, Field, Input, Radio, RadioGroup } from "@fluentui/react-components";
import {
  isTooLongNumber,
  leadingZerosTransform,
  roundTransform,
  textToNumberTransform,
  type LeadingZerosOptions,
  type RoundMode,
  type RoundOptions,
  type TextToNumberOptions,
} from "@esk/core";
import { toNumberDefaults } from "../excel/quickActions";
import { t } from "../i18n";
import { CellTool } from "./CellTool";
import { NumberField, useStyles } from "./common";

export function ToNumbersTool() {
  const s = useStyles();
  return (
    <CellTool
      id="toNumbers"
      description={t("toNumbers.description")}
      defaults={toNumberDefaults()}
      transform={textToNumberTransform}
      kept={{ test: isTooLongNumber, text: (count) => t("toNumbers.tooLong", { count }) }}
      problem={(o) => (o.direction === "toNumber" && o.decimal !== "" && o.decimal === o.thousands ? t("toNumbers.sameSeparators") : undefined)}
    >
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("toNumbers.direction")}>
            <RadioGroup value={o.direction} onChange={(_, d) => set({ direction: d.value as TextToNumberOptions["direction"] })}>
              <Radio value="toNumber" label={t("toNumbers.toNumber")} />
              <Radio value="toText" label={t("toNumbers.toText")} />
            </RadioGroup>
          </Field>
          {o.direction === "toNumber" && (
            <>
              <Field label={t("toNumbers.decimal")}>
                <Input value={o.decimal} maxLength={1} style={{ width: "80px" }} onChange={(_, d) => set({ decimal: d.value })} />
              </Field>
              <Field label={t("toNumbers.thousands")}>
                <Input value={o.thousands} maxLength={1} style={{ width: "80px" }} onChange={(_, d) => set({ thousands: d.value })} />
              </Field>
            </>
          )}
        </div>
      )}
    </CellTool>
  );
}

const ZEROS_DEFAULTS: LeadingZerosOptions = { digits: 5, ignoreEmpty: true, ignoreText: true };

export function ZerosTool() {
  const s = useStyles();
  return (
    <CellTool id="zeros" description={t("zeros.description")} defaults={ZEROS_DEFAULTS} transform={leadingZerosTransform}>
      {(o, set) => (
        <div className={s.section}>
          <NumberField label={t("zeros.digits")} value={o.digits} min={1} max={255} onChange={(digits) => set({ digits })} />
          <Checkbox label={t("common.ignoreEmpty")} checked={o.ignoreEmpty} onChange={(_, d) => set({ ignoreEmpty: !!d.checked })} />
          <Checkbox label={t("zeros.ignoreText")} checked={o.ignoreText} onChange={(_, d) => set({ ignoreText: !!d.checked })} />
        </div>
      )}
    </CellTool>
  );
}

const ROUND_MODES: RoundMode[] = ["standard", "up", "down", "truncate"];
const ROUND_DEFAULTS: RoundOptions = { mode: "standard", decimals: 2, keepFormulas: true, changeFormat: false };

export function RoundTool() {
  const s = useStyles();
  return (
    <CellTool id="round" description={t("round.description")} defaults={ROUND_DEFAULTS} transform={roundTransform}>
      {(o, set) => (
        <div className={s.section}>
          <NumberField label={t("round.decimals")} value={o.decimals} min={0} max={15} onChange={(decimals) => set({ decimals })} />
          <Field label={t("round.mode")}>
            <RadioGroup value={o.mode} onChange={(_, d) => set({ mode: d.value as RoundMode })}>
              {ROUND_MODES.map((m) => (
                <Radio key={m} value={m} label={t(`round.${m}`)} />
              ))}
            </RadioGroup>
          </Field>
          <Checkbox label={t("common.keepFormulas")} checked={o.keepFormulas} onChange={(_, d) => set({ keepFormulas: !!d.checked })} />
          <Checkbox label={t("round.changeFormat")} checked={o.changeFormat} onChange={(_, d) => set({ changeFormat: !!d.checked })} />
        </div>
      )}
    </CellTool>
  );
}
