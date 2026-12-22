/** Maschere degli strumenti di testo: maiuscole, vocali accentate, aggiungi testo, estrai, caratteri. */
import { Button, Checkbox, Field, Input, Radio, RadioGroup, Text, ToggleButton, makeStyles, tokens } from "@fluentui/react-components";
import {
  ANSI_CHARS,
  accentTransform,
  addTextTransform,
  caseKeepsFormulas,
  caseTransform,
  charCodesOf,
  extractNeedsMatch,
  extractTransform,
  hasTextToAdd,
  replaceCharsTransform,
  type AccentMode,
  type AddTextOptions,
  type CaseMode,
  type CaseOptions,
  type CharGroup,
  type ExtractMode,
  type ExtractOptions,
} from "@esk/core";
import { t } from "../i18n";
import { CellTool } from "./CellTool";
import { NumberField, useStyles } from "./common";

const CASE_MODES: CaseMode[] = ["upper", "lower", "proper", "first", "invert"];
const CASE_DEFAULTS: CaseOptions = { mode: "upper", afterPunctuation: false, keepFormulas: false };

export function CaseTool() {
  const s = useStyles();
  return (
    <CellTool id="case" description={t("case.description")} defaults={CASE_DEFAULTS} transform={caseTransform}>
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("case.mode")}>
            <RadioGroup value={o.mode} onChange={(_, d) => set({ mode: d.value as CaseMode })}>
              {CASE_MODES.map((m) => (
                <Radio key={m} value={m} label={t(`case.${m}`)} />
              ))}
            </RadioGroup>
          </Field>
          <Checkbox
            label={t("case.punctuation")}
            disabled={o.mode !== "proper"}
            checked={o.mode === "proper" && o.afterPunctuation}
            onChange={(_, d) => set({ afterPunctuation: !!d.checked })}
          />
          <Checkbox
            label={t("common.keepFormulas")}
            disabled={!caseKeepsFormulas(o.mode)}
            checked={caseKeepsFormulas(o.mode) && o.keepFormulas}
            onChange={(_, d) => set({ keepFormulas: !!d.checked })}
          />
        </div>
      )}
    </CellTool>
  );
}

const ACCENT_MODES: AccentMode[] = ["toApostrophe", "toAccent", "toPlain"];
const ACCENT_DEFAULTS: { mode: AccentMode } = { mode: "toApostrophe" };

export function AccentsTool() {
  const s = useStyles();
  return (
    <CellTool id="accents" description={t("accents.description")} defaults={ACCENT_DEFAULTS} transform={(o) => accentTransform(o.mode)}>
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("accents.mode")}>
            <RadioGroup value={o.mode} onChange={(_, d) => set({ mode: d.value as AccentMode })}>
              {ACCENT_MODES.map((m) => (
                <Radio key={m} value={m} label={t(`accents.${m}`)} />
              ))}
            </RadioGroup>
          </Field>
        </div>
      )}
    </CellTool>
  );
}

const MIDDLES: AddTextOptions["middle"][] = ["none", "position", "between"];
const ADD_DEFAULTS: AddTextOptions = { before: "", after: "", middle: "none", middleText: "", position: 1, ignoreEmpty: true, keepFormulas: false };

export function AddTextTool() {
  const s = useStyles();
  return (
    <CellTool
      id="addText"
      description={t("addText.description")}
      defaults={ADD_DEFAULTS}
      transform={addTextTransform}
      problem={(o) => (hasTextToAdd(o) ? undefined : t("addText.nothing"))}
    >
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("addText.before")}>
            <Input value={o.before} onChange={(_, d) => set({ before: d.value })} />
          </Field>
          <Field label={t("addText.after")}>
            <Input value={o.after} onChange={(_, d) => set({ after: d.value })} />
          </Field>
          <Field label={t("addText.middle")}>
            <RadioGroup value={o.middle} onChange={(_, d) => set({ middle: d.value as AddTextOptions["middle"] })}>
              {MIDDLES.map((m) => (
                <Radio key={m} value={m} label={t(`addText.middle.${m}`)} />
              ))}
            </RadioGroup>
          </Field>
          {o.middle !== "none" && (
            <Field label={t("addText.middleText")}>
              <Input value={o.middleText} onChange={(_, d) => set({ middleText: d.value })} />
            </Field>
          )}
          {o.middle === "position" && (
            <NumberField label={t("addText.position")} value={o.position} min={1} max={9999} onChange={(position) => set({ position })} />
          )}
          <Checkbox label={t("common.ignoreEmpty")} checked={o.ignoreEmpty} onChange={(_, d) => set({ ignoreEmpty: !!d.checked })} />
          <Checkbox
            label={t("addText.keepFormulas")}
            disabled={o.middle !== "none"}
            checked={o.middle === "none" && o.keepFormulas}
            onChange={(_, d) => set({ keepFormulas: !!d.checked })}
          />
        </div>
      )}
    </CellTool>
  );
}

const EXTRACT_MODES: ExtractMode[] = ["left", "right", "mid", "before", "after", "numbers", "text"];
const EXTRACT_DEFAULTS: ExtractOptions = { mode: "left", count: 1, from: 1, to: null, match: "", separator: "" };

export function ExtractTool() {
  const s = useStyles();
  return (
    <CellTool
      id="extract"
      description={t("extract.description")}
      defaults={EXTRACT_DEFAULTS}
      transform={extractTransform}
      problem={(o) => (extractNeedsMatch(o.mode) && !o.match ? t("extract.noMatch") : undefined)}
    >
      {(o, set) => (
        <div className={s.section}>
          <Field label={t("extract.mode")}>
            <RadioGroup value={o.mode} onChange={(_, d) => set({ mode: d.value as ExtractMode })}>
              {EXTRACT_MODES.map((m) => (
                <Radio key={m} value={m} label={t(`extract.${m}`)} />
              ))}
            </RadioGroup>
          </Field>
          {(o.mode === "left" || o.mode === "right") && (
            <NumberField label={t("extract.count")} value={o.count} min={1} max={32767} onChange={(count) => set({ count })} />
          )}
          {o.mode === "mid" && (
            <>
              <NumberField
                label={t("extract.from")}
                value={o.from}
                min={1}
                max={32767}
                onChange={(from) => set({ from, to: o.to === null ? null : Math.max(from, o.to) })}
              />
              <Checkbox label={t("extract.toEnd")} checked={o.to === null} onChange={(_, d) => set({ to: d.checked ? null : o.from })} />
              {o.to !== null && (
                <NumberField label={t("extract.to")} value={o.to} min={1} max={32767} onChange={(to) => set({ to, from: Math.min(o.from, to) })} />
              )}
            </>
          )}
          {extractNeedsMatch(o.mode) && (
            <Field label={t("extract.match")}>
              <Input value={o.match} onChange={(_, d) => set({ match: d.value })} />
            </Field>
          )}
          {(o.mode === "numbers" || o.mode === "text") && (
            <Field label={t("extract.separator")}>
              <Input value={o.separator} onChange={(_, d) => set({ separator: d.value })} />
            </Field>
          )}
        </div>
      )}
    </CellTool>
  );
}

const useCharStyles = makeStyles({
  quick: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalXS },
  grid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fill, minmax(34px, 1fr))",
    gap: "2px",
    maxHeight: "220px",
    overflowY: "auto",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: tokens.spacingHorizontalXS,
  },
  char: { minWidth: "0", padding: "0", height: "28px" },
});

const GROUPS: CharGroup[] = ["letters", "digits", "nonPrint", "symbols"];

/** I caratteri invisibili si mostrano con il loro codice. */
function charLabel(code: number): string {
  if (code === 32) return "sp";
  if (code === 160) return "nbsp";
  return code < 32 || code === 127 || code === 173 || [129, 141, 143, 144, 157].includes(code) ? String(code) : ANSI_CHARS[code];
}

interface CharsForm {
  codes: number[];
  action: "delete" | "replace";
  replacement: string;
  removeUnicode: boolean;
}
const CHARS_DEFAULTS: CharsForm = { codes: [], action: "delete", replacement: "", removeUnicode: false };

export function ReplaceCharsTool() {
  const s = useStyles();
  const cs = useCharStyles();
  return (
    <CellTool
      id="replaceChars"
      description={t("replaceChars.description")}
      defaults={CHARS_DEFAULTS}
      transform={(o) => replaceCharsTransform({ ...o, replacement: o.action === "replace" ? o.replacement : "" })}
      problem={(o) => (o.codes.length || o.removeUnicode ? undefined : t("replaceChars.nothing"))}
    >
      {(o, set) => {
        const selected = new Set(o.codes);
        const add = (codes: number[]) => set({ codes: [...new Set([...o.codes, ...codes])] });
        const all = ANSI_CHARS.map((_, i) => i);
        return (
          <div className={s.section}>
            <Text weight="semibold">{t("replaceChars.quick")}</Text>
            <div className={cs.quick}>
              {GROUPS.map((g) => (
                <Button key={g} size="small" onClick={() => add(charCodesOf(g))}>
                  {t(`replaceChars.${g}`)}
                </Button>
              ))}
              <Button size="small" onClick={() => set({ codes: all })}>{t("replaceChars.all")}</Button>
              <Button size="small" onClick={() => set({ codes: [] })}>{t("replaceChars.none")}</Button>
              <Button size="small" onClick={() => set({ codes: all.filter((c) => !selected.has(c)) })}>{t("replaceChars.invert")}</Button>
            </div>
            <Text>{t("replaceChars.chars", { count: selected.size })}</Text>
            <div className={cs.grid}>
              {all.map((c) => (
                <ToggleButton
                  key={c}
                  size="small"
                  className={cs.char}
                  title={`Chr(${c})`}
                  appearance={selected.has(c) ? "primary" : "subtle"}
                  checked={selected.has(c)}
                  onClick={() => set({ codes: selected.has(c) ? o.codes.filter((x) => x !== c) : [...o.codes, c] })}
                >
                  {charLabel(c)}
                </ToggleButton>
              ))}
            </div>
            <Checkbox label={t("replaceChars.unicode")} checked={o.removeUnicode} onChange={(_, d) => set({ removeUnicode: !!d.checked })} />
            <Field label={t("replaceChars.action")}>
              <RadioGroup value={o.action} onChange={(_, d) => set({ action: d.value as CharsForm["action"] })}>
                <Radio value="delete" label={t("replaceChars.delete")} />
                <Radio value="replace" label={t("replaceChars.replace")} />
              </RadioGroup>
            </Field>
            {o.action === "replace" && (
              <Input aria-label={t("replaceChars.replace")} value={o.replacement} onChange={(_, d) => set({ replacement: d.value })} />
            )}
          </div>
        );
      }}
    </CellTool>
  );
}
