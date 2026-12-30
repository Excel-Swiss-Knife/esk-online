import { createContext, useCallback, useContext, useEffect, useState, type ReactNode } from "react";
import {
  Button,
  Checkbox,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  SpinButton,
  Spinner,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { ToolError } from "../excel/errors";
import { fullAddress, onSelectionChanged, rangeFromAddress, rangeFromSelection, type SelectionOptions, type TargetRange } from "../excel/range";
import { canSkipHidden } from "../excel/grid";
import { t } from "../i18n";
import { isRecipeTool } from "@esk/core";
import { noteRun } from "../reminder";
import { isRecording, noteNotRecorded } from "../recording";
import { getView, isTool, markUsed } from "../store";

export const useStyles = makeStyles({
  form: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  row: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "flex-end", "& > button": { flexShrink: 0, whiteSpace: "nowrap" } },
  // Senza questi limiti il campo non si restringe e i pulsanti escono dal riquadro
  grow: { flexGrow: 1, minWidth: 0, "& .fui-Input, & .fui-Dropdown, & input": { minWidth: 0, width: "100%" } },
  section: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalXS,
    paddingTop: tokens.spacingVerticalS,
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  description: { color: tokens.colorNeutralForeground3 },
  list: {
    maxHeight: "180px",
    overflowY: "auto",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: tokens.spacingHorizontalXS,
    display: "flex",
    flexDirection: "column",
  },
});

/**
 * Presente quando la maschera serve a cambiare le opzioni di un passaggio di una Ricetta: intervallo, elenco delle
 * colonne e anteprima spariscono e al posto di Esegui si salva. `save` restituisce il motivo se non è possibile.
 */
export const StepEditing = createContext<{ save: () => string | undefined; cancel: () => void } | null>(null);
export const useStepEditing = () => useContext(StepEditing);

/**
 * Intervallo su cui lavorare. Segue la selezione del foglio (come il campo RefEdit delle
 * maschere ESK) e accetta anche un indirizzo digitato.
 * Con pinned legge la selezione solo all'apertura e con "Usa selezione", e mostra anche il foglio:
 * serve quando poi l'utente deve selezionare altro, ad esempio la destinazione.
 */
export function useTargetRange(opts: SelectionOptions & { pinned?: boolean } = {}) {
  const show = (r: TargetRange) => (opts.pinned ? fullAddress(r) : r.address);
  const editing = !!useStepEditing();
  const [target, setTarget] = useState<TargetRange | null>(null);
  const [text, setText] = useState("");

  const fromSelection = useCallback(async () => {
    try {
      const r = await rangeFromSelection({ ...opts, selectIt: true });
      setTarget(r);
      setText(r ? show(r) : "");
    } catch {
      setTarget(null);
    }
  }, [opts.expandSingleCell, opts.singleColumn]);

  useEffect(() => {
    if (editing) return;
    void fromSelection();
    if (opts.pinned) return;
    // Quando l'utente seleziona altro nel foglio il campo si aggiorna; con una sola cella
    // si propone l'area dati attorno, senza cambiare la selezione.
    return onSelectionChanged(async () => {
      const r = await rangeFromSelection(opts).catch(() => null);
      setTarget((prev) => (prev && r && prev.address === r.address && prev.sheet === r.sheet ? prev : r));
      setText((prev) => r?.address ?? prev);
    });
  }, [fromSelection, opts.expandSingleCell, opts.singleColumn, opts.pinned]);

  const commitText = useCallback(async () => {
    if (!text.trim()) return;
    try {
      const r = await rangeFromAddress(text, opts.clip);
      setTarget(r);
      if (r) setText(show(r));
    } catch {
      setTarget(null);
    }
  }, [text]);

  return { target, setTarget, text, setText, commitText, fromSelection };
}

export function RangeField(props: {
  label: string;
  state: ReturnType<typeof useTargetRange>;
  disabled?: boolean;
  hint?: string;
}) {
  const s = useStyles();
  const { state } = props;
  if (useStepEditing()) return null;
  return (
    <div className={s.row}>
      <Field label={props.label} className={s.grow} hint={props.hint}>
        <Input
          value={state.text}
          disabled={props.disabled}
          onChange={(_, d) => state.setText(d.value)}
          onBlur={() => void state.commitText()}
          onKeyDown={(e) => e.key === "Enter" && void state.commitText()}
        />
      </Field>
      <Button disabled={props.disabled} onClick={() => void state.fromSelection()}>
        {t("common.useSelection")}
      </Button>
    </div>
  );
}

export type Outcome = { kind: "success" | "error" | "info"; text: ReactNode } | null;

export function useRunner() {
  const [busy, setBusy] = useState(false);
  const [outcome, setOutcome] = useState<Outcome>(null);
  const run = useCallback(async (fn: () => Promise<Outcome>) => {
    setBusy(true);
    setOutcome(null);
    try {
      const result = await fn();
      setOutcome(result);
      if (result?.kind === "success") noteRun(true);
    } catch (e) {
      if (e instanceof ToolError) setOutcome({ kind: "error", text: t(e.key, e.params) });
      else setOutcome({ kind: "error", text: t("common.error", { message: e instanceof Error ? e.message : String(e) }) });
    } finally {
      setBusy(false);
    }
  }, []);
  return { busy, outcome, setOutcome, run };
}

export function RunBar(props: { busy: boolean; disabled?: boolean; onRun: () => void; outcome: Outcome; progress?: string; label?: string }) {
  const editing = useStepEditing();
  const [problem, setProblem] = useState<string>();
  const s = useStyles();
  if (editing) {
    return (
      <>
        <div className={s.row}>
          <Button appearance="primary" onClick={() => setProblem(editing.save())}>
            {t("recipe.step.save")}
          </Button>
          <Button onClick={editing.cancel}>{t("recipe.cancel")}</Button>
        </div>
        {problem && (
          <MessageBar intent="error">
            <MessageBarBody>{problem}</MessageBarBody>
          </MessageBar>
        )}
      </>
    );
  }
  const onRun = () => {
    const view = getView();
    if (isTool(view)) {
      markUsed(view);
      if (isRecording() && !isRecipeTool(view)) noteNotRecorded(t("recipe.obstacle.tool"));
    }
    props.onRun();
  };
  return (
    <>
      <div>
        <Button appearance="primary" disabled={props.busy || props.disabled} onClick={onRun}>
          {props.busy ? <Spinner size="tiny" label={props.progress || t("common.running")} /> : (props.label ?? t("common.run"))}
        </Button>
      </div>
      {props.outcome && (
        <MessageBar intent={props.outcome.kind === "error" ? "error" : props.outcome.kind === "success" ? "success" : "info"}>
          <MessageBarBody>{props.outcome.text}</MessageBarBody>
        </MessageBar>
      )}
    </>
  );
}

export function Description({ text }: { text: string }) {
  const s = useStyles();
  return (
    <Text size={200} className={s.description}>
      {text}
    </Text>
  );
}

/** "Intero foglio" al posto dell'intervallo. */
export function WholeSheet({ checked, onChange }: { checked: boolean; onChange: (v: boolean) => void }) {
  if (useStepEditing()) return null;
  return <Checkbox label={t("common.wholeSheet")} checked={checked} onChange={(_, d) => onChange(!!d.checked)} />;
}

/** "Ignora le celle nascoste": disattivata dove Excel non sa dire quali celle sono visibili. */
export function IgnoreHidden({ checked, onChange }: { checked: boolean; onChange: (v: boolean) => void }) {
  const supported = canSkipHidden();
  return (
    <Checkbox label={t("common.ignoreHidden")} disabled={!supported} checked={supported && checked} onChange={(_, d) => onChange(!!d.checked)} />
  );
}

/** Numero intero con limiti, equivalente di casella di testo + SpinButton delle maschere ESK. */
export function NumberField(props: { label: string; value: number; min: number; max: number; disabled?: boolean; onChange: (v: number) => void }) {
  return (
    <Field label={props.label}>
      <SpinButton
        value={props.value}
        min={props.min}
        max={props.max}
        disabled={props.disabled}
        style={{ width: "100px" }}
        onChange={(_, d) => {
          const v = d.value ?? parseInt(d.displayValue ?? "", 10);
          if (Number.isFinite(v)) props.onChange(Math.min(props.max, Math.max(props.min, Math.round(v))));
        }}
      />
    </Field>
  );
}
