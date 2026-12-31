/** Schermate delle Ricette: elenco, avvio della registrazione, uso e modifica. */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type ReactNode } from "react";
import { Button, Checkbox, Dropdown, Field, Input, MessageBar, MessageBarBody, Option, Radio, RadioGroup, Text, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import { columnText, parseColumns, refKey, simulateRecipe, stepObstacle, type ColumnRef, type Recipe, type RecipeStep } from "@esk/core";
import { errorMessage, explain, placeName } from "../excel/errors";
import { loadRecipeInput, oneUndo, recipeTable, rowsBelow, runRecipe, tableAt, tableHeaders, type TableAnchor } from "../excel/recipes";
import { fullAddress, onSelectionChanged, usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { t } from "../i18n";
import { cancelRecording, dropLastStep, finishRecording, getRecording, startRecording, subscribeRecording } from "../recording";
import { deleteRecipe, duplicateRecipe, freeRecipeName, importRecipes, loadRecipes, openRecipe, openedRecipe, recipesFile, saveRecipe } from "../recipes";
import { editOptions, getEditedOptions, recipesHome, setView, stopEditingOptions } from "../store";
import { Description, RangeField, RunBar, StepEditing, WholeSheet, useRunner, useStyles, useTargetRange } from "./common";
import { download, readTextFile } from "./files";
import { PreviewPanel, useLive } from "./Preview";
import { TOOLS } from "./registry";
import { describeOptions, describePlace, problemText } from "./recipeText";

const useRecipeStyles = makeStyles({
  buttons: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalXS },
  step: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "flex-start", paddingBottom: tokens.spacingVerticalXS, borderBottom: `1px solid ${tokens.colorNeutralStroke3}` },
  number: { color: tokens.colorBrandForeground1, fontWeight: tokens.fontWeightSemibold, minWidth: "16px" },
  body: { flexGrow: 1, minWidth: 0, display: "flex", flexDirection: "column", overflowWrap: "anywhere" },
  off: { opacity: 0.55 },
  icon: { minWidth: "28px" },
  hint: { color: tokens.colorNeutralForeground3 },
  recording: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalXS, padding: tokens.spacingHorizontalS, borderRadius: tokens.borderRadiusMedium, backgroundColor: tokens.colorPaletteRedBackground1, border: `1px solid ${tokens.colorPaletteRedBorder1}` },
  dot: { display: "inline-block", width: "10px", height: "10px", borderRadius: "50%", backgroundColor: tokens.colorPaletteRedBackground3, marginRight: tokens.spacingHorizontalXS },
  open: { textAlign: "left", padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`, border: "none", borderRadius: tokens.borderRadiusMedium, backgroundColor: "transparent", color: tokens.colorNeutralForeground1, cursor: "pointer", fontFamily: "inherit", display: "flex", flexDirection: "column", overflowWrap: "anywhere", ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover }, ":focus-visible": { outline: `2px solid ${tokens.colorStrokeFocus2}` } },
});

const toolName = (step: RecipeStep) => t(`tool.${step.tool}`);
const countSteps = (n: number) => t(n === 1 ? "recipe.steps.one" : "recipe.steps", { count: n });

function Note({ intent, children }: { intent: "success" | "error" | "warning" | "info"; children: ReactNode }) {
  return (
    <MessageBar intent={intent}>
      <MessageBarBody>{children}</MessageBarBody>
    </MessageBar>
  );
}

function StepText({ step, index, action, children }: { step: RecipeStep; index: number; action?: ReactNode; children?: ReactNode }) {
  const rs = useRecipeStyles();
  return (
    <div className={rs.step}>
      <span className={rs.number}>{index + 1}</span>
      <div className={rs.body}>
        <div className={mergeClasses(rs.body, step.off && rs.off)}>
          <Text>{toolName(step)}</Text>
          <Text size={200} className={rs.hint}>
            {describePlace(step)}
          </Text>
          {describeOptions(step) && (
            <Text size={200} className={rs.hint}>
              {describeOptions(step)}
            </Text>
          )}
        </div>
        {children}
      </div>
      {action}
    </div>
  );
}

/** Sezione delle Ricette, nella schermata iniziale o da sola (untitled: il titolo è già quello della schermata). Con una ricerca mostra solo quelle trovate. */
export function RecipeList({ filter, untitled }: { filter?: (name: string) => boolean; untitled?: boolean }) {
  const s = useStyles();
  const rs = useRecipeStyles();
  const [recipes, setRecipes] = useState(loadRecipes);
  const [message, setMessage] = useState<{ intent: "success" | "error"; text: string } | null>(null);
  const file = useRef<HTMLInputElement>(null);
  const shown = filter ? recipes.filter((r) => filter(r.name)) : recipes;
  if (filter && !shown.length) return null;

  const onFile = async (f: File) => {
    const r = importRecipes(await readTextFile(f));
    setRecipes(loadRecipes());
    setMessage("count" in r ? { intent: "success", text: t("recipe.imported", { count: r.count }) } : { intent: "error", text: t(`recipe.import.${r.reason}`) });
  };

  return (
    <div className={s.section}>
      {!untitled && <Text weight="semibold">{t("recipe.title")}</Text>}
      {!recipes.length && <Text size={200}>{t("recipe.empty")}</Text>}
      {shown.map((r) => (
        <button key={r.id} type="button" className={rs.open} onClick={() => openRecipe(r.id)}>
          <Text>{r.name}</Text>
          <Text size={200} className={rs.hint}>
            {countSteps(r.steps.filter((x) => !x.off).length)}
          </Text>
        </button>
      ))}
      {!filter && (
        <div className={rs.buttons}>
          <Button size="small" onClick={() => setView("record")}>
            {t("recipe.record")}
          </Button>
          <Button size="small" onClick={() => file.current?.click()}>
            {t("recipe.import")}
          </Button>
          {recipes.length > 0 && (
            <Button
              size="small"
              onClick={() => {
                const f = recipesFile(recipes, t("recipe.fileName"));
                download(f.name, f.text, "application/json");
              }}
            >
              {t("recipe.exportAll")}
            </Button>
          )}
        </div>
      )}
      {message && <Note intent={message.intent}>{message.text}</Note>}
      <input
        ref={file}
        type="file"
        accept=".json"
        hidden
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = "";
          if (f) void onFile(f);
        }}
      />
    </div>
  );
}

/** Avviso mentre si registra, sopra ogni schermata. */
export function RecordingBar() {
  const rs = useRecipeStyles();
  const rec = useSyncExternalStore(subscribeRecording, getRecording);
  const [failed, setFailed] = useState(false);
  if (!rec) return null;
  const last = rec.steps[rec.steps.length - 1];
  const finish = () => {
    const recipe = finishRecording();
    if (recipe) openRecipe(recipe.id, "recipeEdit");
    else setFailed(true);
  };
  return (
    <div className={rs.recording} role="status">
      <Text weight="semibold">
        <span className={rs.dot} />
        {t("recipe.recording")} {countSteps(rec.steps.length)}
      </Text>
      {last ? (
        <Text size={200}>
          {t("recipe.record.last")} {toolName(last)}. {describePlace(last)}
        </Text>
      ) : (
        <Text size={200}>{t("recipe.record.how")}</Text>
      )}
      {rec.note && <Note intent="warning">{rec.note}</Note>}
      {failed && <Note intent="error">{t("recipe.import.storage")}</Note>}
      <div className={rs.buttons}>
        <Button size="small" appearance="primary" disabled={!last} onClick={finish}>
          {t("recipe.record.finish")}
        </Button>
        {last && (
          <Button size="small" title={t("recipe.record.dropHint")} onClick={dropLastStep}>
            {t("recipe.record.drop")}
          </Button>
        )}
        <Button size="small" onClick={cancelRecording}>
          {t("recipe.record.cancel")}
        </Button>
      </div>
      {last && <Text size={200}>{t("recipe.record.dropHint")}</Text>}
    </div>
  );
}

/** Ricetta a cui aggiungere passaggi, scelta dalla schermata di modifica. */
let recordFor: Recipe | undefined;

export function RecordView() {
  const s = useStyles();
  const [base] = useState(() => recordFor);
  useEffect(() => {
    recordFor = undefined;
  }, []);
  const [wholeSheet, setWholeSheet] = useState(base?.wholeSheet ?? false);
  const [hasHeader, setHasHeader] = useState(base?.hasHeader ?? true);
  const [selection, setSelection] = useState(0);
  useEffect(() => onSelectionChanged(() => setSelection((v) => v + 1)), []);

  const { value } = useLive(async () => {
    const start = await recipeTable(wholeSheet);
    if (!start) return null;
    const anchor: TableAnchor = { sheet: start.sheet, row: start.row, col: start.col, wholeSheet };
    const table = await tableAt(anchor);
    if (!table) return null;
    return { anchor: { ...anchor, row: table.row, col: table.col }, table, headers: await tableHeaders(table), below: wholeSheet ? 0 : await rowsBelow(table) };
  }, [wholeSheet, selection]);

  const names = value?.headers.map((h, i) => h || `#${i + 1}`) ?? [];
  return (
    <div className={s.form}>
      <Description text={t("recipe.record.description")} />
      <Checkbox label={t("common.wholeSheet")} checked={wholeSheet} onChange={(_, d) => setWholeSheet(!!d.checked)} />
      <Checkbox label={t("recipe.hasHeader")} disabled={!!base} checked={hasHeader} onChange={(_, d) => setHasHeader(!!d.checked)} />
      <div className={s.section}>
        <Text weight="semibold">{t("recipe.table")}</Text>
        {value ? (
          <>
            <Text>{value.table.address}</Text>
            {hasHeader && <Text size={200}>{t("recipe.step.columns", { names: names.slice(0, 12).join("; ") + (names.length > 12 ? "…" : "") })}</Text>}
            {value.below > 0 && <Text size={200}>{t("recipe.below", { count: value.below })}</Text>}
          </>
        ) : (
          <Text size={200}>{t("recipe.noTable")}</Text>
        )}
      </div>
      <div>
        <Button
          appearance="primary"
          disabled={!value}
          onClick={() => {
            startRecording({ anchor: value!.anchor, hasHeader, base });
            setView("home");
          }}
        >
          {t("recipe.record.start")}
        </Button>
      </div>
    </div>
  );
}

export function RecipeRunView() {
  const s = useStyles();
  const rs = useRecipeStyles();
  const [recipe] = useState(openedRecipe);
  const range = useTargetRange();
  const runner = useRunner();
  const [wholeSheet, setWholeSheet] = useState(recipe?.wholeSheet ?? false);
  const [aliases, setAliases] = useState<Record<string, { ref: ColumnRef; to: string }>>({});
  const [progress, setProgress] = useState(0);
  const [deleting, setDeleting] = useState(false);
  const [copyFailed, setCopyFailed] = useState(false);
  const [done, setDone] = useState<{ table: string; wholeSheet: boolean } | null>(null);

  const { value, problem: loadProblem, refresh } = useLive(async () => {
    // Durante l'esecuzione il foglio cambia di continuo: l'anteprima si rifà alla fine
    if (!recipe || runner.busy) return null;
    const target = wholeSheet ? await usedRangeOfActiveSheet() : range.target;
    if (!target) return null;
    return { ...(await loadRecipeInput(target, recipe, wholeSheet)), below: wholeSheet ? 0 : await rowsBelow(target) };
  }, [recipe, range.target, wholeSheet, runner.busy]);
  const chosen = useMemo(() => Object.fromEntries(Object.entries(aliases).map(([k, v]) => [k, v.to])), [aliases]);
  const sim = useMemo(() => (recipe && value ? simulateRecipe(value.input, recipe, chosen) : null), [recipe, value, chosen]);
  if (!recipe) return <Text>{t("recipe.gone")}</Text>;

  const active = recipe.steps.filter((x) => !x.off);
  // Appena eseguita, la stessa tabella può non avere più le colonne di partenza: non è un problema da segnalare
  const justRun = !!done && done.wholeSheet === wholeSheet && (wholeSheet || (!!range.target && done.table === fullAddress(range.target)));
  const problem = sim?.problem;
  const summary = sim
    ? [
        [
          t("common.preview.changed", { count: sim.changed }),
          sim.removedRows && t("recipe.preview.rows", { count: sim.removedRows }),
          sim.removedCols && t("recipe.preview.cols", { count: sim.removedCols }),
          sim.addedCols && t("recipe.preview.added", { count: sim.addedCols }),
          sim.highlighted && t("recipe.preview.highlighted", { count: sim.highlighted }),
        ]
          .filter(Boolean)
          .join(" "),
        ...(sim.formulas ? [t("recipe.preview.formulas")] : []),
        ...(sim.lostFormulas ? [t("common.preview.lostFormulas", { count: sim.lostFormulas })] : []),
      ]
    : [];

  const onRun = () =>
    runner.run(async () => {
      const target: TargetRange | null = wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      setProgress(1);
      setDone(null);
      const undo = t(oneUndo() ? "recipe.undoOnce" : "recipe.undoMany");
      const r = await range.resizing(
        () => runRecipe(target, recipe, wholeSheet, chosen, setProgress),
        (_, x) => (wholeSheet ? null : x.table),
      );
      refresh();
      setDone({ table: fullAddress(r.table), wholeSheet });
      if (r.ok) return { kind: "success", text: `${t(r.steps === 1 ? "recipe.done.one" : "recipe.done", { count: r.steps })} ${undo}` };
      const failed = t("recipe.failed", { step: r.step + 1, tool: toolName(recipe.steps[r.step]), message: errorMessage(r.error).replace(/\.?\s*$/, ".") });
      const where = `${t("recipe.title")} ${r.step + 1}/${recipe.steps.length}: ${placeName(recipe.steps[r.step].tool)}`;
      return { kind: "error", details: explain(r.error, where).details, text: `${failed} ${r.done ? `${t("recipe.failed.done", { count: r.done })} ${undo}` : ""}` };
    });

  return (
    <div className={s.form}>
      <div className={rs.buttons}>
        <Button size="small" onClick={() => setView("recipeEdit")}>
          {t("recipe.edit")}
        </Button>
        <Button
          size="small"
          onClick={() => {
            const copy = duplicateRecipe(recipe);
            if (copy) openRecipe(copy.id, "recipeEdit");
            else setCopyFailed(true);
          }}
        >
          {t("recipe.duplicate")}
        </Button>
        <Button
          size="small"
          onClick={() => {
            const f = recipesFile([recipe], recipe.name);
            download(f.name, f.text, "application/json");
          }}
        >
          {t("recipe.export")}
        </Button>
        <Button size="small" onClick={() => setDeleting(true)}>
          {t("recipe.delete")}
        </Button>
      </div>
      {copyFailed && <Note intent="error">{t("recipe.import.storage")}</Note>}
      {deleting && (
        <Note intent="warning">
          <div className={s.form}>
            {t("recipe.delete.ask")}
            <div className={rs.buttons}>
              <Button
                size="small"
                onClick={() => {
                  deleteRecipe(recipe.id);
                  setView(recipesHome());
                }}
              >
                {t("recipe.delete.yes")}
              </Button>
              <Button size="small" onClick={() => setDeleting(false)}>
                {t("recipe.cancel")}
              </Button>
            </div>
          </div>
        </Note>
      )}

      <RangeField label={t("recipe.table")} state={range} disabled={wholeSheet} />
      <WholeSheet checked={wholeSheet} onChange={setWholeSheet} />
      {!!value?.below && <Text size={200}>{t("recipe.below", { count: value.below })}</Text>}
      {loadProblem && <Note intent="error">{loadProblem}</Note>}

      {problem && !justRun && <Note intent="warning">{`${problemText(problem, toolName(recipe.steps[problem.step]))} ${t("recipe.untouched")}`}</Note>}
      {problem?.kind === "missing" && !justRun && (
        <Field label={t("recipe.useInstead", { name: columnText(problem.ref) })}>
          <Dropdown
            placeholder={t("recipe.choose")}
            selectedOptions={[]}
            value=""
            onOptionSelect={(_, d) => d.optionValue && setAliases((prev) => ({ ...prev, [refKey(problem.ref)]: { ref: problem.ref, to: d.optionValue! } }))}
          >
            {problem.headers.map((h) => (
              <Option key={h} value={h}>
                {h}
              </Option>
            ))}
          </Dropdown>
        </Field>
      )}
      {Object.entries(aliases).map(([k, a]) => (
        <div key={k} className={s.row}>
          <Text className={s.grow}>
            {columnText(a.ref)} → {a.to}
          </Text>
          <Button size="small" onClick={() => setAliases(({ [k]: _, ...rest }) => rest)}>
            {t("recipe.undoChoice")}
          </Button>
        </div>
      ))}

      <div className={s.section}>
        <Text weight="semibold">{t("recipe.stepsTitle")}</Text>
        {recipe.steps.map((x, i) => (
          <StepText key={i} step={x} index={i}>
            <Text size={200} className={rs.hint}>
              {x.off ? t("recipe.step.isOff") : !justRun && sim?.counts[i] === 0 ? t("recipe.step.noEffect") : ""}
            </Text>
          </StepText>
        ))}
        {!active.length && <Text>{t("recipe.noSteps")}</Text>}
      </div>

      {sim && !problem && <PreviewPanel data={value?.data ?? null} table={sim.table} summary={summary} warning={sim.lostFormulas > 0} />}
      <RunBar
        busy={runner.busy}
        disabled={!value || !!problem || !active.length}
        onRun={onRun}
        outcome={runner.outcome}
        label={t("recipe.run")}
        progress={t("recipe.progress", { step: progress, count: active.length })}
      />
    </div>
  );
}

/** Colonne di un passaggio e opzioni nella maschera dello strumento. */
function StepEditor({ step, recipe, onSave, onCancel }: { step: RecipeStep; recipe: Recipe; onSave: (s: RecipeStep) => void; onCancel: () => void }) {
  const s = useStyles();
  const tool = TOOLS.find((x) => x.id === step.tool)!;
  const byKeys = step.tool === "duplicates" || step.tool === "deletePartial";
  const wholeTable = byKeys || step.tool === "deleteLines";
  const mustName = step.tool === "split" || step.tool === "joinColumns";
  const text = (refs?: ColumnRef[]) => refs?.map(columnText).join("; ") ?? "";
  const [some, setSome] = useState(mustName || !!step.columns);
  const [columns, setColumns] = useState(text(step.columns));
  const [keys, setKeys] = useState(text(step.keys));
  const [skipHeader, setSkipHeader] = useState(!!step.skipHeader);
  useEffect(() => stopEditingOptions, []);

  const save = (): string | undefined => {
    const { wholeSheet: _w, destination: _d, ...options } = { ...step.options, ...getEditedOptions() } as Record<string, unknown>;
    const obstacle = stepObstacle(step.tool, options, false);
    if (obstacle) return t(`recipe.obstacle.${obstacle}`);
    // Se il testo non è cambiato restano i riferimenti di prima: un'intestazione può contenere un punto e virgola
    const refs = (now: string, before?: ColumnRef[]) => (now === text(before) ? before : parseColumns(now));
    const cols = !wholeTable && some ? refs(columns, step.columns) : undefined;
    if (!wholeTable && some && !cols?.length) return t("recipe.step.noColumns");
    if (step.tool === "split" && cols?.length !== 1) return t("split.oneColumn");
    if (step.tool === "joinColumns" && (cols?.length ?? 0) < 2) return t("join.min.columns");
    const keyRefs = byKeys && keys.trim() ? refs(keys, step.keys) : undefined;
    onSave({
      tool: step.tool,
      options,
      ...(cols?.length ? { columns: cols } : {}),
      ...(keyRefs?.length ? { keys: keyRefs } : {}),
      ...(skipHeader ? { skipHeader } : {}),
      ...(step.off ? { off: true } : {}),
    });
    return undefined;
  };

  return (
    <div className={s.form}>
      <Text size={400} weight="semibold">
        {toolName(step)}
      </Text>
      {!wholeTable && (
        <>
          {!mustName && (
            <Field label={t("recipe.step.where")}>
              <RadioGroup value={some ? "some" : "all"} onChange={(_, d) => setSome(d.value === "some")}>
                <Radio value="all" label={t("recipe.step.table")} />
                <Radio value="some" label={t("recipe.step.some")} />
              </RadioGroup>
            </Field>
          )}
          {some && (
            <Field label={t("recipe.step.names")} hint={t("recipe.step.namesHint")}>
              <Input value={columns} onChange={(_, d) => setColumns(d.value)} />
            </Field>
          )}
        </>
      )}
      {byKeys && (
        <Field label={t(step.tool === "duplicates" ? "dup.columns" : "deletePartial.columns")} hint={`${t("recipe.step.keysHint")} ${t("recipe.step.namesHint")}`}>
          <Input value={keys} onChange={(_, d) => setKeys(d.value)} />
        </Field>
      )}
      {recipe.hasHeader && step.tool !== "deleteLines" && <Checkbox label={t("recipe.step.skipHeader")} checked={skipHeader} onChange={(_, d) => setSkipHeader(!!d.checked)} />}
      <div className={s.section}>
        <StepEditing.Provider value={{ save, cancel: onCancel }}>{tool.render()}</StepEditing.Provider>
      </div>
    </div>
  );
}

export function RecipeEditView() {
  const s = useStyles();
  const rs = useRecipeStyles();
  const [recipe, setRecipe] = useState(openedRecipe);
  const [name, setName] = useState(recipe?.name ?? "");
  const [editing, setEditing] = useState<number | null>(null);
  const [removed, setRemoved] = useState<{ step: RecipeStep; at: number } | null>(null);
  const [failed, setFailed] = useState(false);
  if (!recipe) return <Text>{t("recipe.gone")}</Text>;

  // Ogni modifica si salva subito: chiudere il riquadro o cambiare schermata non fa perdere nulla
  const change = (patch: Partial<Recipe>) => {
    const next = { ...recipe, ...patch };
    setRecipe(next);
    setFailed(!saveRecipe(next));
  };
  const setSteps = (steps: RecipeStep[]) => change({ steps });
  const { steps } = recipe;
  const replace = (i: number, step: RecipeStep) => setSteps(steps.map((x, k) => (k === i ? step : x)));

  if (editing !== null && steps[editing]) {
    return (
      <StepEditor
        step={steps[editing]}
        recipe={recipe}
        onCancel={() => setEditing(null)}
        onSave={(step) => {
          replace(editing, step);
          setEditing(null);
        }}
      />
    );
  }

  const swap = (i: number, j: number) => {
    const next = [...steps];
    [next[i], next[j]] = [next[j], next[i]];
    setSteps(next);
  };
  const commitName = () => {
    const wanted = name.trim() ? freeRecipeName(name.trim(), recipe.id) : recipe.name;
    setName(wanted);
    if (wanted !== recipe.name) change({ name: wanted });
  };

  return (
    <div className={s.form}>
      <Field label={t("recipe.name")}>
        <Input value={name} maxLength={100} onChange={(_, d) => setName(d.value)} onBlur={commitName} onKeyDown={(e) => e.key === "Enter" && commitName()} />
      </Field>
      <Checkbox label={t("recipe.hasHeader")} checked={recipe.hasHeader} onChange={(_, d) => change({ hasHeader: !!d.checked })} />
      <Checkbox label={t("recipe.wholeSheet")} checked={recipe.wholeSheet} onChange={(_, d) => change({ wholeSheet: !!d.checked })} />
      <div className={s.section}>
        <Text weight="semibold">{t("recipe.stepsTitle")}</Text>
        {steps.map((step, i) => (
          <StepText
            key={i}
            step={step}
            index={i}
            action={
              <Checkbox
                checked={!step.off}
                title={t("recipe.step.active")}
                aria-label={`${t("recipe.step.active")}: ${toolName(step)}`}
                onChange={(_, d) => {
                  const { off: _off, ...rest } = step;
                  replace(i, d.checked ? rest : { ...rest, off: true });
                }}
              />
            }
          >
            <div className={rs.buttons}>
              <Button
                size="small"
                onClick={() => {
                  editOptions(step.tool, step.options);
                  setEditing(i);
                }}
              >
                {t("recipe.edit")}
              </Button>
              <Button size="small" className={rs.icon} disabled={!i} title={t("recipe.step.up")} aria-label={t("recipe.step.up")} onClick={() => swap(i, i - 1)}>
                ↑
              </Button>
              <Button size="small" className={rs.icon} disabled={i === steps.length - 1} title={t("recipe.step.down")} aria-label={t("recipe.step.down")} onClick={() => swap(i, i + 1)}>
                ↓
              </Button>
              <Button
                size="small"
                className={rs.icon}
                title={t("recipe.step.remove")}
                aria-label={t("recipe.step.remove")}
                onClick={() => {
                  setRemoved({ step, at: i });
                  setSteps(steps.filter((_, k) => k !== i));
                }}
              >
                ✕
              </Button>
            </div>
          </StepText>
        ))}
        {!steps.length && <Text>{t("recipe.noSteps")}</Text>}
        {removed && (
          <div className={s.row}>
            <Text className={s.grow}>{t("recipe.step.removed")}</Text>
            <Button
              size="small"
              onClick={() => {
                setSteps([...steps.slice(0, removed.at), removed.step, ...steps.slice(removed.at)]);
                setRemoved(null);
              }}
            >
              {t("recipe.step.restore")}
            </Button>
          </div>
        )}
        <div>
          <Button
            size="small"
            onClick={() => {
              recordFor = recipe;
              setView("record");
            }}
          >
            {t("recipe.recordMore")}
          </Button>
        </div>
      </div>
      {failed ? <Note intent="error">{t("recipe.import.storage")}</Note> : <Text size={200}>{t("recipe.autosave")}</Text>}
      <div className={rs.buttons}>
        <Button appearance="primary" onClick={() => openRecipe(recipe.id)}>
          {t("recipe.use")}
        </Button>
      </div>
    </div>
  );
}
