import { useEffect, useMemo, useRef, useState } from "react";
import { Button, Checkbox, Dropdown, Field, Input, Option, Radio, RadioGroup, Text, Textarea, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import {
  SQL_DIALECTS,
  SQL_KINDS,
  analyzeSqlColumns,
  cleanColumnNames,
  cleanTableName,
  generateSql,
  invalidColumnNames,
  parseSqlPreset,
  rectText,
  serializeSqlPreset,
  suggestTableName,
  suggestedLength,
  type SqlColumnInfo,
  type SqlDialect,
  type SqlKind,
  type SqlOptions,
  type SqlTableMode,
} from "@esk/core";
import { loadWholeGrid } from "../excel/grid";
import type { TargetRange } from "../excel/range";
import { getLanguage, t } from "../i18n";
import { LINKS } from "../links";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { copyText, download, readTextFile, toAnsi } from "./files";
import { PreviewPanel, usePreviewData } from "./Preview";

interface Form {
  dialect: SqlDialect;
  mode: SqlTableMode;
  separate: boolean;
  wholeSheet: boolean;
  ignoreHidden: boolean;
}
const DEFAULTS: Form = { dialect: "oracle", mode: "insert", separate: true, wholeSheet: false, ignoreHidden: false };
const DIALECT_NAMES: Record<SqlDialect, string> = { oracle: "Oracle", sqlserver: "SQL Server", access: "Access", mysql: "MySQL / MariaDB", postgresql: "PostgreSQL", sqlite: "SQLite" };
const MODES: SqlTableMode[] = ["insert", "empty", "create", "recreate"];
const PREVIEW_ROWS = 3;
/** Oltre questa lunghezza la casella di testo rallenterebbe il riquadro: si copia o si salva comunque tutto. */
const MAX_SHOWN = 50000;
const MAX_PROBLEMS = 5;

/** Ciò che l'utente ha cambiato rispetto a quanto proposto per una colonna. */
interface Change {
  include?: boolean;
  name?: string;
  kind?: SqlKind;
  length?: string;
}
interface Changes {
  /** Intervallo a cui si riferiscono: cambiandolo si riparte dai nomi proposti. */
  key: string;
  table?: string;
  columns: Record<number, Change>;
}
const NO_CHANGES: Changes = { key: "", columns: {} };

const useSqlStyles = makeStyles({
  columns: { maxHeight: "320px" },
  column: { display: "flex", flexDirection: "column", padding: `0 ${tokens.spacingHorizontalXS} ${tokens.spacingVerticalS}`, borderBottom: `1px solid ${tokens.colorNeutralStroke2}`, ":last-child": { borderBottom: "none" } },
  fields: { display: "flex", gap: tokens.spacingHorizontalXS },
  name: { flexGrow: 1, flexBasis: 0, minWidth: 0 },
  kind: { width: "112px", minWidth: "112px", flexShrink: 0 },
  length: { width: "56px", minWidth: 0, flexShrink: 0 },
  invalid: { backgroundColor: tokens.colorPaletteYellowBackground2 },
  buttons: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalS },
  code: { "& textarea": { fontFamily: tokens.fontFamilyMonospace, fontSize: tokens.fontSizeBase200, whiteSpace: "pre" } },
});

/** Le colonne come le vede l'utente: quelle ricavate dai dati con le sue modifiche. */
function withChanges(infos: SqlColumnInfo[], changes: Record<number, Change>) {
  const names = cleanColumnNames(infos.map((i) => i.header));
  return infos.map((info, index) => ({
    index,
    info,
    include: changes[index]?.include ?? !info.hidden,
    name: changes[index]?.name ?? names[index],
    kind: changes[index]?.kind ?? info.kind,
    length: changes[index]?.length ?? "",
  }));
}

const twoDigits = (n: number) => String(n).padStart(2, "0");
function fileName(): string {
  const d = new Date();
  return `sql_insert_script_${d.getFullYear()}${twoDigits(d.getMonth() + 1)}${twoDigits(d.getDate())}_${twoDigits(d.getHours())}${twoDigits(d.getMinutes())}${twoDigits(d.getSeconds())}.sql`;
}

function Result({ sql, dialect }: { sql: string; dialect: SqlDialect }) {
  const s = useStyles();
  const ss = useSqlStyles();
  const [note, setNote] = useState("");
  // SQL Server Management Studio riconosce UTF-8 solo dal BOM, che invece dà fastidio agli altri
  const save = () => download(fileName(), (dialect === "sqlserver" ? "\ufeff" : "") + sql, "application/sql");
  return (
    <div className={s.section}>
      <Field label={t("sql.code")}>
        <Textarea className={ss.code} readOnly rows={10} resize="vertical" value={sql.slice(0, MAX_SHOWN)} />
      </Field>
      {sql.length > MAX_SHOWN && <Description text={t("sql.truncated")} />}
      <div className={ss.buttons}>
        <Button appearance="primary" onClick={() => void copyText(sql).then((ok) => setNote(t(ok ? "sql.copied" : "sql.notCopied")))}>
          {t("sql.copy")}
        </Button>
        <Button onClick={save}>{t("sql.save")}</Button>
      </div>
      <Text size={200} role="status">
        {note}
      </Text>
    </div>
  );
}

export function SqlTool() {
  const s = useStyles();
  const ss = useSqlStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const file = useRef<HTMLInputElement>(null);
  const [o, setO] = useState<Form>(() => loadOptions("sql", DEFAULTS));
  useEffect(() => saveOptions("sql", o), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));
  const [all, setAll] = useState<Changes>(NO_CHANGES);
  const [note, setNote] = useState("");
  const [sql, setSql] = useState("");

  const { data } = usePreviewData(range.target, { wholeSheet: o.wholeSheet, ignoreHidden: o.ignoreHidden });
  const target = data?.target;
  const key = target ? `${target.sheet}!${target.row},${target.col},${target.cols}` : "";
  const changes = all.key === key ? all : NO_CHANGES;
  const change = (patch: Partial<Changes>) => {
    setNote("");
    setAll({ ...changes, ...patch, key });
  };
  const changeColumn = (i: number, patch: Change) => change({ columns: { ...changes.columns, [i]: { ...changes.columns[i], ...patch } } });

  const infos = useMemo(() => (data && data.target.rows > 1 ? analyzeSqlColumns(data.grid) : []), [data]);
  const columns = useMemo(() => withChanges(infos, changes.columns), [infos, changes.columns]);
  const table = changes.table ?? (target ? suggestTableName(target.sheet) : "");
  const included = columns.filter((c) => c.include);
  const invalid = new Set(invalidColumnNames(included.map((c) => c.name)).map((i) => included[i].index));
  const badTable = table !== cleanTableName(table);
  const creates = o.mode === "create" || o.mode === "recreate";

  const options = useMemo<SqlOptions>(
    () => ({ dialect: o.dialect, mode: o.mode, separate: o.separate, table, comment: `${t("sql.comment")} - ${LINKS.website.replace(/^https:\/\/|\/$/g, "")}` }),
    [o.dialect, o.mode, o.separate, table],
  );
  const problem = !data
    ? undefined
    : data.target.rows < 2
      ? t("sql.tooSmall")
      : !included.length
        ? t("sql.noColumns")
        : badTable
          ? t("sql.badTable")
          : invalid.size
            ? t("sql.badColumns")
            : undefined;
  const preview = useMemo(
    () => (data && infos.length && !problem ? generateSql(data.grid, columns.filter((c) => c.include), infos, { ...options, comment: undefined }, PREVIEW_ROWS) : null),
    [data, infos, columns, options, problem],
  );

  // Il codice già generato non vale più se cambia qualcosa
  const { setOutcome } = runner;
  useEffect(() => {
    setSql("");
    setOutcome(null);
  }, [data, columns, options, setOutcome]);

  const problemsText = (problems: { row: number; col: number; text: string }[], at: TargetRange) =>
    t("sql.problems", {
      count: problems.length,
      list: problems
        .slice(0, MAX_PROBLEMS)
        .map((p) => `${rectText({ row: at.row + p.row, col: at.col + p.col, rows: 1, cols: 1 })} (${p.text.slice(0, 30)})`)
        .join(", ") + (problems.length > MAX_PROBLEMS ? "…" : ""),
    });
  const summary: string[] = [];
  if (preview && data) {
    if (data.onlyRows === undefined) summary.push(t("sql.preview.rows", { count: preview.rows }));
    if (preview.emptyRows) summary.push(t("sql.emptyRows", { count: preview.emptyRows }));
    if (preview.errors) summary.push(t("sql.errors", { count: preview.errors }));
    if (preview.problems.length) summary.push(problemsText(preview.problems, data.target));
  }

  const ready = !!data && !problem && (o.wholeSheet || data.target === range.target);
  const onRun = () =>
    runner.run(async () => {
      if (!target) return { kind: "error", text: t("common.noRange") };
      setSql("");
      const grid = await loadWholeGrid(target, o.ignoreHidden);
      // Tipi e lunghezze proposti si ricavano da tutte le righe, non solo da quelle dell'anteprima
      const whole = analyzeSqlColumns(grid);
      const kinds = withChanges(whole, changes.columns).map((c) => c.kind);
      const r = generateSql(grid, included.map((c) => ({ ...c, kind: kinds[c.index] })), whole, options);
      if (r.problems.length) return { kind: "error", text: problemsText(r.problems, target) };
      if (!r.rows) return { kind: "error", text: t("sql.noRows") };
      setSql(r.sql);
      const parts = [t("sql.done", { count: r.rows })];
      if (r.emptyRows) parts.push(t("sql.emptyRows", { count: r.emptyRows }));
      if (r.errors) parts.push(t("sql.errors", { count: r.errors }));
      return { kind: "success", text: parts.join(" ") };
    });

  const fixNames = () => {
    const names = cleanColumnNames(included.map((c) => c.name));
    const fixed = { ...changes.columns };
    included.forEach((c, i) => (fixed[c.index] = { ...fixed[c.index], name: names[i] }));
    change({ table: cleanTableName(table), columns: fixed });
  };

  const savePreset = () => {
    const preset = { table, columns: columns.map((c) => ({ position: c.index + 1, include: c.include, name: c.name, kind: c.kind, length: c.length || (c.kind === "text" ? String(suggestedLength(c.info.maxLength)) : "") })) };
    download(`${table}.cpr`, toAnsi(serializeSqlPreset(preset, getLanguage() === "en")), "text/plain");
  };
  const loadPreset = async (f: File) => {
    const preset = parseSqlPreset(await readTextFile(f));
    if (!preset) return setNote(t("sql.preset.bad"));
    const loaded = preset.columns.filter((c) => c.position >= 1 && c.position <= columns.length);
    change({ table: preset.table, columns: Object.fromEntries(loaded.map(({ position, include, name, kind, length }) => [position - 1, { include, name, kind, length }])) });
    setNote(t("sql.preset.loaded", { count: loaded.length }));
  };

  const excluded = columns.length - included.length;
  return (
    <div className={s.form}>
      <Description text={t("sql.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <Description text={t("sql.rangeHint")} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />

      <div className={s.section}>
        <Field label={t("sql.dialect")}>
          <Dropdown value={DIALECT_NAMES[o.dialect]} selectedOptions={[o.dialect]} onOptionSelect={(_, d) => set({ dialect: d.optionValue as SqlDialect })}>
            {SQL_DIALECTS.map((x) => (
              <Option key={x} value={x}>
                {DIALECT_NAMES[x]}
              </Option>
            ))}
          </Dropdown>
        </Field>
        <Field label={t("sql.table")}>
          <Input className={mergeClasses(badTable && ss.invalid)} value={table} disabled={!target} onChange={(_, d) => change({ table: d.value })} />
        </Field>
      </div>

      {columns.length > 0 && (
        <div className={s.section}>
          <Text weight="semibold">{t("sql.columns")}</Text>
          <Checkbox
            label={t("sql.allColumns")}
            checked={!excluded ? true : included.length ? "mixed" : false}
            onChange={() => change({ columns: Object.fromEntries(columns.map((c) => [c.index, { ...changes.columns[c.index], include: excluded > 0 }])) })}
          />
          <div className={mergeClasses(s.list, ss.columns)}>
            {columns.map((c) => (
              <div key={c.index} className={ss.column}>
                <Checkbox label={c.info.header} checked={c.include} onChange={(_, d) => changeColumn(c.index, { include: !!d.checked })} />
                {c.include && (
                  <div className={ss.fields}>
                    <Input
                      size="small"
                      className={mergeClasses(ss.name, invalid.has(c.index) && ss.invalid)}
                      aria-label={t("sql.columnName", { name: c.info.header })}
                      aria-invalid={invalid.has(c.index)}
                      input={{ style: { minWidth: 0, width: "100%" } }}
                      value={c.name}
                      onChange={(_, d) => changeColumn(c.index, { name: d.value })}
                    />
                    <Dropdown
                      size="small"
                      className={ss.kind}
                      aria-label={t("sql.columnKind", { name: c.info.header })}
                      value={t(`sql.kind.${c.kind}`)}
                      selectedOptions={[c.kind]}
                      onOptionSelect={(_, d) => changeColumn(c.index, { kind: d.optionValue as SqlKind, length: "" })}
                    >
                      {SQL_KINDS.map((k) => (
                        <Option key={k} value={k}>
                          {t(`sql.kind.${k}`)}
                        </Option>
                      ))}
                    </Dropdown>
                    {creates && (c.kind === "text" || c.kind === "number") && (
                      <Input
                        size="small"
                        className={ss.length}
                        input={{ style: { minWidth: 0, width: "100%" } }}
                        aria-label={t("sql.columnLength", { name: c.info.header })}
                        title={t("sql.lengthHint")}
                        placeholder={c.kind === "text" ? String(suggestedLength(c.info.maxLength)) : "10,2"}
                        value={c.length}
                        onChange={(_, d) => changeColumn(c.index, { length: d.value.replace(/[^\d,]/g, "") })}
                      />
                    )}
                  </div>
                )}
              </div>
            ))}
          </div>
          <div className={ss.buttons}>
            {(badTable || invalid.size > 0) && (
              <Button size="small" appearance="primary" onClick={fixNames}>
                {t("sql.fixNames")}
              </Button>
            )}
            <Button size="small" onClick={() => file.current?.click()}>
              {t("sql.preset.load")}
            </Button>
            <Button size="small" disabled={badTable || !table} onClick={savePreset}>
              {t("sql.preset.save")}
            </Button>
            <Button size="small" disabled={changes === NO_CHANGES} onClick={() => setAll(NO_CHANGES)}>
              {t("sql.reset")}
            </Button>
          </div>
          <input
            ref={file}
            type="file"
            accept=".cpr"
            hidden
            onChange={(e) => {
              const f = e.target.files?.[0];
              e.target.value = "";
              if (f) void loadPreset(f);
            }}
          />
          {note && <Text size={200}>{note}</Text>}
        </div>
      )}

      <div className={s.section}>
        <Field label={t("sql.mode")}>
          <RadioGroup value={o.mode} onChange={(_, d) => set({ mode: d.value as SqlTableMode })}>
            {MODES.map((x) => (
              <Radio key={x} value={x} label={t(`sql.mode.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
        <Checkbox label={t("sql.separate")} disabled={o.dialect === "access"} checked={o.separate || o.dialect === "access"} onChange={(_, d) => set({ separate: !!d.checked })} />
        {o.dialect === "access" && <Description text={t("sql.accessHint")} />}
        {o.dialect === "oracle" && !o.separate && <Description text={t("sql.oracleHint")} />}
      </div>

      <PreviewPanel data={data} code={preview ? preview.sql.trimEnd() : undefined} summary={summary} warning={!!preview?.problems.length} problem={problem} />
      <RunBar busy={runner.busy} disabled={!ready} onRun={onRun} outcome={runner.outcome} label={t("sql.run")} />
      {sql && <Result sql={sql} dialect={o.dialect} />}
    </div>
  );
}
