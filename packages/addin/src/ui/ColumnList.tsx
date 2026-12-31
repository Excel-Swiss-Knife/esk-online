/** Elenco delle colonne dell'intervallo da spuntare, con filtro e "Tutte/Nessuna". */
import { useEffect, useRef, useState } from "react";
import { Checkbox, Input, Text } from "@fluentui/react-components";
import type { TargetRange } from "../excel/range";
import { listColumns } from "../excel/tools";
import { t } from "../i18n";
import { useStepEditing, useStyles } from "./common";

export function useColumnList(target: TargetRange | null, hasHeader: boolean, initiallyChecked = true) {
  const [columns, setColumns] = useState<string[]>([]);
  const [checked, setChecked] = useState<number[]>([]);

  // Se cambia solo il numero di righe, ad esempio dopo averne eliminate, le spunte restano
  const table = target && [target.sheet, target.row, target.col, target.cols, hasHeader].join("|");
  const listed = useRef<string | null>(null);

  // Si ricarica quando cambia l'intervallo o l'opzione intestazioni
  useEffect(() => {
    if (!target) {
      setColumns([]);
      listed.current = null;
      return;
    }
    let alive = true;
    listColumns(target, hasHeader)
      .then((names) => {
        if (!alive) return;
        setColumns(names);
        if (listed.current === table) return;
        listed.current = table;
        setChecked(initiallyChecked ? names.map((_, i) => i) : []);
      })
      .catch(() => alive && setColumns([]));
    return () => {
      alive = false;
    };
  }, [target, hasHeader]);

  return { columns, checked, setChecked };
}

export function ColumnList({ label, state }: { label: string; state: ReturnType<typeof useColumnList> }) {
  const s = useStyles();
  const { columns, checked, setChecked } = state;
  const [filter, setFilter] = useState("");
  if (useStepEditing()) return null;
  const visible = columns.map((name, i) => ({ name, i })).filter((c) => c.name.toLowerCase().includes(filter.toLowerCase()));
  return (
    <div className={s.section}>
      <Text weight="semibold">{label}</Text>
      {columns.length > 8 && <Input placeholder={t("dup.filter")} value={filter} onChange={(_, d) => setFilter(d.value)} />}
      <Checkbox
        label={t("dup.allNone")}
        checked={checked.length === columns.length && columns.length > 0 ? true : checked.length ? "mixed" : false}
        onChange={(_, d) => setChecked(d.checked ? columns.map((_, i) => i) : [])}
      />
      <div className={s.list}>
        {visible.map(({ name, i }) => (
          <Checkbox
            key={i}
            label={name}
            checked={checked.includes(i)}
            onChange={(_, d) => setChecked((prev) => (d.checked ? [...prev, i].sort((a, b) => a - b) : prev.filter((x) => x !== i)))}
          />
        ))}
      </div>
    </div>
  );
}
