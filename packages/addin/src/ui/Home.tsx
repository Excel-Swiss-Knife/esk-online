import { useState } from "react";
import { Input, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { setView, type Category } from "../store";
import { CATEGORIES, TOOLS, type ToolInfo } from "./registry";
import { useStyles } from "./common";

const useHomeStyles = makeStyles({
  tool: {
    display: "flex",
    flexDirection: "column",
    textAlign: "left",
    padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`,
    border: "none",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: "transparent",
    color: tokens.colorNeutralForeground1,
    cursor: "pointer",
    fontFamily: "inherit",
    ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover },
    ":focus-visible": { outline: `2px solid ${tokens.colorStrokeFocus2}` },
  },
  hint: { color: tokens.colorNeutralForeground3 },
});

const fold = (s: string) => s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();

function matches(tool: ToolInfo, query: string): boolean {
  const hay = fold(`${t(`tool.${tool.id}`)} ${t(`short.${tool.id}`)} ${tool.keywords}`);
  return fold(query).split(/\s+/).every((w) => hay.includes(w));
}

/** Elenco degli strumenti, tutti o di una categoria. La ricerca guarda sempre in tutti. */
export function Home({ category }: { category?: Category }) {
  const s = useStyles();
  const hs = useHomeStyles();
  const [query, setQuery] = useState("");
  const found = TOOLS.filter((x) => (query.trim() ? matches(x, query) : !category || x.category === category));
  return (
    <div className={s.form}>
      <Input
        autoFocus
        aria-label={t("app.search")}
        placeholder={t("app.search")}
        value={query}
        onChange={(_, d) => setQuery(d.value)}
        onKeyDown={(e) => e.key === "Enter" && found.length > 0 && setView(found[0].id)}
      />
      {!found.length && <Text>{t("app.noTools")}</Text>}
      {CATEGORIES.map((c) => {
        const tools = found.filter((x) => x.category === c);
        if (!tools.length) return null;
        return (
          <div key={c} className={s.section}>
            {c !== category && <Text weight="semibold">{t(`app.cat.${c}`)}</Text>}
            {tools.map((x) => (
              <button key={x.id} type="button" className={hs.tool} onClick={() => setView(x.id)}>
                <Text>{t(`tool.${x.id}`)}</Text>
                <Text size={200} className={hs.hint}>
                  {t(`short.${x.id}`)}
                </Text>
              </button>
            ))}
          </div>
        );
      })}
    </div>
  );
}
