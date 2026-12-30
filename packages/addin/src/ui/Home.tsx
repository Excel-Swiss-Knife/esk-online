import { useEffect, useState, useSyncExternalStore } from "react";
import { Button, Input, Text, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { clearRecents, loadFavorites, loadRecents, setView, toggleFavorite, type Category, type ToolId } from "../store";
import { isBetaCode } from "../channel";
import { BetaOffer } from "./BetaOffer";
import { RecipeList } from "./RecipeViews";
import { getRecording, subscribeRecording } from "../recording";
import { loadRecipes } from "../recipes";
import { CATEGORIES, TOOLS, type ToolInfo } from "./registry";
import { useStyles } from "./common";

/** Quanti strumenti mostrare tra gli ultimi usati, come in ESK desktop. */
const RECENT_COUNT = 5;

const useHomeStyles = makeStyles({
  row: { display: "flex", alignItems: "center" },
  heading: { display: "flex", alignItems: "center", justifyContent: "space-between" },
  star: { flexShrink: 0, color: tokens.colorNeutralForeground3 },
  starOn: { color: tokens.colorPaletteMarigoldBackground3 },
  tool: {
    flexGrow: 1,
    minWidth: 0,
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

function contains(text: string, query: string): boolean {
  const hay = fold(text);
  return fold(query).split(/\s+/).every((w) => hay.includes(w));
}

const matches = (tool: ToolInfo, query: string) => contains(`${t(`tool.${tool.id}`)} ${t(`short.${tool.id}`)} ${t(`keywords.${tool.id}`)}`, query);

function Star({ on }: { on: boolean }) {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill={on ? "currentColor" : "none"} stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" aria-hidden>
      <path d="M8 1.6l1.95 4.02 4.4.62-3.2 3.08.78 4.38L8 11.6l-3.93 2.1.78-4.38-3.2-3.08 4.4-.62z" />
    </svg>
  );
}

const byIds = (ids: ToolId[]) => ids.map((id) => TOOLS.find((x) => x.id === id)).filter((x) => x !== undefined);

/** Elenco degli strumenti, tutti o di una categoria. La ricerca guarda sempre in tutti. */
export function Home({ category }: { category?: Category }) {
  const s = useStyles();
  const hs = useHomeStyles();
  const recording = useSyncExternalStore(subscribeRecording, getRecording);
  const [query, setQuery] = useState("");
  const [betaCode, setBetaCode] = useState(false);
  useEffect(() => {
    let current = true;
    void isBetaCode(query).then((ok) => current && setBetaCode(ok));
    return () => {
      current = false;
    };
  }, [query]);
  const [favorites, setFavorites] = useState(loadFavorites);
  const [recents, setRecents] = useState(loadRecents);
  const found = TOOLS.filter((x) => (query.trim() ? matches(x, query) : !category || x.category === category));
  const showOwn = !category && !query.trim();
  // Un preferito è già in cima: tra gli ultimi usati il posto va a un altro strumento
  const lastUsed = byIds(recents.filter((id) => !favorites.includes(id))).slice(0, RECENT_COUNT);

  const row = (x: ToolInfo, brief = false) => {
    const on = favorites.includes(x.id);
    const label = t(on ? "app.favorite.remove" : "app.favorite.add", { tool: t(`tool.${x.id}`) });
    return (
      <div key={x.id} className={hs.row}>
        <button type="button" className={hs.tool} title={brief ? t(`short.${x.id}`) : undefined} onClick={() => setView(x.id)}>
          <Text>{t(`tool.${x.id}`)}</Text>
          {!brief && (
            <Text size={200} className={hs.hint}>
              {t(`short.${x.id}`)}
            </Text>
          )}
        </button>
        <Button
          appearance="transparent"
          size="small"
          className={mergeClasses(hs.star, on && hs.starOn)}
          icon={<Star on={on} />}
          title={label}
          aria-label={label}
          aria-pressed={on}
          onClick={() => {
            toggleFavorite(x.id);
            setFavorites(loadFavorites());
          }}
        />
      </div>
    );
  };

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
      {!found.length && !loadRecipes().some((r) => contains(r.name, query)) && (betaCode ? <BetaOffer /> : <Text>{t("app.noTools")}</Text>)}
      {/* Mentre si registra servono gli strumenti */}
      {showOwn && !recording && <RecipeList />}
      {!!query.trim() && <RecipeList key={query} filter={(name) => contains(name, query)} />}
      {showOwn && (
        <div className={s.section}>
          <Text weight="semibold">{t("app.favorites")}</Text>
          {favorites.length ? byIds(favorites).map((x) => row(x, true)) : <Text size={200}>{t("app.favorites.empty")}</Text>}
        </div>
      )}
      {showOwn && lastUsed.length > 0 && (
        <div className={s.section}>
          <div className={hs.heading}>
            <Text weight="semibold">{t("app.recents")}</Text>
            <Button
              appearance="subtle"
              size="small"
              onClick={() => {
                clearRecents();
                setRecents([]);
              }}
            >
              {t("app.recents.clear")}
            </Button>
          </div>
          {lastUsed.map((x) => row(x, true))}
        </div>
      )}
      {CATEGORIES.map((c) => {
        const tools = found.filter((x) => x.category === c);
        if (!tools.length) return null;
        return (
          <div key={c} className={s.section}>
            {c !== category && <Text weight="semibold">{t(`app.cat.${c}`)}</Text>}
            {tools.map((x) => row(x))}
          </div>
        );
      })}
    </div>
  );
}
