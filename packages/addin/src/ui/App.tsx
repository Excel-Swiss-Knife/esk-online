import { Suspense, lazy, useEffect, useState } from "react";
import { Button, Link, MessageBar, MessageBarBody, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { BUILD } from "../build";
import { canLeaveBeta, leaveBeta } from "../channel";
import { getLastList, getNotice, getView, recipesHome, setView, subscribeView, type ListId, type Notice, type ViewId } from "../store";
import { subscribeReminder, thankReminder } from "../reminder";
import { LINKS } from "../links";
import { DonateCard } from "./DonateCard";
import { ErrorDetails } from "./ErrorDetails";
import { ExternalLink } from "./ExternalLink";
import { Home } from "./Home";
import { InfoPage } from "./InfoPage";
import { NewsBar } from "./NewsBar";
import { RecipeEditView, RecipeRunView, RecordView, RecordingBar } from "./RecipeViews";
import { openedRecipe } from "../recipes";
import { CATEGORIES, TOOLS } from "./registry";
import { startNews } from "../whatsNew";

// Serve solo nel browser: Excel non scarica né la pagina né i suoi caratteri
const InstallPage = lazy(() => import("./InstallPage"));

const useStyles = makeStyles({
  root: { padding: tokens.spacingHorizontalM, display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  header: { display: "flex", alignItems: "baseline", justifyContent: "space-between" },
  footer: {
    display: "flex",
    alignItems: "baseline",
    flexWrap: "wrap",
    gap: tokens.spacingHorizontalL,
    paddingTop: tokens.spacingVerticalM,
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  back: { alignSelf: "flex-start", marginLeft: "-8px" },
});

function listTitle(list: ListId): string {
  if (list === "favorites") return t("app.favorites");
  if (list === "recipes") return t("recipe.title");
  const category = CATEGORIES.find((c) => list === `category-${c}`);
  return t(category ? `app.cat.${category}` : "app.tools");
}

function BackButton({ to }: { to: ListId }) {
  return (
    <Button className={useStyles().back} appearance="subtle" size="small" onClick={() => setView(to)}>
      ← {listTitle(to)}
    </Button>
  );
}

export function App({ inExcel }: { inExcel: boolean }) {
  const s = useStyles();
  const [{ view, notice }, setScreen] = useState<{ view: ViewId; notice: Notice | null }>({ view: getView(), notice: getNotice() });
  const [reminder, setReminder] = useState(false);
  useEffect(
    () =>
      subscribeView((view, notice) => {
        setScreen({ view, notice });
        setReminder(false);
      }),
    [],
  );
  useEffect(() => subscribeReminder(() => setReminder(true)), []);
  useEffect(() => {
    if (inExcel) startNews();
  }, [inExcel]);

  if (!inExcel) {
    return (
      <Suspense fallback={null}>
        <InstallPage />
      </Suspense>
    );
  }

  const message = notice && (
    <>
      <MessageBar intent={notice.details ? "error" : "info"}>
        <MessageBarBody>{notice.text}</MessageBarBody>
      </MessageBar>
      {notice.details && <ErrorDetails key={notice.details} details={notice.details} />}
    </>
  );
  if (view === "info") {
    return (
      <div className={s.root}>
        <BackButton to={getLastList()} />
        <Text size={500} weight="semibold">
          {BUILD.name}
        </Text>
        {message}
        <InfoPage />
      </div>
    );
  }
  if (view === "record" || view === "recipe" || view === "recipeEdit") {
    return (
      <div className={s.root}>
        <BackButton to={recipesHome()} />
        <Text size={400} weight="semibold">
          {view === "recipe" ? openedRecipe()?.name : t(view === "record" ? "recipe.record.title" : "recipe.edit.title")}
        </Text>
        {message}
        <div key={view}>{view === "record" ? <RecordView /> : view === "recipe" ? <RecipeRunView /> : <RecipeEditView />}</div>
        {reminder && <DonateCard onClose={() => setReminder(false)} />}
      </div>
    );
  }
  const tool = TOOLS.find((x) => x.id === view);
  if (!tool) {
    const list = view as ListId;
    const isHome = list === "home";
    const website = <ExternalLink href={LINKS.website}>{t("app.website")}</ExternalLink>;
    return (
      <div className={s.root}>
        {!isHome && <BackButton to="home" />}
        <div className={s.header}>
          <Text size={500} weight="semibold">
            {isHome ? t("app.title") : listTitle(list)}
          </Text>
          {/* L'elenco è lungo: in fondo il sito non lo troverebbe nessuno */}
          {isHome && website}
        </div>
        <NewsBar />
        <RecordingBar />
        {message}
        {/* key: passando da un elenco all'altro la ricerca riparte vuota */}
        <Home key={list} list={list} />
        <div className={s.footer}>
          {website}
          <ExternalLink href={LINKS.donate} onOpen={thankReminder}>
            {t("donate.button")}
          </ExternalLink>
          <Link as="button" onClick={() => setView("info")}>
            {t("info.title")}
          </Link>
        </div>
        <Text size={200}>{t("app.version", { version: BUILD.version + (BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`) })}</Text>
        {canLeaveBeta() && (
          <Button className={s.back} appearance="subtle" size="small" onClick={leaveBeta}>
            {t("error.leaveBeta")}
          </Button>
        )}
      </div>
    );
  }
  const supported = !tool.minApi || Office.context.requirements.isSetSupported("ExcelApi", tool.minApi);
  return (
    <div className={s.root}>
      <BackButton to={getLastList()} />
      <Text size={400} weight="semibold">
        {t(`tool.${tool.id}`)}
      </Text>
      <RecordingBar />
      {message}
      {/* key: ogni strumento riparte pulito quando se ne sceglie un altro */}
      <div key={tool.id}>{supported ? tool.render() : <Text>{t("app.unsupported")}</Text>}</div>
      {reminder && <DonateCard onClose={() => setReminder(false)} />}
    </div>
  );
}
