import { useEffect, useState } from "react";
import { Button, Link, MessageBar, MessageBarBody, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { BUILD } from "../build";
import { getLastList, getView, setView, subscribeView, type ListId, type ViewId } from "../store";
import { subscribeReminder, thankReminder } from "../reminder";
import { LINKS } from "../links";
import { ContactsPage } from "./ContactsPage";
import { DonateCard } from "./DonateCard";
import { ExternalLink } from "./ExternalLink";
import { Home } from "./Home";
import { InstallPage } from "./InstallPage";
import { CATEGORIES, TOOLS } from "./registry";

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

function BackButton({ to }: { to: ListId }) {
  const category = CATEGORIES.find((c) => to === `category-${c}`);
  return (
    <Button className={useStyles().back} appearance="subtle" size="small" onClick={() => setView(to)}>
      ← {t(category ? `app.cat.${category}` : "app.tools")}
    </Button>
  );
}

export function App({ inExcel }: { inExcel: boolean }) {
  const s = useStyles();
  const [{ view, notice }, setScreen] = useState<{ view: ViewId; notice: string | null }>({ view: getView(), notice: null });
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

  if (!inExcel) return <InstallPage />;

  if (view === "contacts") {
    return (
      <div className={s.root}>
        <BackButton to="home" />
        <Text size={500} weight="semibold">
          {t("app.contacts")}
        </Text>
        <ContactsPage />
      </div>
    );
  }

  const tool = TOOLS.find((x) => x.id === view);
  if (!tool) {
    const category = CATEGORIES.find((c) => view === `category-${c}`);
    const contacts = (
      <Link as="button" onClick={() => setView("contacts")}>
        {t("app.contacts")}
      </Link>
    );
    return (
      <div className={s.root}>
        {category && <BackButton to="home" />}
        <div className={s.header}>
          <Text size={500} weight="semibold">
            {category ? t(`app.cat.${category}`) : t("app.title")}
          </Text>
          {/* L'elenco è lungo: in fondo i contatti non li troverebbe nessuno */}
          {!category && contacts}
        </div>
        {/* key: passando da un elenco all'altro la ricerca riparte vuota */}
        <Home key={view} category={category} />
        <div className={s.footer}>
          {contacts}
          <ExternalLink href={LINKS.donate} onOpen={thankReminder}>
            {t("donate.button")}
          </ExternalLink>
        </div>
        <Text size={200}>{t("app.version", { version: BUILD.version + (BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`) })}</Text>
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
      {notice && (
        <MessageBar intent="info">
          <MessageBarBody>{notice}</MessageBarBody>
        </MessageBar>
      )}
      {/* key: ogni strumento riparte pulito quando se ne sceglie un altro */}
      <div key={tool.id}>{supported ? tool.render() : <Text>{t("app.unsupported")}</Text>}</div>
      {reminder && <DonateCard onClose={() => setReminder(false)} />}
    </div>
  );
}
