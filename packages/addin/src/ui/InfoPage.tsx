import { Text, makeStyles, tokens } from "@fluentui/react-components";
import { BUILD } from "../build";
import { t, type TextKey } from "../i18n";
import { LINKS } from "../links";
import { thankReminder } from "../reminder";
import { useStyles } from "./common";
import { ExternalLink } from "./ExternalLink";

const usePageStyles = makeStyles({
  data: { display: "grid", gridTemplateColumns: "auto 1fr", columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalS, margin: 0, "& dd": { margin: 0 } },
  label: { color: tokens.colorNeutralForeground3 },
  links: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: tokens.spacingVerticalS },
});

/** "AAAA-MM-GG" nel formato italiano. Senza orario, altrimenti il fuso potrebbe spostare il giorno. */
const formatDate = (iso: string) => new Date(`${iso}T00:00:00`).toLocaleDateString("it-IT", { day: "numeric", month: "long", year: "numeric" });

/** Informazioni sul programma, aperte dal pulsante della barra. */
export function InfoPage() {
  const s = useStyles();
  const ps = usePageStyles();
  const rows: [TextKey, string][] = [
    ["info.version", BUILD.version + (BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`)],
    ["info.date", formatDate(BUILD.date)],
    ["info.author", "Enrico Galli"],
  ];
  return (
    <div className={s.form}>
      <Text>{t("info.description")}</Text>
      <dl className={ps.data}>
        {rows.map(([label, value]) => [
          <dt key={label} className={ps.label}>
            {t(label)}
          </dt>,
          <dd key={`${label}.value`}>{value}</dd>,
        ])}
        <dt className={ps.label}>{t("info.license")}</dt>
        <dd>
          <ExternalLink href={LINKS.license}>GNU GPL 3.0</ExternalLink>
        </dd>
      </dl>
      <div className={`${s.section} ${ps.links}`}>
        <ExternalLink href={LINKS.contacts}>{t("info.contacts")}</ExternalLink>
        <ExternalLink href={LINKS.website}>{t("app.website")}</ExternalLink>
        <ExternalLink href={LINKS.donate} onOpen={thankReminder}>
          {t("donate.button")}
        </ExternalLink>
      </div>
      <Text size={200}>© 2017-{BUILD.date.slice(0, 4)} Enrico Galli</Text>
    </div>
  );
}
