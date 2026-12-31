import { Field, Select, Text, makeStyles, tokens } from "@fluentui/react-components";
import { BUILD } from "../build";
import { chooseLanguage, chosenLanguage, getLanguage, t, type Language, type TextKey } from "../i18n";
import { LAUNCHED, LINKS } from "../links";
import { thankReminder } from "../reminder";
import { useStyles } from "./common";
import { ExternalLink } from "./ExternalLink";

const usePageStyles = makeStyles({
  data: { display: "grid", gridTemplateColumns: "auto 1fr", columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalS, margin: 0, "& dd": { margin: 0 } },
  label: { color: tokens.colorNeutralForeground3 },
  links: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: tokens.spacingVerticalS },
});

/** "AAAA-MM-GG" per esteso, nella lingua del riquadro. Senza orario, altrimenti il fuso potrebbe spostare il giorno. */
const formatDate = (iso: string) => new Date(`${iso}T00:00:00`).toLocaleDateString(getLanguage(), { day: "numeric", month: "long", year: "numeric" });

/** Informazioni sul programma, aperte dal pulsante della barra. */
export function InfoPage() {
  const s = useStyles();
  const ps = usePageStyles();
  const rows: [TextKey, string][] = [
    ["info.version", BUILD.version + (BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`)],
    ["info.date", formatDate(BUILD.date)],
    ["info.author", "Enrico Galli"],
    ["info.compat", t("info.compat.value")],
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
          {", "}
          <ExternalLink href={LINKS.licenseException}>{t("info.license.exception")}</ExternalLink>
        </dd>
        <dt className={ps.label}>{t("info.source")}</dt>
        <dd>
          <ExternalLink href={LINKS.source}>GitHub</ExternalLink>
        </dd>
        <dt className={ps.label}>{t("info.thirdParty")}</dt>
        <dd>
          <ExternalLink href={LINKS.thirdParty}>{t("info.thirdParty.link")}</ExternalLink>
        </dd>
      </dl>
      <div className={`${s.section} ${ps.links}`}>
        <ExternalLink href={LINKS.contacts}>{t("info.contacts")}</ExternalLink>
        <ExternalLink href={LINKS.website}>{t("app.website")}</ExternalLink>
        {LAUNCHED && <ExternalLink href={LINKS.newsletter}>{t("info.newsletter")}</ExternalLink>}
        <ExternalLink href={LINKS.donate} onOpen={thankReminder}>
          {t("donate.button")}
        </ExternalLink>
      </div>
      <Field label={t("info.language")} hint={t("info.language.hint")} className={s.section}>
        <Select value={chosenLanguage() ?? ""} onChange={(_, d) => chooseLanguage((d.value || null) as Language | null)}>
          <option value="">{t("info.language.auto")}</option>
          <option value="it">Italiano</option>
          <option value="en">English</option>
        </Select>
      </Field>
      <Text size={200}>© 2017-{BUILD.date.slice(0, 4)} Enrico Galli</Text>
    </div>
  );
}
