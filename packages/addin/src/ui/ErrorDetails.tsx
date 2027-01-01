import { useState } from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { copyText } from "../clipboard";
import { t } from "../i18n";
import { LINKS } from "../links";
import { ExternalLink } from "./ExternalLink";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalS },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", gap: tokens.spacingHorizontalM },
  what: { fontSize: tokens.fontSizeBase200, lineHeight: tokens.lineHeightBase200, "& summary": { cursor: "pointer" }, "& p": { margin: `${tokens.spacingVerticalXS} 0` } },
  details: {
    margin: 0,
    padding: tokens.spacingHorizontalS,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    fontFamily: tokens.fontFamilyMonospace,
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
});

/** Sotto un errore imprevisto: i dettagli da copiare e dove segnalarlo. Lo stesso contenuto c'è in crash.ts, senza Fluent UI. */
export function ErrorDetails({ details }: { details: string }) {
  const s = useStyles();
  const [copied, setCopied] = useState<boolean>();
  const [open, setOpen] = useState(false);
  const copy = async () => {
    const ok = await copyText(details);
    setCopied(ok);
    if (!ok) setOpen(true);
  };
  return (
    <div className={s.root}>
      <Text size={200}>{t("error.report")}</Text>
      <div className={s.row}>
        <Button size="small" onClick={() => void copy()}>
          {t("error.copy")}
        </Button>
        <ExternalLink href={LINKS.contacts}>{t("error.contacts")}</ExternalLink>
      </div>
      <Text size={200} role="status">
        {copied !== undefined && t(copied ? "error.copied" : "error.notCopied")}
      </Text>
      <details className={s.what} open={open} onToggle={(e) => setOpen(e.currentTarget.open)}>
        <summary>{t("error.what")}</summary>
        <p>{t("error.privacy")}</p>
        <pre className={s.details}>{details}</pre>
      </details>
    </div>
  );
}
