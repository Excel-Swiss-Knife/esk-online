import { useState } from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { BUILD } from "../build";
import { LINKS } from "../links";
import { isNewsDue, markNewsSeen } from "../whatsNew";
import { ExternalLink } from "./ExternalLink";

const useStyles = makeStyles({
  // MessageBar qui occuperebbe tre righe: il riquadro è stretto
  bar: {
    display: "flex",
    alignItems: "flex-start",
    justifyContent: "space-between",
    gap: tokens.spacingHorizontalS,
    padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalXS} ${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  text: { paddingTop: tokens.spacingVerticalXXS },
  close: { minWidth: "24px", flexShrink: 0 },
});

/** Riga che compare negli elenchi dopo un aggiornamento e resta finché non la si chiude o non si aprono le novità. */
export function NewsBar() {
  const s = useStyles();
  const [due, setDue] = useState(isNewsDue);
  if (!due) return null;
  const close = () => {
    markNewsSeen();
    setDue(false);
  };
  return (
    <div className={s.bar} role="status">
      <Text size={200} className={s.text}>
        {t("news.updated", { version: BUILD.version })}{" "}
        <ExternalLink href={LINKS.news} onOpen={close}>
          {t("news.link")}
        </ExternalLink>
      </Text>
      <Button className={s.close} appearance="subtle" size="small" aria-label={t("news.close")} title={t("news.close")} onClick={close}>
        ✕
      </Button>
    </div>
  );
}
