import type { MouseEvent } from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { LINKS } from "../links";
import { stopReminder, thankReminder } from "../reminder";
import { openOutside } from "./ExternalLink";

const useStyles = makeStyles({
  card: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalS,
    padding: tokens.spacingHorizontalM,
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
  },
  buttons: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalXS },
});

/** Promemoria che compare ogni tanto sotto il risultato di uno strumento. Non blocca nulla. */
export function DonateCard({ onClose }: { onClose: () => void }) {
  const s = useStyles();
  return (
    <div className={s.card} role="complementary" aria-label={t("donate.button")}>
      <Text weight="semibold">{t("donate.title")}</Text>
      <Text size={200}>{t("donate.text")}</Text>
      <div className={s.buttons}>
        <Button
          appearance="primary"
          size="small"
          as="a"
          href={LINKS.donate}
          target="_blank"
          rel="noopener noreferrer"
          onClick={(e: MouseEvent<HTMLElement>) => {
            thankReminder();
            openOutside(e, LINKS.donate);
            onClose();
          }}
        >
          {t("donate.button")}
        </Button>
        <Button size="small" onClick={onClose}>
          {t("donate.later")}
        </Button>
        <Button
          appearance="subtle"
          size="small"
          onClick={() => {
            stopReminder();
            onClose();
          }}
        >
          {t("donate.never")}
        </Button>
      </div>
    </div>
  );
}
