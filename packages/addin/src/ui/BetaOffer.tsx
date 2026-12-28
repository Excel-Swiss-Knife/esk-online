import { useState } from "react";
import { Button, MessageBar, MessageBarBody, Text } from "@fluentui/react-components";
import { t } from "../i18n";
import { enterBeta } from "../channel";
import { useStyles } from "./common";

/** Compare al posto dei risultati quando nella ricerca si scrive il codice inviato a chi ha donato. */
export function BetaOffer() {
  const s = useStyles();
  const [state, setState] = useState<"ready" | "working" | "failed">("ready");
  return (
    <div className={s.section}>
      <Text weight="semibold">{t("beta.title")}</Text>
      <Text>{t("beta.text")}</Text>
      <Button
        appearance="primary"
        disabled={state === "working"}
        onClick={() => {
          setState("working");
          enterBeta().catch(() => setState("failed"));
        }}
      >
        {t("beta.enter")}
      </Button>
      {state === "failed" && (
        <MessageBar intent="error">
          <MessageBarBody>{t("beta.failed")}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
