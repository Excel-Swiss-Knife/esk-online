import { useEffect, useState } from "react";
import { Button, Field, Text, Textarea, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { Description, useStyles } from "./common";
import { copyText } from "../clipboard";

/** Oltre questa lunghezza la casella di testo rallenterebbe il riquadro: si copia o si salva comunque tutto. */
const MAX_SHOWN = 50000;

const useResultStyles = makeStyles({
  buttons: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalS },
  code: { "& textarea": { fontFamily: tokens.fontFamilyMonospace, fontSize: tokens.fontSizeBase200, whiteSpace: "pre" } },
});

/** Testo generato da uno strumento, da copiare o da salvare in un file. */
export function TextResult({ label, text, saveLabel, onSave }: { label: string; text: string; saveLabel: string; onSave: () => void }) {
  const s = useStyles();
  const rs = useResultStyles();
  const [note, setNote] = useState("");
  useEffect(() => setNote(""), [text]);
  return (
    <div className={s.section}>
      <Field label={label}>
        <Textarea className={rs.code} readOnly rows={10} resize="vertical" value={text.slice(0, MAX_SHOWN)} />
      </Field>
      {text.length > MAX_SHOWN && <Description text={t("textResult.truncated")} />}
      <div className={rs.buttons}>
        <Button appearance="primary" onClick={() => void copyText(text).then((ok) => setNote(t(ok ? "textResult.copied" : "textResult.notCopied")))}>
          {t("textResult.copy")}
        </Button>
        <Button onClick={onSave}>{saveLabel}</Button>
      </div>
      <Text size={200} role="status">
        {note}
      </Text>
    </div>
  );
}
