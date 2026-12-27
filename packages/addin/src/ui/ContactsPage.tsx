import { useState } from "react";
import { Button, Checkbox, Field, Select, Text, Textarea, makeStyles, tokens } from "@fluentui/react-components";
import { BUILD } from "../build";
import { t } from "../i18n";
import { EMAIL, LINKS, hasBrowserWindow } from "../links";
import { thankReminder } from "../reminder";
import { useStyles } from "./common";
import { ExternalLink } from "./ExternalLink";

const TOPICS = ["idea", "bug", "question"] as const;
type Topic = (typeof TOPICS)[number];
const SOCIAL = ["youtube", "facebook", "instagram", "linkedin", "github"] as const;

/** I programmi di posta tagliano o rifiutano i collegamenti mailto molto lunghi. */
const MAX_MESSAGE = 1000;

const usePageStyles = makeStyles({
  links: { display: "flex", flexWrap: "wrap", columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalXS },
  summary: { cursor: "pointer", marginBottom: tokens.spacingVerticalS },
  buttons: { display: "flex", flexWrap: "wrap", gap: tokens.spacingHorizontalS },
});

function versions(): string {
  const { platform, version } = Office.context.diagnostics;
  const channel = BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`;
  return `ESK Online ${BUILD.version}${channel}, Excel ${version} (${platform})`;
}

/** Nel riquadro di Excel web la copia negli appunti può essere vietata: in quel caso si passa dal vecchio comando. */
async function copy(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const area = document.createElement("textarea");
    area.value = text;
    document.body.append(area);
    area.select();
    const done = document.execCommand("copy");
    area.remove();
    return done;
  }
}

/** Finestra già aperta e finestra rifiutata dall'utente: non sono errori da segnalare. */
const NOT_FAILURES = [12007, 12009];

/**
 * Apre il modulo del sito in una finestra di Excel. L'invio diretto dal riquadro non è possibile:
 * il modulo è protetto da reCAPTCHA, che funziona solo sulle pagine del sito.
 */
function openForm(): Promise<boolean> {
  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(new URL("modulo.html", location.href).href, { width: 45, height: 80 }, (r) =>
      resolve(r.status === Office.AsyncResultStatus.Succeeded || NOT_FAILURES.includes(r.error.code)),
    );
  });
}

/** Contatti, sito, social e donazioni. ESK Online non invia dati: lo fanno il modulo del sito o la posta dell'utente. */
export function ContactsPage() {
  const s = useStyles();
  const ps = usePageStyles();
  const [topic, setTopic] = useState<Topic>("idea");
  const [message, setMessage] = useState("");
  const [withVersions, setWithVersions] = useState(true);
  const [formFailed, setFormFailed] = useState(false);
  const [copied, setCopied] = useState<"done" | "failed" | null>(null);

  const subject = `ESK Online: ${t(`contacts.topic.${topic}`)}`;
  const body = [message.trim(), withVersions ? versions() : ""].filter(Boolean).join("\n\n");
  const mailto = `mailto:${EMAIL}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body.replace(/\r?\n/g, "\r\n"))}`;

  return (
    <div className={s.form}>
      <div className={s.section}>
        <Text weight="semibold">{t("contacts.write")}</Text>
        <div>
          <Button appearance="primary" onClick={() => void openForm().then((ok) => setFormFailed(!ok))}>
            {t("contacts.form")}
          </Button>
        </div>
        <Text size={200}>{t("contacts.form.hint", { versions: versions() })}</Text>
        {formFailed && (
          <Text size={200} role="alert">
            {t("contacts.form.failed")} <ExternalLink href={LINKS.contacts}>{t("contacts.form.browser")}</ExternalLink>
          </Text>
        )}
        <details>
          <summary className={ps.summary}>{t("contacts.byEmail")}</summary>
          <div className={s.form}>
            <Field label={t("contacts.topic")}>
              <Select value={topic} onChange={(_, d) => setTopic(d.value as Topic)}>
                {TOPICS.map((x) => (
                  <option key={x} value={x}>
                    {t(`contacts.topic.${x}`)}
                  </option>
                ))}
              </Select>
            </Field>
            <Field label={t("contacts.message")}>
              <Textarea
                rows={5}
                resize="vertical"
                maxLength={MAX_MESSAGE}
                value={message}
                onChange={(_, d) => {
                  setMessage(d.value);
                  setCopied(null);
                }}
              />
            </Field>
            <Checkbox label={t("contacts.versions", { versions: versions() })} checked={withVersions} onChange={(_, d) => setWithVersions(!!d.checked)} />
            <div className={ps.buttons}>
              {/* Su Excel web il riquadro è una pagina dentro la pagina: il collegamento va aperto fuori */}
              <Button as="a" href={mailto} target={hasBrowserWindow() ? undefined : "_blank"}>
                {t("contacts.email")}
              </Button>
              <Button onClick={() => void copy(`${EMAIL}\n${subject}\n\n${body}`).then((ok) => setCopied(ok ? "done" : "failed"))}>{t("contacts.copy")}</Button>
            </div>
            <Text size={200} role="status">
              {copied ? t(`contacts.copy.${copied}`, { email: EMAIL }) : t("contacts.hint", { email: EMAIL })}
            </Text>
          </div>
        </details>
      </div>
      <div className={s.section}>
        <Text weight="semibold">{t("contacts.follow")}</Text>
        <div className={ps.links}>
          <ExternalLink href={LINKS.website}>{t("contacts.website")}</ExternalLink>
          {SOCIAL.map((x) => (
            <ExternalLink key={x} href={LINKS[x]}>
              {t(`contacts.${x}`)}
            </ExternalLink>
          ))}
        </div>
      </div>
      <div className={s.section}>
        <Text weight="semibold">{t("donate.title")}</Text>
        <Text size={200}>{t("donate.text")}</Text>
        <Text>
          <ExternalLink href={LINKS.donate} onOpen={thankReminder}>
            {t("donate.button")}
          </ExternalLink>
        </Text>
      </div>
    </div>
  );
}
