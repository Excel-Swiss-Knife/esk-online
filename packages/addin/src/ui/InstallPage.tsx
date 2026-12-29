import { useState, type ReactNode } from "react";
import { Button, Text, makeStyles, tokens } from "@fluentui/react-components";
import { getLanguage, t } from "../i18n";
import { BUILD } from "../build";

/**
 * Cartella uguale per tutti, così i passaggi si possono copiare senza conoscere il nome utente.
 * Excel accetta come catalogo solo un percorso di rete: \\localhost\C$ è la condivisione predefinita di Windows.
 */
const FOLDER = "C:\\Users\\Public\\Documents\\ESK Online";
const CATALOG = `\\\\localhost\\${FOLDER.replace(":", "$")}`;

const useStyles = makeStyles({
  root: { maxWidth: "680px", margin: "0 auto", padding: "32px 20px", display: "flex", flexDirection: "column", gap: "16px" },
  steps: { margin: 0, paddingLeft: "24px", display: "flex", flexDirection: "column", gap: "10px", lineHeight: "1.5" },
  path: { display: "flex", alignItems: "center", gap: "8px", marginTop: "6px", flexWrap: "wrap" },
  code: {
    fontFamily: tokens.fontFamilyMonospace,
    backgroundColor: tokens.colorNeutralBackground3,
    padding: "4px 8px",
    borderRadius: tokens.borderRadiusMedium,
    overflowWrap: "anywhere",
  },
  summary: { cursor: "pointer", marginBottom: "10px" },
  title: { margin: "8px 0 0", fontSize: tokens.fontSizeBase500 },
});

function CopyPath({ value }: { value: string }) {
  const s = useStyles();
  const [copied, setCopied] = useState(false);
  return (
    <div className={s.path}>
      <code className={s.code}>{value}</code>
      <Button size="small" onClick={() => void navigator.clipboard.writeText(value).then(() => setCopied(true))}>
        {t(copied ? "install.copied" : "install.copy")}
      </Button>
    </div>
  );
}

function Section({ title, children }: { title: string; children: ReactNode }) {
  return (
    <>
      <h2 className={useStyles().title}>{title}</h2>
      {children}
    </>
  );
}

/** L'indirizzo con ?lang= si può anche condividere. */
function LanguageLink() {
  const other = getLanguage() === "it" ? "en" : "it";
  return (
    <a href={`?lang=${other}`} hrefLang={other} lang={other} style={{ alignSelf: "flex-end" }}>
      {other === "it" ? "Italiano" : "English"}
    </a>
  );
}

/** Pagina mostrata quando il sito si apre nel browser invece che dentro Excel. */
export function InstallPage() {
  const s = useStyles();
  const { name } = BUILD;
  const installer = BUILD.installers?.[getLanguage()];
  if (BUILD.channel === "beta") {
    return (
      <div className={s.root}>
        <LanguageLink />
        <Text as="h1" size={700} weight="semibold" style={{ margin: 0 }}>
          {name}
        </Text>
        <Text>{t("install.beta.intro")}</Text>
        <ol className={s.steps}>
          <li>
            {t("install.beta.install")} <a href={`../?lang=${getLanguage()}`}>{t("install.beta.link")}</a>
          </li>
          <li>{t("install.beta.code")}</li>
          <li>{t("install.beta.enter")}</li>
        </ol>
        <Text>{t("install.beta.back")}</Text>
      </div>
    );
  }
  // Download diretto: il file scaricato è l'XML originale, non la pagina del browser
  const manifestButton = (
    <Button as="a" href="manifest.xml" download={`${name.toLowerCase().replaceAll(" ", "-")}-manifest.xml`}>
      {t("install.download")}
    </Button>
  );
  return (
    <div className={s.root}>
      <LanguageLink />
      <Text as="h1" size={700} weight="semibold" style={{ margin: 0 }}>
        {name}
      </Text>
      <Text>{t("install.intro")}</Text>
      <Section title={t("install.compat")}>
        <ul className={s.steps}>
          <li>{t("install.compat.windows")}</li>
          <li>{t("install.compat.web")}</li>
        </ul>
        <Text>{t("install.compat.no")}</Text>
      </Section>
      <Section title={t("install.windows")}>
        <div>
          <Button appearance="primary" size="large" as="a" href={installer} download={installer}>
            {t("install.windows.download")}
          </Button>
        </div>
        <ol className={s.steps}>
          <li>{t("install.windows.open")}</li>
          <li>{t("install.windows.restart")}</li>
          <li>{t("install.windows.add", { name })}</li>
        </ol>
        <Text>{t("install.windows.done", { name })}</Text>
        <Text>{t("install.windows.remove")}</Text>
        <details>
          <summary className={s.summary}>{t("install.windows.manual")}</summary>
          <ol className={s.steps}>
            <li>
              {t("install.windows.folder")}
              <CopyPath value={FOLDER} />
              <div className={s.path}>{manifestButton}</div>
            </li>
            <li>{t("install.windows.trust")}</li>
            <li>
              {t("install.windows.catalog")}
              <CopyPath value={CATALOG} />
            </li>
            <li>{t("install.windows.restart")}</li>
            <li>{t("install.windows.add", { name })}</li>
          </ol>
        </details>
      </Section>
      <Section title={t("install.web")}>
        <div>{manifestButton}</div>
        <ol className={s.steps}>
          <li>{t("install.web.open")}</li>
          <li>{t("install.web.upload")}</li>
        </ol>
        <Text>{t("install.web.done")}</Text>
      </Section>
      <Section title={t("install.update")}>
        <Text>{t("install.update.how")}</Text>
      </Section>
    </div>
  );
}
