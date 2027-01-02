import { useEffect, useState, type ReactNode } from "react";
import { getLanguage, t } from "../i18n";
import { BUILD } from "../build";
import { LINKS } from "../links";
import logo from "../assets/logo.svg";
import screenshotEn from "../assets/screenshot-en.webp";
import screenshotIt from "../assets/screenshot-it.webp";
import "./InstallPage.css";

/**
 * Cartella uguale per tutti, così i passaggi si possono copiare senza conoscere il nome utente.
 * Excel accetta come catalogo solo un percorso di rete: \\localhost\C$ è la condivisione predefinita di Windows.
 */
const FOLDER = "C:\\Users\\Public\\Documents\\ESK Neo";
const CATALOG = `\\\\localhost\\${FOLDER.replace(":", "$")}`;

const FEATURES = ["clean", "arrange", "routines"] as const;
const FACTS = ["compat", "privacy", "update"] as const;

/** Schermate ricostruite dei passaggi in Excel: passo-<nome>-<lingua>.webp, a densità doppia. */
const SHOTS = import.meta.glob<string>("../assets/passo-*.webp", { eager: true, import: "default" });

function StepShot({ name, width, height }: { name: "home" | "avanzate" | "altri" | "cartella"; width: number; height: number }) {
  return <img className="ip-step-shot" src={SHOTS[`../assets/passo-${name}-${getLanguage()}.webp`]} alt={t(`install.shot.${name}`)} width={width} height={height} loading="lazy" />;
}

function CopyPath({ value }: { value: string }) {
  const [copied, setCopied] = useState(false);
  return (
    <div className="ip-path">
      <code>{value}</code>
      <button type="button" className="ip-button ip-small" onClick={() => void navigator.clipboard.writeText(value).then(() => setCopied(true))}>
        {t(copied ? "install.copied" : "install.copy")}
      </button>
    </div>
  );
}

function Steps({ children }: { children: ReactNode }) {
  return <ol className="ip-steps">{children}</ol>;
}

/**
 * La DEV serve solo a chi sviluppa: aprendo il suo indirizzo si trova un rimando alla versione pubblica.
 * La pagina per installarla si apre aggiungendo ?installa. Non è una protezione: il sito e il repository sono pubblici.
 */
const devInstall = BUILD.channel === "dev" && new URLSearchParams(location.search).has("installa");
const hiddenDev = BUILD.channel === "dev" && !devInstall;

/** Testata e piè di pagina, uguali per la pagina di installazione e per le altre. */
function Layout({ children }: { children: ReactNode }) {
  const other = getLanguage() === "it" ? "en" : "it";
  return (
    <div className="ip">
      <header className="ip-header">
        <div className="ip-wrap">
          <span className="ip-brand">
            <img src={logo} alt="" width="38" height="38" />
            {hiddenDev ? "ESK Neo" : BUILD.name}
          </span>
          <nav>
            <a href={LINKS.website}>{t("app.website")}</a>
            {/* L'indirizzo con ?lang= si può anche condividere */}
            <a href={`?${devInstall ? "installa&" : ""}lang=${other}`} hrefLang={other} lang={other}>
              {other === "it" ? "Italiano" : "English"}
            </a>
          </nav>
        </div>
      </header>
      <main>{children}</main>
      <footer className="ip-footer">
        <div className="ip-wrap">
          <span>
            © 2017-{BUILD.date.slice(0, 4)} Enrico Galli · <a href={LINKS.license}>GNU GPL 3.0</a>
          </span>
          <nav>
            <a href="https://github.com/Excel-Swiss-Knife/esk-online">{t("install.source")}</a>
            <a href={LINKS.contacts}>{t("info.contacts")}</a>
            <a href={LINKS.donate}>{t("donate.button")}</a>
          </nav>
        </div>
      </footer>
    </div>
  );
}

function BetaPage() {
  return (
    <Layout>
      <section className="ip-hero">
        <div className="ip-wrap ip-narrow">
          <h1>{BUILD.name}</h1>
          <p className="ip-lead">{t("install.beta.intro")}</p>
          <div className="ip-card">
            <Steps>
              <li>
                {t("install.beta.install")} <a href={`../?lang=${getLanguage()}`}>{t("install.beta.link")}</a>
              </li>
              <li>{t("install.beta.code")}</li>
              <li>{t("install.beta.enter")}</li>
            </Steps>
            <p className="ip-note">{t("install.beta.back")}</p>
          </div>
        </div>
      </section>
    </Layout>
  );
}

function HiddenDevPage() {
  return (
    <Layout>
      <section className="ip-hero">
        <div className="ip-wrap ip-narrow">
          <h1>{t("install.hidden.title")}</h1>
          <p className="ip-lead">{t("install.hidden.text")}</p>
          <div className="ip-actions">
            <a className="ip-button ip-primary" href={`../?lang=${getLanguage()}`}>
              {t("install.hidden.link")}
            </a>
          </div>
        </div>
      </section>
    </Layout>
  );
}

/** Pagina mostrata quando il sito si apre nel browser invece che dentro Excel. */
export default function InstallPage() {
  const { name } = BUILD;
  const lang = getLanguage();
  const installer = BUILD.installers?.[lang];
  useEffect(() => {
    document.title = `${hiddenDev ? "ESK Neo" : name} - ${t("install.motto")}`;
  }, [name]);
  if (BUILD.channel === "beta") return <BetaPage />;
  if (hiddenDev) return <HiddenDevPage />;

  // Download diretto: il file scaricato è l'XML originale, non la pagina del browser
  const manifestButton = (
    <a className="ip-button" href="manifest.xml" download={`${name.toLowerCase().replaceAll(" ", "-")}-manifest.xml`}>
      {t("install.download")}
    </a>
  );
  return (
    <Layout>
      <section className="ip-hero">
        <div className="ip-wrap ip-hero-grid">
          <div>
            <h1>{t("install.motto")}</h1>
            <p className="ip-lead">{t("install.lead")}</p>
            <div className="ip-actions">
              <a className="ip-button ip-primary" href="#install">
                {t("install.go")}
              </a>
              <a className="ip-button" href={`demo/?lang=${lang}`}>
                {t("install.try")}
              </a>
            </div>
            <p className="ip-note">{t("install.free")}</p>
          </div>
          <img className="ip-shot" src={lang === "it" ? screenshotIt : screenshotEn} alt={t("install.screenshot")} width="1792" height="828" />
        </div>
      </section>

      <section className="ip-wrap ip-three">
        {FEATURES.map((x) => (
          <div key={x}>
            <h2>{t(`install.${x}`)}</h2>
            <p>{t(`install.${x}.text`)}</p>
          </div>
        ))}
      </section>

      <section className="ip-band" id="install">
        <div className="ip-wrap">
          <h2 className="ip-title">{t("install.title")}</h2>
          <p className="ip-lead">{t("install.intro")}</p>
          <div className="ip-two">
            <div className="ip-card">
              <h3>{t("install.windows")}</h3>
              <p className="ip-note">{t("install.compat.windows")}</p>
              <a className="ip-button ip-primary" href={installer} download={installer}>
                {t("install.windows.download")}
              </a>
              <Steps>
                <li>{t("install.windows.open")}</li>
                <li>{t("install.windows.restart")}</li>
                <li>
                  {t("install.windows.button")}
                  <StepShot name="home" width={620} height={142} />
                </li>
                <li>
                  {t("install.windows.panel")}
                  <div className="ip-step-pair">
                    {(["avanzate", "altri"] as const).map((shot) => (
                      <figure key={shot}>
                        <figcaption>{t(`install.shot.${shot}.caption`)}</figcaption>
                        <StepShot name={shot} width={380} height={360} />
                      </figure>
                    ))}
                  </div>
                </li>
                <li>
                  {t("install.windows.add", { name })}
                  <StepShot name="cartella" width={620} height={290} />
                </li>
              </Steps>
              <p className="ip-note">{t("install.windows.warning")}</p>
              <p className="ip-note">{t("install.windows.done", { name })}</p>
              <div className="ip-remove">
                <h4>{t("install.windows.remove.title")}</h4>
                <p className="ip-note">{t("install.windows.remove")}</p>
              </div>
            </div>
            <div className="ip-column">
              <div className="ip-card">
                <h3>{t("install.web")}</h3>
                <p className="ip-note">{t("install.compat.web")}</p>
                {manifestButton}
                <Steps>
                  <li>{t("install.web.open")}</li>
                  <li>{t("install.web.upload")}</li>
                </Steps>
                <p className="ip-note">{t("install.web.done")}</p>
              </div>
              <details className="ip-card">
                <summary>{t("install.windows.manual")}</summary>
                <Steps>
                  <li>
                    {t("install.windows.folder")}
                    <CopyPath value={FOLDER} />
                    <div className="ip-path">{manifestButton}</div>
                  </li>
                  <li>{t("install.windows.trust")}</li>
                  <li>
                    {t("install.windows.catalog")}
                    <CopyPath value={CATALOG} />
                  </li>
                  <li>{t("install.windows.restart")}</li>
                  <li>{t("install.windows.button")}</li>
                  <li>{t("install.windows.panel")}</li>
                  <li>{t("install.windows.add", { name })}</li>
                </Steps>
              </details>
            </div>
          </div>
        </div>
      </section>

      <section className="ip-wrap ip-three">
        {FACTS.map((x) => (
          <div key={x}>
            <h2>{t(`install.${x}`)}</h2>
            <p>{t(`install.${x}.text`)}</p>
          </div>
        ))}
      </section>
    </Layout>
  );
}
