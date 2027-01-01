/**
 * Schermata mostrata quando il riquadro non può funzionare: il programma non si è caricato o un errore ha interrotto
 * il disegno, nel qual caso React toglie tutto e resterebbe un riquadro bianco. Non usa React né Fluent UI, che
 * potrebbero essere la causa. Se non si carica nemmeno questo file ci pensa lo script di index.html.
 */
import { canLeaveBeta, leaveBeta } from "./channel";
import { copyText } from "./clipboard";
import { errorDetails } from "./errorReport";
import { errorText } from "./i18n/errors";
import { getLanguage } from "./i18n/language";
import { LINKS, hasBrowserWindow } from "./links";
import { isDarkTheme } from "./theme";

function element<K extends keyof HTMLElementTagNameMap>(tag: K, text: string, css = ""): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  e.textContent = text;
  e.style.cssText = css;
  return e;
}

export function showCrash(error: unknown, where?: string): void {
  console.error(error);
  const dark = isDarkTheme();
  const [back, front, line, accent] = dark ? ["#292929", "#ffffff", "#666666", "#479ef5"] : ["#ffffff", "#242424", "#d1d1d1", "#0f6cbd"];
  const button = (text: string, run: () => void, primary = false) => {
    const colors = primary ? "background:#0f6cbd;color:#ffffff;border:1px solid #0f6cbd" : `background:${back};color:${front};border:1px solid ${line}`;
    const b = element("button", text, `font:inherit;font-weight:600;padding:5px 12px;border-radius:4px;cursor:pointer;${colors}`);
    b.type = "button";
    b.addEventListener("click", run);
    return b;
  };

  const details = errorDetails(error, where);
  const note = element("div", "", "min-height:20px");
  note.setAttribute("role", "status");
  const what = element("details", "");
  const copy = async () => {
    const ok = await copyText(details);
    note.textContent = errorText(ok ? "error.copied" : "error.notCopied");
    if (!ok) what.open = true;
  };
  what.append(
    element("summary", errorText("error.what"), "cursor:pointer"),
    element("p", errorText("error.privacy"), "margin:8px 0"),
    element("pre", details, `margin:0;padding:8px;border:1px solid ${line};font:12px/16px Consolas,monospace;white-space:pre-wrap;overflow-wrap:anywhere`),
  );
  const contacts = element("a", errorText("error.contacts"), `color:${accent}`);
  contacts.href = LINKS.contacts;
  contacts.target = "_blank";
  contacts.rel = "noopener noreferrer";
  contacts.addEventListener("click", (e) => {
    if (!window.Office?.context?.requirements || !hasBrowserWindow()) return;
    e.preventDefault();
    Office.context.ui.openBrowserWindow(contacts.href);
  });
  const report = element("div", "", "display:flex;flex-wrap:wrap;align-items:center;gap:12px");
  report.append(button(errorText("error.copy"), () => void copy()), contacts);

  const screen = element("div", "", `box-sizing:border-box;min-height:100vh;padding:12px;display:flex;flex-direction:column;align-items:flex-start;gap:12px;background:${back};color:${front};font:14px/20px "Segoe UI",system-ui,sans-serif`);
  screen.lang = getLanguage();
  const message = element("div", "");
  message.setAttribute("role", "alert");
  message.append(element("h1", errorText("error.crash.title"), "margin:0 0 8px;font-size:20px;line-height:28px;font-weight:600"), element("p", errorText("error.crash.text"), "margin:0"));
  screen.append(message, button(errorText("error.crash.reload"), () => location.reload(), true), element("p", errorText("error.report"), "margin:12px 0 0"), report, note, what);
  // Se a non funzionare è la BETA, da qui si può sempre tornare indietro
  if (canLeaveBeta()) screen.append(button(errorText("error.leaveBeta"), leaveBeta));
  (document.getElementById("root") ?? document.body).replaceChildren(screen);
}
