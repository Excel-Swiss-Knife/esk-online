import { useSyncExternalStore } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webDarkTheme, webLightTheme } from "@fluentui/react-components";
import { App } from "./ui/App";
import { registerCommands } from "./commands";
import { getLanguage, startLanguage, subscribeLanguage } from "./i18n";

function isDarkTheme(): boolean {
  const bg = Office.context?.officeTheme?.bodyBackgroundColor;
  if (!bg) return false;
  const n = parseInt(bg.replace("#", ""), 16);
  const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
  return lum < 128;
}

/** Quando cambia la lingua si ricostruisce tutto: i testi si leggono con t(), che non è uno stato di React. */
function Localized({ inExcel }: { inExcel: boolean }) {
  const lang = useSyncExternalStore(subscribeLanguage, getLanguage);
  return <App key={lang} inExcel={inExcel} />;
}

Office.onReady((info) => {
  const inExcel = info.host === Office.HostType.Excel;
  startLanguage(inExcel);
  if (inExcel) registerCommands();
  createRoot(document.getElementById("root")!).render(
    <FluentProvider theme={inExcel && isDarkTheme() ? webDarkTheme : webLightTheme} style={{ minHeight: "100vh" }}>
      <Localized inExcel={inExcel} />
    </FluentProvider>,
  );
});
