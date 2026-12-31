import { useSyncExternalStore } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webDarkTheme, webLightTheme } from "@fluentui/react-components";
import { App } from "./ui/App";
import { registerCommands } from "./commands";
import { showCrash } from "./crash";
import { placeName } from "./excel/errors";
import { getLanguage, startLanguage, subscribeLanguage } from "./i18n";
import { getView } from "./store";
import { isDarkTheme } from "./theme";

/** Quando cambia la lingua si ricostruisce tutto: i testi si leggono con t(), che non è uno stato di React. */
function Localized({ inExcel }: { inExcel: boolean }) {
  const lang = useSyncExternalStore(subscribeLanguage, getLanguage);
  return <App key={lang} inExcel={inExcel} />;
}

Office.onReady((info) => {
  try {
    const inExcel = info.host === Office.HostType.Excel;
    startLanguage(inExcel);
    if (inExcel) registerCommands();
    // Dopo un errore non gestito React svuota il riquadro: la schermata va messa quando ha finito
    const root = createRoot(document.getElementById("root")!, { onUncaughtError: (e) => setTimeout(() => showCrash(e, placeName(getView()))) });
    root.render(
      <FluentProvider theme={inExcel && isDarkTheme() ? webDarkTheme : webLightTheme} style={{ minHeight: "100vh" }}>
        <Localized inExcel={inExcel} />
      </FluentProvider>,
    );
  } catch (e) {
    showCrash(e);
  }
});
