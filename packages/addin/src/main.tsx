import { createRoot } from "react-dom/client";
import { FluentProvider, webDarkTheme, webLightTheme } from "@fluentui/react-components";
import { App } from "./ui/App";
import { registerCommands } from "./commands";
import { setLanguage } from "./i18n";

function isDarkTheme(): boolean {
  const bg = Office.context?.officeTheme?.bodyBackgroundColor;
  if (!bg) return false;
  const n = parseInt(bg.replace("#", ""), 16);
  const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
  return lum < 128;
}

Office.onReady((info) => {
  const inExcel = info.host === Office.HostType.Excel;
  if (inExcel) registerCommands();
  // Per ora solo italiano; la lingua di Office sceglierà il dizionario quando ci sarà en.json.
  setLanguage("it");
  createRoot(document.getElementById("root")!).render(
    <FluentProvider theme={inExcel && isDarkTheme() ? webDarkTheme : webLightTheme} style={{ minHeight: "100vh" }}>
      <App inExcel={inExcel} />
    </FluentProvider>,
  );
});
