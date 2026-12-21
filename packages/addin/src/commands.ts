/**
 * Comandi del ribbon. Con il runtime condiviso, i pulsanti eseguono queste funzioni nella
 * stessa pagina del task pane: cambiano lo strumento attivo e aprono il riquadro.
 */
import { setTool, type ToolId } from "./store";

function openTool(tool: ToolId) {
  return async (event: Office.AddinCommands.Event) => {
    setTool(tool);
    try {
      await Office.addin.showAsTaskpane();
    } finally {
      event.completed();
    }
  };
}

export function registerCommands(): void {
  Office.actions.associate("openTrim", openTool("trim"));
  Office.actions.associate("openSplit", openTool("split"));
  Office.actions.associate("openDuplicates", openTool("duplicates"));
}
