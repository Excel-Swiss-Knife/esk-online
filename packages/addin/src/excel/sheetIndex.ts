/** Indice dei fogli di lavoro — porting di PrintSheetsIndex (ESK 26.1.0). */
import { quoteSheetName } from "@esk/core";
import { t } from "../i18n";
import { checkStructure } from "./errors";

/** Stesso nome di ESK desktop: l'indice creato con uno si aggiorna con l'altro. */
export const INDEX_SHEET = "ESK_Sheets";
const TABLE_NAME = "IndiceFogli";
const SHEETS_PER_SYNC = 50;

/** Crea o aggiorna il foglio indice, in testa alla cartella. Restituisce il numero di fogli elencati. */
export async function createSheetIndex(): Promise<number> {
  return Excel.run(async (ctx) => {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name,items/visibility");
    await ctx.sync();
    const listed = sheets.items.filter((s) => s.name.toLowerCase() !== INDEX_SHEET.toLowerCase());
    let index = sheets.items.find((s) => !listed.includes(s));
    if (!index) await checkStructure(ctx);

    const info = [];
    for (const [i, ws] of listed.entries()) {
      ws.protection.load("protected");
      const used = ws.getUsedRangeOrNullObject(true);
      used.load("address");
      info.push({ ws, used, charts: ws.charts.getCount(), pivots: ws.pivotTables.getCount() });
      if ((i + 1) % SHEETS_PER_SYNC === 0) await ctx.sync();
    }
    await ctx.sync();

    if (index) {
      index.tables.load("items/name");
      await ctx.sync();
      index.tables.items.forEach((x) => x.delete());
      index.getRange().clear();
      index.visibility = Excel.SheetVisibility.visible;
    } else {
      index = sheets.add(INDEX_SHEET);
      index.position = 0;
    }
    await ctx.sync();

    const yesNo = (v: boolean) => (v ? t("index.yes") : t("index.no"));
    const header = [t("index.h.name"), t("index.h.visible"), t("index.h.protected"), t("index.h.data"), t("index.h.used"), t("index.h.charts"), t("index.h.pivots")];
    const rows = info.map(({ ws, used, charts, pivots }) => [
      ws.name,
      yesNo(ws.visibility === Excel.SheetVisibility.visible),
      yesNo(ws.protection.protected),
      yesNo(!used.isNullObject),
      used.isNullObject ? "" : used.address.slice(used.address.lastIndexOf("!") + 1),
      yesNo(charts.value > 0),
      yesNo(pivots.value > 0),
    ]);
    const area = index.getRangeByIndexes(0, 0, rows.length + 1, header.length);
    // Formato Testo: un foglio che si chiama "2026" o "1-2" non deve diventare un numero o una data
    area.numberFormat = [header, ...rows].map((r) => r.map(() => "@"));
    area.values = [header, ...rows];

    const table = index.tables.add(area, true);
    table.style = "TableStyleMedium21";
    await ctx.sync();
    try {
      table.name = TABLE_NAME;
      await ctx.sync();
    } catch {
      /* nome già usato altrove nella cartella: resta quello assegnato da Excel */
    }

    // I collegamenti vanno dopo la tabella, che altrimenti ne coprirebbe il formato
    for (const [i, { ws }] of info.entries()) {
      if (ws.visibility !== Excel.SheetVisibility.visible) continue;
      index.getRangeByIndexes(i + 1, 0, 1, 1).hyperlink = { documentReference: `${quoteSheetName(ws.name)}!A1`, textToDisplay: ws.name, screenTip: t("index.goTo", { name: ws.name }) };
      if ((i + 1) % 200 === 0) await ctx.sync();
    }
    area.format.verticalAlignment = Excel.VerticalAlignment.center;
    for (const c of [1, 2, 3, 5, 6]) index.getRangeByIndexes(1, c, rows.length, 1).format.horizontalAlignment = Excel.HorizontalAlignment.center;
    area.format.autofitColumns();
    area.format.rowHeight = 26;
    index.freezePanes.freezeRows(1);
    index.activate();
    index.getRange("A1").select();
    await ctx.sync();
    return rows.length;
  });
}
