import { checkStructure } from "./errors";

/** Aggiunge un foglio subito dopo quello dei dati. Al nome si aggiungono data e ora (14 caratteri), come in ESK desktop. */
export async function addSheetAfter(ctx: Excel.RequestContext, after: string, prefix: string): Promise<{ sheet: Excel.Worksheet; name: string }> {
  await checkStructure(ctx);
  const source = ctx.workbook.worksheets.getItem(after);
  source.load("position");
  await ctx.sync();
  const now = new Date();
  const digits = (parts: number[]) => parts.map((n) => String(n).padStart(2, "0")).join("");
  const name = `${prefix}_${digits([now.getFullYear() % 100, now.getMonth() + 1, now.getDate()])} ${digits([now.getHours(), now.getMinutes(), now.getSeconds()])}`;
  const sheet = ctx.workbook.worksheets.add(name);
  sheet.position = source.position + 1;
  return { sheet, name };
}
