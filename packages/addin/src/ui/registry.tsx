/**
 * Elenco degli strumenti: da qui nascono la schermata iniziale, la ricerca e i comandi del ribbon.
 * Nome, descrizione breve e parole in più per la ricerca (la colonna Tag di ESK desktop) sono nei testi: tool.*, short.* e keywords.*
 */
import type { ReactNode } from "react";
import type { Category, ToolId } from "../store";
import { CopyAsTool } from "./CopyAsTool";
import { CopyVisibleTool } from "./CopyVisibleTool";
import { DuplicatesTool } from "./DuplicatesTool";
import { DeleteLinesTool, DeletePartialTool } from "./DeleteTools";
import { EmptyCellsTool, FillTool } from "./FillTools";
import { IfErrorTool, PercentTool, ReplaceResultTool } from "./FormulaTools";
import { InsertTool } from "./InsertTool";
import { JoinTool } from "./JoinTool";
import { RoundTool, ToNumbersTool, ZerosTool } from "./NumberTools";
import { RandomFillTool } from "./RandomFillTool";
import { RandomTextTool } from "./RandomTextTool";
import { CompactTool, MirrorTool, RandomSortTool, ShuffleTool } from "./RearrangeTools";
import { RecodeTool } from "./RecodeTool";
import { SheetIndexTool } from "./SheetIndexTool";
import { AddSheetsTool, ShowSheetsTool, SortSheetsTool } from "./SheetTools";
import { SplitSheetTool } from "./SplitSheetTool";
import { SplitTool } from "./SplitTool";
import { SqlTool } from "./SqlTool";
import { AccentsTool, AddTextTool, CaseTool, ExtractTool, ReplaceCharsTool } from "./TextTools";
import { TrimTool } from "./TrimTool";
import { UniqueListTool } from "./UniqueListTool";
import { UnpivotTool } from "./UnpivotTool";

export const CATEGORIES: Category[] = ["text", "numbers", "rows", "cells", "sheets", "exchange"];

export interface ToolInfo {
  id: ToolId;
  category: Category;
  /** Versione minima di ExcelApi, se è superiore a quella richiesta dal manifest. */
  minApi?: string;
  render: () => ReactNode;
}

declare global {
  interface Window {
    /** Nella dimostrazione del sito (cartella demo/) si offrono solo questi strumenti. */
    eskDemoTools?: ToolId[];
  }
}

const ALL: ToolInfo[] = [
  { id: "case", category: "text", render: () => <CaseTool /> },
  { id: "accents", category: "text", render: () => <AccentsTool /> },
  { id: "split", category: "text", render: () => <SplitTool /> },
  { id: "addText", category: "text", render: () => <AddTextTool /> },
  { id: "trim", category: "text", render: () => <TrimTool /> },
  { id: "extract", category: "text", render: () => <ExtractTool /> },
  { id: "replaceChars", category: "text", render: () => <ReplaceCharsTool /> },
  { id: "recode", category: "text", render: () => <RecodeTool /> },
  { id: "toNumbers", category: "numbers", render: () => <ToNumbersTool /> },
  { id: "zeros", category: "numbers", render: () => <ZerosTool /> },
  { id: "round", category: "numbers", render: () => <RoundTool /> },
  { id: "percent", category: "numbers", render: () => <PercentTool /> },
  { id: "joinColumns", category: "rows", render: () => <JoinTool id="joinColumns" axis="columns" /> },
  { id: "joinRows", category: "rows", render: () => <JoinTool id="joinRows" axis="rows" /> },
  { id: "duplicates", category: "rows", render: () => <DuplicatesTool id="duplicates" what="rows" /> },
  { id: "deleteLines", category: "rows", minApi: "1.9", render: () => <DeleteLinesTool /> },
  { id: "deletePartial", category: "rows", render: () => <DeletePartialTool /> },
  { id: "insertRows", category: "rows", minApi: "1.9", render: () => <InsertTool id="insertRows" axis="rows" /> },
  { id: "insertColumns", category: "rows", minApi: "1.9", render: () => <InsertTool id="insertColumns" axis="columns" /> },
  { id: "mirror", category: "rows", render: () => <MirrorTool /> },
  { id: "randomSort", category: "rows", render: () => <RandomSortTool /> },
  { id: "unpivot", category: "rows", render: () => <UnpivotTool /> },
  { id: "copyVisible", category: "cells", minApi: "1.9", render: () => <CopyVisibleTool /> },
  { id: "fill", category: "cells", render: () => <FillTool /> },
  { id: "emptyCells", category: "cells", render: () => <EmptyCellsTool /> },
  { id: "duplicateCells", category: "cells", render: () => <DuplicatesTool id="duplicateCells" what="cells" /> },
  { id: "uniqueList", category: "cells", render: () => <UniqueListTool /> },
  { id: "compact", category: "cells", render: () => <CompactTool /> },
  { id: "shuffle", category: "cells", render: () => <ShuffleTool /> },
  { id: "randomFill", category: "cells", render: () => <RandomFillTool /> },
  { id: "randomText", category: "cells", render: () => <RandomTextTool /> },
  { id: "ifError", category: "cells", render: () => <IfErrorTool /> },
  { id: "replaceResult", category: "cells", render: () => <ReplaceResultTool /> },
  { id: "splitSheet", category: "sheets", minApi: "1.9", render: () => <SplitSheetTool /> },
  { id: "sheetIndex", category: "sheets", render: () => <SheetIndexTool /> },
  { id: "addSheets", category: "sheets", render: () => <AddSheetsTool /> },
  { id: "sortSheets", category: "sheets", render: () => <SortSheetsTool /> },
  { id: "showSheets", category: "sheets", render: () => <ShowSheetsTool /> },
  { id: "copyAs", category: "exchange", render: () => <CopyAsTool /> },
  { id: "sql", category: "exchange", render: () => <SqlTool /> },
];

export const TOOLS = window.eskDemoTools ? ALL.filter((x) => window.eskDemoTools!.includes(x.id)) : ALL;
