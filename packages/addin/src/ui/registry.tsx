/** Elenco degli strumenti: da qui nascono la schermata iniziale, la ricerca e i comandi del ribbon. */
import type { ReactNode } from "react";
import type { Category, ToolId } from "../store";
import { CopyVisibleTool } from "./CopyVisibleTool";
import { DuplicatesTool } from "./DuplicatesTool";
import { DeleteLinesTool, DeletePartialTool } from "./DeleteTools";
import { EmptyCellsTool, FillTool } from "./FillTools";
import { IfErrorTool, PercentTool, ReplaceResultTool } from "./FormulaTools";
import { InsertTool } from "./InsertTool";
import { JoinTool } from "./JoinTool";
import { RoundTool, ToNumbersTool, ZerosTool } from "./NumberTools";
import { RandomFillTool } from "./RandomFillTool";
import { CompactTool, MirrorTool, RandomSortTool, ShuffleTool } from "./RearrangeTools";
import { RecodeTool } from "./RecodeTool";
import { SheetIndexTool } from "./SheetIndexTool";
import { AddSheetsTool, ShowSheetsTool, SortSheetsTool } from "./SheetTools";
import { SplitSheetTool } from "./SplitSheetTool";
import { SplitTool } from "./SplitTool";
import { AccentsTool, AddTextTool, CaseTool, ExtractTool, ReplaceCharsTool } from "./TextTools";
import { TrimTool } from "./TrimTool";
import { UniqueListTool } from "./UniqueListTool";

export const CATEGORIES: Category[] = ["text", "numbers", "rows", "cells", "sheets"];

export interface ToolInfo {
  id: ToolId;
  category: Category;
  /** Parole in più per la ricerca, come la colonna Tag di ESK desktop. */
  keywords: string;
  /** Versione minima di ExcelApi, se è superiore a quella richiesta dal manifest. */
  minApi?: string;
  render: () => ReactNode;
}

export const TOOLS: ToolInfo[] = [
  { id: "case", category: "text", keywords: "maiuscolo minuscolo iniziali", render: () => <CaseTool /> },
  { id: "accents", category: "text", keywords: "apostrofo accento", render: () => <AccentsTool /> },
  { id: "split", category: "text", keywords: "split separa delimitatore testo in colonne", render: () => <SplitTool /> },
  { id: "addText", category: "text", keywords: "inserire testo prefisso suffisso", render: () => <AddTextTool /> },
  { id: "trim", category: "text", keywords: "trim annulla spazi", render: () => <TrimTool /> },
  { id: "extract", category: "text", keywords: "sinistra destra stringa estrazione", render: () => <ExtractTool /> },
  { id: "replaceChars", category: "text", keywords: "unicode non stampabili simboli emoji", render: () => <ReplaceCharsTool /> },
  { id: "recode", category: "text", keywords: "trova sostituisci scambia sostituzioni", render: () => <RecodeTool /> },
  { id: "toNumbers", category: "numbers", keywords: "converti testo separatore decimali migliaia", render: () => <ToNumbersTool /> },
  { id: "zeros", category: "numbers", keywords: "zero cap codici codice apostrofo", render: () => <ZerosTool /> },
  { id: "round", category: "numbers", keywords: "cifre tronca decimali", render: () => <RoundTool /> },
  { id: "percent", category: "numbers", keywords: "percentuale converti per cento formato", render: () => <PercentTool /> },
  { id: "joinColumns", category: "rows", keywords: "unisci concatena", render: () => <JoinTool id="joinColumns" axis="columns" /> },
  { id: "joinRows", category: "rows", keywords: "unisci concatena", render: () => <JoinTool id="joinRows" axis="rows" /> },
  { id: "duplicates", category: "rows", keywords: "doppioni univoci", render: () => <DuplicatesTool id="duplicates" what="rows" /> },
  { id: "deleteLines", category: "rows", minApi: "1.9", keywords: "cancella vuote nascoste filtrate prime rimuovi", render: () => <DeleteLinesTool /> },
  { id: "deletePartial", category: "rows", keywords: "cancella vuote colonne rimuovi", render: () => <DeletePartialTool /> },
  { id: "insertRows", category: "rows", minApi: "1.9", keywords: "aggiungi vuote subtotale subtotali replica duplica", render: () => <InsertTool id="insertRows" axis="rows" /> },
  { id: "insertColumns", category: "rows", minApi: "1.9", keywords: "aggiungi vuote subtotale subtotali", render: () => <InsertTool id="insertColumns" axis="columns" /> },
  { id: "mirror", category: "rows", keywords: "inverti ordine capovolgi rovescia righe colonne", render: () => <MirrorTool /> },
  { id: "randomSort", category: "rows", keywords: "ordinamento casuale mescola righe colonne sorteggio", render: () => <RandomSortTool /> },
  { id: "copyVisible", category: "cells", minApi: "1.9", keywords: "filtro filtrate nascoste incolla copia", render: () => <CopyVisibleTool /> },
  { id: "fill", category: "cells", keywords: "riempimento basso destra ripeti annulla ripetizioni", render: () => <FillTool /> },
  { id: "emptyCells", category: "cells", keywords: "vuote fantasma spazi non stampabili cancella pulisci", render: () => <EmptyCellsTool /> },
  { id: "duplicateCells", category: "cells", keywords: "doppioni univoci ripetuti", render: () => <DuplicatesTool id="duplicateCells" what="cells" /> },
  { id: "uniqueList", category: "cells", keywords: "valori distinti senza duplicati lista", render: () => <UniqueListTool /> },
  { id: "compact", category: "cells", keywords: "compatta spingi vuote consolida sposta", render: () => <CompactTool /> },
  { id: "shuffle", category: "cells", keywords: "casuale rimescola random", render: () => <ShuffleTool /> },
  { id: "randomFill", category: "cells", keywords: "random estrai sorteggio riempimento", render: () => <RandomFillTool /> },
  { id: "ifError", category: "cells", keywords: "errore formule iferror #N/D #DIV/0!", render: () => <IfErrorTool /> },
  { id: "replaceResult", category: "cells", keywords: "formule zero nascondi se", render: () => <ReplaceResultTool /> },
  { id: "splitSheet", category: "sheets", minApi: "1.9", keywords: "splitta separa file esporta csv zip", render: () => <SplitSheetTool /> },
  { id: "sheetIndex", category: "sheets", keywords: "elenco sommario collegamenti ipertestuali indice", render: () => <SheetIndexTool /> },
  { id: "addSheets", category: "sheets", keywords: "aggiungi nuovi inserisci nomi", render: () => <AddSheetsTool /> },
  { id: "sortSheets", category: "sheets", keywords: "ordine alfabetico ordinamento schede", render: () => <SortSheetsTool /> },
  { id: "showSheets", category: "sheets", keywords: "scopri visibili nascosti molto nascosti", render: () => <ShowSheetsTool /> },
];
