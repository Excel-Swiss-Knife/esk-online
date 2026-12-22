/** Elenco degli strumenti: da qui nascono la schermata iniziale, la ricerca e i comandi del ribbon. */
import type { ReactNode } from "react";
import type { ToolId } from "../store";
import { DuplicatesTool } from "./DuplicatesTool";
import { JoinTool } from "./JoinTool";
import { RoundTool, ToNumbersTool, ZerosTool } from "./NumberTools";
import { RecodeTool } from "./RecodeTool";
import { SplitTool } from "./SplitTool";
import { AccentsTool, AddTextTool, CaseTool, ExtractTool, ReplaceCharsTool } from "./TextTools";
import { TrimTool } from "./TrimTool";

export type Category = "text" | "numbers" | "rows";
export const CATEGORIES: Category[] = ["text", "numbers", "rows"];

export interface ToolInfo {
  id: ToolId;
  category: Category;
  /** Parole in più per la ricerca, come la colonna Tag di ESK desktop. */
  keywords: string;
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
  { id: "joinColumns", category: "rows", keywords: "unisci concatena", render: () => <JoinTool id="joinColumns" axis="columns" /> },
  { id: "joinRows", category: "rows", keywords: "unisci concatena", render: () => <JoinTool id="joinRows" axis="rows" /> },
  { id: "duplicates", category: "rows", keywords: "doppioni univoci", render: () => <DuplicatesTool /> },
];
