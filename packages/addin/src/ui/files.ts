/** File da scaricare o da leggere. */
import { ANSI_CHARS } from "@esk/core";

export function download(name: string, data: BlobPart, type?: string): void {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

/** Data e ora per il nome di un file, come 20261231_154500. */
export function timestamp(): string {
  const d = new Date();
  const two = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${two(d.getMonth() + 1)}${two(d.getDate())}_${two(d.getHours())}${two(d.getMinutes())}${two(d.getSeconds())}`;
}

/** ESK desktop legge e scrive i suoi file in ANSI (Windows-1252). */
export function toAnsi(s: string): Uint8Array<ArrayBuffer> {
  return Uint8Array.from([...s], (ch) => {
    const i = ANSI_CHARS.indexOf(ch);
    return i < 0 ? 63 : i;
  });
}

/** Testo di un file, in UTF-8 o in ANSI. */
export async function readTextFile(file: File): Promise<string> {
  const bytes = await file.arrayBuffer();
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder("windows-1252").decode(bytes);
  }
}
