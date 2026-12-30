/** File da scaricare o da leggere, e testo da copiare. */
import { ANSI_CHARS } from "@esk/core";

export function download(name: string, data: BlobPart, type?: string): void {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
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

/** Copia negli appunti. Su Excel web il riquadro può non avere il permesso: allora si usa il vecchio comando del browser. */
export async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const area = document.createElement("textarea");
    area.value = text;
    area.style.position = "fixed";
    area.style.opacity = "0";
    document.body.append(area);
    area.select();
    try {
      return document.execCommand("copy");
    } catch {
      return false;
    } finally {
      area.remove();
    }
  }
}
