/** Riempi con testo casuale (RandomTxtFill in VBA): caratteri, nomi e cognomi, lorem ipsum. */
import { LOREM } from "./lorem";
import { NAMES, type NameList } from "./names";
import type { Matrix } from "./types";

export const CHAR_SETS = {
  upper: "ABCDEFGHIJKLMNOPQRSTUVWXYZ",
  lower: "abcdefghijklmnopqrstuvwxyz",
  digits: "0123456789",
  punctuation: ",.;:!?",
  special: "@[\\]^_`{|}~",
} as const;
export type CharSet = keyof typeof CHAR_SETS;

export interface RandomTextOptions {
  kind: "chars" | "names" | "lorem";
  sets: CharSet[];
  minWords: number;
  maxWords: number;
  /** Caratteri per parola. */
  minChars: number;
  maxChars: number;
  parts: "first" | "last" | "firstLast" | "lastFirst";
  gender: "both" | "female" | "male";
  names: NameList;
  /** Caratteri per cella. */
  minLorem: number;
  maxLorem: number;
  /** Ogni testo comincia con "Lorem ipsum". */
  startLorem: boolean;
}

/** Perché con queste impostazioni non si può scrivere nulla. */
export function randomTextProblem(o: RandomTextOptions): "sets" | "limits" | undefined {
  if (o.kind === "chars") {
    if (!o.sets.length) return "sets";
    if (o.minWords > o.maxWords || o.minChars > o.maxChars) return "limits";
  }
  return o.kind === "lorem" && o.minLorem > o.maxLorem ? "limits" : undefined;
}

type Random = () => number;
const between = (min: number, max: number, rnd: Random) => min + Math.floor(rnd() * (max - min + 1));
const pick = <T>(items: ArrayLike<T>, rnd: Random): T => items[Math.floor(rnd() * items.length)];
const times = <T>(n: number, f: () => T): T[] => Array.from({ length: n }, f);

function chars(o: RandomTextOptions, rnd: Random): string {
  // Prima il gruppo e poi il carattere, come in VBA: con maiuscole e cifre, metà sono cifre
  const word = () => times(between(o.minChars, o.maxChars, rnd), () => pick(CHAR_SETS[pick(o.sets, rnd)], rnd)).join("");
  return times(between(o.minWords, o.maxWords, rnd), word).join(" ");
}

function name(o: RandomTextOptions, rnd: Random): string {
  const { male, female, surnames } = NAMES[o.names];
  if (o.parts === "last") return pick(surnames, rnd);
  // Con entrambi, uomini e donne in parti uguali anche se gli elenchi sono di lunghezza diversa
  const first = pick(o.gender === "male" || (o.gender === "both" && rnd() < 0.5) ? male : female, rnd);
  if (o.parts === "first") return first;
  const last = pick(surnames, rnd);
  return o.parts === "firstLast" ? `${first} ${last}` : `${last} ${first}`;
}

/** Dove comincia ogni frase. */
const SENTENCES = [0, ...[...LOREM.matchAll(/\. /g)].map((m) => m.index + 2)];

function lorem(o: RandomTextOptions, rnd: Random): string {
  const start = o.startLorem ? 0 : pick(SENTENCES, rnd);
  let source = LOREM.slice(start);
  while (source.length <= o.maxLorem) source += ` ${LOREM}`;
  const length = between(o.minLorem, o.maxLorem, rnd);
  // Si finisce con una frase intera se ce n'è una dentro i limiti, altrimenti con una parola intera
  const ends = [source.indexOf(".", length - 1) + 1, source.lastIndexOf(".", length - 1) + 1];
  const end = ends.find((x) => x > 0 && x >= o.minLorem && x <= o.maxLorem);
  if (end) return source.slice(0, end);
  if (/\w/.test(source[length]) && /\w/.test(source[length - 1])) {
    const word = source.lastIndexOf(" ", length - 1);
    if (word >= o.minLorem) return source.slice(0, word).trimEnd();
  }
  return source.slice(0, length).trimEnd();
}

/** Con lo stesso `rnd` le prime righe non dipendono da quante sono in tutto: servono all'anteprima. */
export function randomText(rows: number, cols: number, o: RandomTextOptions, rnd: Random = Math.random): Matrix<string> {
  const make = { chars, names: name, lorem }[o.kind];
  return times(rows, () => times(cols, () => make(o, rnd)));
}
