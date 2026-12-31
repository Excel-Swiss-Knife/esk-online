// Dimostrazione per il sito: dist/demo/, un foglio di prova con accanto il programma appena compilato in dist/.
// Va eseguito dopo la compilazione. Aggiungendo ?lang=it o ?lang=en si sceglie la lingua, altrimenti vale quella del browser.
import { cpSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { root } from "./channels.mjs";

const out = join(root, "dist/demo");
const edit = (file, from, to) => {
  const text = readFileSync(join(out, file), "utf8");
  if (!text.includes(from)) throw new Error(`demo/${file}: manca ${from}`);
  writeFileSync(join(out, file), text.replace(from, () => to));
};

cpSync(join(root, "demo"), out, { recursive: true });

const page = readFileSync(join(root, "dist/index.html"), "utf8");
const app = [...page.matchAll(/<(?:script type="module"|link rel="(?:modulepreload|stylesheet)")[^>]*(?:src|href)="\.\/[^>]*>(?:<\/script>)?/g)].map((m) => m[0]);
if (!app.some((x) => x.startsWith("<script"))) throw new Error("Non trovo il programma in dist/index.html");
edit("index.html", "<!--APP-->", app.join("\n    ").replaceAll('"./', '"../'));

// I nomi sui pulsanti sono quelli del programma
const names = Object.fromEntries(
  ["it", "en"].map((lang) => {
    const t = JSON.parse(readFileSync(join(root, `packages/addin/src/i18n/${lang}.json`), "utf8"));
    return [lang, { trim: t["tool.trim"], case: t["tool.case"], duplicates: t["tool.duplicates"], split: t["tool.split"], routines: t["recipe.title"] }];
  }),
);
edit("demo.js", "/*NAMES*/ {}", JSON.stringify(names));
console.log("Dimostrazione generata in dist/demo/");
