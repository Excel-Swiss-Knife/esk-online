// Completa e controlla dist/third-party-licenses.txt, scritto da Vite con i componenti finiti nel programma.
// Si ferma se un componente ha una licenza da valutare o se manca il testo, che la licenza MIT chiede di distribuire.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { root } from "./channels.mjs";

/** Compatibili con la GPL 3.0. Prima di aggiungerne una: https://www.gnu.org/licenses/license-list.html */
const COMPATIBLE = ["MIT", "ISC", "0BSD", "BSD-2-Clause", "BSD-3-Clause", "Apache-2.0"];

const file = join(root, "dist/third-party-licenses.txt");
const [, ...sections] = readFileSync(file, "utf8").split(/^(?=## .+ - \S+ \(.+\)$)/m);
if (!sections.length) throw new Error("Nessun componente in third-party-licenses.txt");

const complete = sections.map((section) => {
  const [title, name, license] = section.match(/^## (.+) - \S+ \((.+)\)$/m);
  if (!COMPATIBLE.includes(license)) throw new Error(`${name}: licenza "${license}" da valutare (vedi scripts/check-licenses.mjs)`);
  if (section.slice(title.length).trim()) return section.trim();
  // Alcuni pacchetti non contengono il testo: si tiene qui, copiato dal loro repository
  const saved = join(root, "scripts/licenses", `${name.replace("/", "__")}.txt`);
  if (!existsSync(saved)) throw new Error(`${name}: manca il testo della licenza, da salvare in ${saved}`);
  return `${title}\n\n${readFileSync(saved, "utf8").trim()}`;
});

const intro = "ESK Neo - Third-party licenses\n\nESK Neo is distributed under the GNU GPL 3.0 or later and includes these components:";
writeFileSync(file, `${[intro, ...complete].join("\n\n")}\n`);
console.log(`Licenze di terze parti: ${complete.length} componenti, tutte compatibili con la GPL 3.0.`);
