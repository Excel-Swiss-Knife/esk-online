# ESK Online

Excel Swiss Knife come **Office Add-in** (Office.js + TypeScript): funziona in Excel sul web, su Windows e su Mac.
È la seconda linea di prodotto accanto a [ESK desktop (VBA)](https://github.com/Excel-Swiss-Knife/excelswissknife), che resta il prodotto completo.

> **Stato: beta 0.3.3.** Contiene 17 strumenti portati da ESK 26.1.0, con ricerca nel riquadro e menu sulla barra multifunzione:
> - **Testo**: maiuscole/minuscole, vocali accentate, dividi colonna, aggiungi testo, elimina spazi, estrai caratteri, cancella/sostituisci caratteri, ricodifica
> - **Numeri**: numeri testuali ↔ numeri, zeri iniziali, arrotonda
> - **Righe, colonne e celle**: concatena colonne, concatena righe, righe duplicate, copia/incolla celle visibili
> - **Fogli**: dividi foglio in più fogli o file, indice dei fogli di lavoro

## Struttura

| Cartella | Contenuto |
|---|---|
| `packages/esk-core` | Logica degli strumenti su array in memoria, senza Excel. Testata con Vitest. |
| `packages/addin` | Task pane React + Fluent UI, comandi del ribbon e adattatore Office.js (`src/excel`). |
| `packages/addin/src/i18n/it.json` | Tutti i testi dell'interfaccia. Per l'inglese basterà aggiungere `en.json`. |
| `manifest/` | Modello del manifest e manifest generati (`manifest.xml` per gli utenti, `manifest.local.xml` per lo sviluppo su localhost). |
| `installer/` | Installatore per Windows (Inno Setup). Si compila su GitHub; `build/` è generata da `npm run manifest`. |
| `scripts/channels.mjs` | Versioni pubblica, DEV e locale: indirizzi, id e nomi. |
| `docs/porting-notes.md` | Differenze rispetto a VBA e tempi di porting. |

## Provarlo in Excel

### 1. Pubblicare il sito (una volta sola)

Il task pane è una pagina web: deve stare su un sito HTTPS. Il workflow `.github/workflows/pages.yml` lo pubblica su
GitHub Pages a ogni push su `main` o `dev`, all'indirizzo `https://excel-swiss-knife.github.io/esk-online/`.

1. GitHub Pages su un repository **privato** richiede un piano a pagamento dell'organizzazione. Con il piano gratuito il repository deve essere pubblico
   (Settings → General → Danger Zone → Change visibility). ESK è GPL, quindi pubblico è coerente con ESK desktop.
2. Settings → Pages → Build and deployment → Source: **GitHub Actions**.
3. Fai il merge della PR (o lancia a mano il workflow "Pubblica su GitHub Pages" da Actions).
4. Controlla che si apra `https://excel-swiss-knife.github.io/esk-online/manifest.xml`.

### 2. Installarlo

Apri **https://excel-swiss-knife.github.io/esk-online/**.

**Excel per Windows** (senza privilegi di amministratore)
1. Chiudi Excel, premi **Installa in Excel per Windows** e apri `ESK-Online-Setup.exe`. Il file non è ancora firmato: Windows può chiedere conferma
   ("Ulteriori informazioni" → "Esegui comunque").
2. Una volta sola, in Excel: Home → Componenti aggiuntivi → Altri componenti aggiuntivi → **CARTELLA CONDIVISA** → ESK Online → Aggiungi.
   La scheda **ESK Online** resta sulla barra multifunzione anche ai riavvii.

Per aggiornare i menu si installa la nuova versione sopra la precedente; per toglierlo: Impostazioni → App installate → ESK Online.
L'installatore registra una cartella locale come catalogo attendibile di Excel, tramite la condivisione predefinita `C$`: sui PC aziendali che la disattivano
avvisa e non installa. Microsoft prevede questi cataloghi per le prove, non per la distribuzione definitiva.

**Excel sul web** (funziona anche con un account Microsoft personale)
1. Scarica il manifest dalla pagina di ESK Online e apri una cartella di lavoro su office.com.
2. Home → Componenti aggiuntivi → Altre impostazioni (More Settings).
3. Nella finestra Componenti aggiuntivi di Office: **Carica componente aggiuntivo personale** (Upload My Add-in) → Sfoglia → scegli `manifest.xml` → Carica.
4. Compare la scheda **ESK Online** sulla barra multifunzione.

Il caricamento resta nella memoria del browser: se si svuota la cache o si cambia browser va ripetuto.

**Excel per Mac**
1. Copia `manifest.xml` in `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (crea la cartella `wef` se manca).
2. Riavvia Excel → Home → Componenti aggiuntivi → I miei componenti aggiuntivi → ESK Online.

### 3. Aggiornamenti

Strumenti e correzioni arrivano da soli: il riquadro è una pagina web e si aggiorna a ogni rilascio.
Il manifest installato va aggiornato solo quando cambiano menu, icone, testi della barra o indirizzi. In quel caso il riquadro mostra un avviso con il collegamento.
Indirizzo fisso del manifest: `https://excel-swiss-knife.github.io/esk-online/manifest.xml`.

### 4. Cosa provare

Vedi la checklist in [docs/porting-notes.md](docs/porting-notes.md#checklist-di-prova-in-excel).

## Rami e rilasci

| Ramo | Contenuto | Indirizzo | In Excel |
|---|---|---|---|
| `main` | Solo versioni rilasciate | `https://excel-swiss-knife.github.io/esk-online/` | ESK Online |
| `dev` | Sviluppo in corso | `https://excel-swiss-knife.github.io/esk-online/dev/` | ESK Online DEV |

Le due versioni hanno id diversi e si possono installare insieme.

1. Ogni modifica parte da `dev` e ci torna con una PR. Dopo il merge si prova in Excel con **ESK Online DEV**.
2. Per rilasciare: su `dev` si aumenta la versione in `package.json` e si lancia `npm run manifest`, poi si apre una PR da `dev` a `main`
   e la si unisce con **Create a merge commit** (non squash, altrimenti i due rami divergono).

## Sviluppo

Serve Node.js 22.

```bash
npm install
npm test            # test di esk-core (Vitest)
npm run typecheck
npm run dev         # task pane su https://localhost:3000 (installa i certificati di sviluppo la prima volta)
npm run build       # sito in dist/ e manifest generati
```

Per provare la versione locale carica `manifest/manifest.local.xml` (scheda "ESK Online (locale)", id diverso, convive con quella pubblicata).
I manifest si generano da `manifest/manifest.template.xml` con `npm run manifest`: non modificarli a mano.

### Come si porta uno strumento

1. Leggi la maschera e il modulo VBA (estratti con `olevba` dall'asset `.xlam` della release).
2. Scrivi la logica in `packages/esk-core/src` come funzioni pure su matrici, con i test che riproducono i casi VBA.
3. Se lo strumento trasforma una cella alla volta, la logica è una `CellTransform` e la maschera usa `CellTool` (intervallo, anteprima, celle nascoste ed esecuzione sono già pronti). Altrimenti scrivi l'adattatore in `packages/addin/src/excel/tools.ts`.
4. Scrivi la maschera in `packages/addin/src/ui`, con i testi in `it.json`, e aggiungila a `ui/registry.tsx` (elenco, ricerca e comando `open<Id>` nascono da lì).
5. Aggiungi la voce di menu in `manifest/manifest.template.xml`. Chi ha già installato l'add-in vede subito lo strumento nel riquadro; per la voce sul ribbon deve ricaricare il manifest.

## Licenza

GPL-3.0-or-later, come ESK desktop. © 2017-2026 Enrico Galli.
