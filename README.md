# ESK Online

Excel Swiss Knife come **Office Add-in** (Office.js + TypeScript): funziona in Excel sul web, su Windows e su Mac.
È la seconda linea di prodotto accanto a [ESK desktop (VBA)](https://github.com/Excel-Swiss-Knife/excelswissknife), che resta il prodotto completo.

> **Stato: beta 0.3.1.** Contiene 17 strumenti portati da ESK 26.1.0, con ricerca nel riquadro e menu sulla barra multifunzione:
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
| `manifest/` | Modello del manifest e manifest generati (`manifest.xml` per gli utenti, `manifest.dev.xml` per lo sviluppo). |
| `docs/porting-notes.md` | Differenze rispetto a VBA e tempi di porting. |

## Provarlo in Excel

### 1. Pubblicare il sito (una volta sola)

Il task pane è una pagina web: deve stare su un sito HTTPS. Il workflow `.github/workflows/pages.yml` lo pubblica su
GitHub Pages a ogni push su `main`, all'indirizzo `https://excel-swiss-knife.github.io/esk-online/`.

1. GitHub Pages su un repository **privato** richiede un piano a pagamento dell'organizzazione. Con il piano gratuito il repository deve essere pubblico
   (Settings → General → Danger Zone → Change visibility). ESK è GPL, quindi pubblico è coerente con ESK desktop.
2. Settings → Pages → Build and deployment → Source: **GitHub Actions**.
3. Fai il merge della PR (o lancia a mano il workflow "Pubblica su GitHub Pages" da Actions).
4. Controlla che si apra `https://excel-swiss-knife.github.io/esk-online/manifest.xml`.

### 2. Caricare il manifest

Apri **https://excel-swiss-knife.github.io/esk-online/** e premi **Scarica il manifest**.
In alternativa: tasto destro su [questo link](https://raw.githubusercontent.com/Excel-Swiss-Knife/esk-online/main/manifest/manifest.xml) → "Salva link con nome".

> Non salvare il manifest con Ctrl+S dalla pagina aperta nel browser: alcuni browser salvano la pagina visualizzata invece del file XML, ed Excel risponde "Il manifesto del componente aggiuntivo non è valido".

**Excel sul web** (funziona anche con un account Microsoft personale)
1. Apri una cartella di lavoro su office.com.
2. Home → Componenti aggiuntivi → Altre impostazioni (More Settings).
3. Nella finestra Componenti aggiuntivi di Office: **Carica componente aggiuntivo personale** (Upload My Add-in) → Sfoglia → scegli `manifest.xml` → Carica.
4. Compare la scheda **ESK Online** sulla barra multifunzione.

Il caricamento resta nella memoria del browser: se si svuota la cache o si cambia browser va ripetuto.

**Excel per Windows** (cartella condivisa come catalogo attendibile)
1. Metti `manifest.xml` in una cartella e condividila (tasto destro → Proprietà → Condivisione), annota il percorso di rete, es. `\\NOMEPC\esk-manifest`.
2. Excel → File → Opzioni → Centro protezione → Impostazioni Centro protezione → Cataloghi di componenti aggiuntivi attendibili.
3. Incolla il percorso di rete in "URL catalogo" → Aggiungi catalogo → spunta **Mostra nel menu** → OK, poi riavvia Excel.
4. Home → Componenti aggiuntivi → Altri componenti aggiuntivi → **CARTELLA CONDIVISA** → ESK Online → Aggiungi.

**Excel per Mac**
1. Copia `manifest.xml` in `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (crea la cartella `wef` se manca).
2. Riavvia Excel → Home → Componenti aggiuntivi → I miei componenti aggiuntivi → ESK Online.

### 3. Cosa provare

Vedi la checklist in [docs/porting-notes.md](docs/porting-notes.md#checklist-di-prova-in-excel).

## Sviluppo

Serve Node.js 22.

```bash
npm install
npm test            # test di esk-core (Vitest)
npm run typecheck
npm run dev         # task pane su https://localhost:3000 (installa i certificati di sviluppo la prima volta)
npm run build       # sito in dist/ e manifest generati
```

Per provare la versione locale carica `manifest/manifest.dev.xml` (scheda "ESK Online (dev)", id diverso, convive con quella pubblicata).
I manifest si generano da `manifest/manifest.template.xml` con `npm run manifest`: non modificarli a mano.

### Come si porta uno strumento

1. Leggi la maschera e il modulo VBA (estratti con `olevba` dall'asset `.xlam` della release).
2. Scrivi la logica in `packages/esk-core/src` come funzioni pure su matrici, con i test che riproducono i casi VBA.
3. Se lo strumento trasforma una cella alla volta, la logica è una `CellTransform` e la maschera usa `CellTool` (intervallo, anteprima, celle nascoste ed esecuzione sono già pronti). Altrimenti scrivi l'adattatore in `packages/addin/src/excel/tools.ts`.
4. Scrivi la maschera in `packages/addin/src/ui`, con i testi in `it.json`, e aggiungila a `ui/registry.tsx` (elenco, ricerca e comando `open<Id>` nascono da lì).
5. Aggiungi la voce di menu in `manifest/manifest.template.xml`. Chi ha già installato l'add-in vede subito lo strumento nel riquadro; per la voce sul ribbon deve ricaricare il manifest.

## Licenza

GPL-3.0-or-later, come ESK desktop. © 2017-2026 Enrico Galli.
