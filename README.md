# ESK Neo

L'evoluzione di Excel Swiss Knife (si chiamava ESK Online fino alla 0.9.0), come **Office Add-in** (Office.js + TypeScript): funziona in Excel sul web e in Excel per Windows.

| Excel | ESK Neo | Stato |
|---|---|---|
| Sul web | Sì | Provato |
| Windows, abbonamento Microsoft 365 | Sì, dalla versione 2002 (inizio 2020) | Provato |
| Windows, acquisto unico 2021 e 2024 (anche LTSC) | Sì | Documentato da Microsoft, non provato |
| Mac | Previsto da Microsoft (16.35 o successiva), solo a mano | Mai provato: per ora si consiglia Excel sul web |
| Windows, 2019 e precedenti | Non supportato | Le edizioni a volume non hanno il runtime condiviso; Microsoft non le supporta più |
| iPad, telefoni | No | Manca il runtime condiviso |

Il limite è il runtime condiviso ([SharedRuntime 1.1](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/common/shared-runtime-requirement-sets)), non i singoli strumenti:
il più esigente usa ExcelApi 1.13 ed [Excel 2021 arriva alla 1.14](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-requirement-sets).
Il manifest lo richiede, quindi Excel non propone ESK Neo dove il runtime condiviso manca.
È la seconda linea di prodotto accanto a [ESK desktop (VBA)](https://github.com/Excel-Swiss-Knife/excelswissknife), che resta il prodotto completo.

> **Stato: beta 0.15.2.** Contiene 40 strumenti portati da ESK desktop, con ricerca, preferiti e ultimi usati nel riquadro, categorie, preferiti e Routine (sequenze di strumenti registrate) sulla barra multifunzione e un menu nel clic destro sulle celle:
> - **Testo**: maiuscole/minuscole, vocali accentate, dividi colonna, aggiungi testo, elimina spazi, estrai caratteri, cancella/sostituisci caratteri, ricodifica
> - **Numeri**: numeri testuali ↔ numeri, zeri iniziali, arrotonda, percentuali in numeri
> - **Righe e colonne**: concatena colonne, concatena righe, righe duplicate, elimina righe/colonne vuote o nascoste, elimina righe parzialmente vuote, inserisci righe, inserisci colonne, specchia righe o colonne, ordina in modo casuale, trasponi colonne in righe (unpivot)
> - **Celle**: copia/incolla celle visibili, riempi celle vuote (o togli le ripetizioni), svuota celle apparentemente vuote, celle duplicate, elenco univoco, compatta intervallo, mescola celle, riempi con numeri casuali, riempi con testo casuale, aggiungi SE.ERRORE, sostituisci risultato delle formule
> - **Fogli**: dividi foglio in più fogli o file, indice dei fogli di lavoro, crea fogli da un elenco, ordina i fogli, mostra i fogli nascosti
> - **Importa ed esporta**: copia come (CSV, Markdown, JSON, ASCII), genera codice SQL (INSERT)

## Struttura

| Cartella | Contenuto |
|---|---|
| `packages/esk-core` | Logica degli strumenti su array in memoria, senza Excel. Testata con Vitest. |
| `packages/addin` | Task pane React + Fluent UI, comandi del ribbon e adattatore Office.js (`src/excel`). |
| `packages/addin/src/i18n` | Tutti i testi dell'interfaccia, in italiano (`it.json`) e in inglese (`en.json`). |
| `installer/` | Modello dell'installatore per Windows e i suoi testi (`it.json`, `en.json`). |
| `manifest/` | Modello del manifest e manifest generati (`manifest.xml` per gli utenti, `manifest.local.xml` per lo sviluppo su localhost). |
| `demo/` | Dimostrazione da cliccare per il sito: un foglio di prova finto con accanto il riquadro vero. |
| `scripts/channels.mjs` | Versioni pubblica, BETA, DEV e locale: indirizzi, id e nomi. |
| `docs/porting-notes.md` | Differenze rispetto a VBA e tempi di porting. |

## Provarlo in Excel

### 1. Pubblicare il sito (una volta sola)

Il task pane è una pagina web: deve stare su un sito HTTPS. Il workflow `.github/workflows/pages.yml` lo pubblica su
GitHub Pages a ogni push su `main`, `beta` o `dev`, all'indirizzo `https://app.eskneo.com/`.

1. GitHub Pages su un repository **privato** richiede un piano a pagamento dell'organizzazione. Con il piano gratuito il repository deve essere pubblico
   (Settings → General → Danger Zone → Change visibility). ESK è GPL, quindi pubblico è coerente con ESK desktop.
2. Settings → Pages → Build and deployment → Source: **GitHub Actions**.
   Nella stessa pagina, Custom domain: `app.eskneo.com`. Solo dopo, nel DNS di eskneo.com, un record CNAME `app` verso `excel-swiss-knife.github.io`; infine Enforce HTTPS.
   L'indirizzo è nel manifest installato dagli utenti: dopo il lancio non va più cambiato.
3. Fai il merge della PR (o lancia a mano il workflow "Pubblica su GitHub Pages" da Actions).
4. Controlla che si apra `https://app.eskneo.com/manifest.xml`.

### 2. Installarlo

Apri **https://app.eskneo.com/**.
La pagina (`packages/addin/src/ui/InstallPage.tsx`) ha lo stile di eskneo.com e si carica solo nel browser, non dentro Excel. I caratteri Outfit e Figtree sono in `packages/addin/public/assets/fonts`, con la loro licenza (SIL OFL 1.1).

**Excel per Windows** (senza privilegi di amministratore, una volta sola)
1. Scarica l'installatore (`installa-esk-neo.cmd`), aprilo e segui le istruzioni.
2. Riavvia Excel, poi Home → **Add-ins** (in alcune versioni Componenti aggiuntivi) → **Avanzate…** in basso a sinistra, oppure **Altri componenti aggiuntivi** se Avanzate… non c'è → **CARTELLA CONDIVISA** → ESK Neo → Aggiungi.

Per riparare o rimuovere ESK Neo si apre di nuovo lo stesso file, con Excel chiuso: togliendo solo il manifest Excel continuerebbe a mostrare un componente senza nome, "non più disponibile nel server localhost". Per questo anche la rimozione svuota la memoria dei componenti ([Microsoft](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/clear-cache)).
La versione pubblica e quella DEV possono stare insieme:
usano la stessa cartella e lo stesso catalogo, con due file diversi, perché Excel mostra un solo catalogo di tipo cartella condivisa.
In inglese si chiama `install-esk-neo.cmd`. Il sorgente è `installer/installa.template.cmd`:
scarica il manifest in `%LOCALAPPDATA%\ESK Neo` e registra quella cartella come catalogo attendibile. ESK desktop usa la stessa cartella e la stessa chiave.

**Excel per Windows, a mano**
1. Scarica il file di configurazione (il manifest) e mettilo in `C:\Users\Public\Documents\ESK Neo`.
2. In Excel: File → Opzioni → Centro protezione → Impostazioni Centro protezione → Cataloghi di componenti aggiuntivi attendibili: aggiungi
   `\\localhost\C$\Users\Public\Documents\ESK Neo` e spunta **Mostra nel menu**. Riavvia Excel.
3. Home → **Add-ins** (in alcune versioni Componenti aggiuntivi) → **Avanzate…** in basso a sinistra, oppure **Altri componenti aggiuntivi** se Avanzate… non c'è → **CARTELLA CONDIVISA** → ESK Neo → Aggiungi.

Excel accetta come catalogo solo un percorso di rete: `\\localhost\C$` è la condivisione predefinita di Windows e non serve condividere la cartella.
Non si usa la chiave di registro `WEF\Developer`: da settembre 2026 la scheda non torna al riavvio
([office-js#6973](https://github.com/OfficeDev/office-js/issues/6973)). Non si distribuisce un `.exe`: senza firma Chrome lo blocca.
Microsoft prevede questi cataloghi per le prove, non per la distribuzione definitiva.

**Excel sul web** (funziona anche con un account Microsoft personale)
1. Scarica il manifest dalla pagina di ESK Neo e apri una cartella di lavoro su office.com.
2. Home → Add-ins (o Componenti aggiuntivi) → Altre impostazioni (More Settings).
3. Nella finestra Componenti aggiuntivi di Office: **Carica componente aggiuntivo personale** (Upload My Add-in) → Sfoglia → scegli `manifest.xml` → Carica.
4. Compare la scheda **ESK Neo** sulla barra multifunzione.

Il caricamento resta nella memoria del browser: se si svuota la cache o si cambia browser va ripetuto.

**Excel per Mac**
1. Copia `manifest.xml` in `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (crea la cartella `wef` se manca).
2. Riavvia Excel → Home → Componenti aggiuntivi → I miei componenti aggiuntivi → ESK Neo.

### 3. Aggiornamenti

Tutto si aggiorna da solo: il riquadro è una pagina web, e i pulsanti della barra aprono una categoria il cui elenco arriva dal sito.
**La barra e il menu del clic destro non vanno cambiati tra una versione e l'altra.** Excel per Windows ne conserva una copia: dopo una modifica al manifest nemmeno riavvio e
"Aggiungi" la rinnovano, serve svuotare la memoria dei componenti ([Microsoft](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/clear-cache)).
Lo fa la voce **Ripara** dell'installatore. Chi ha una barra vecchia può continuare a usarla: i suoi comandi restano validi. Il menu del clic destro c'è dalla 0.6.0 e il gruppo "ESK Neo" (donazioni, sito web, informazioni) dalla 0.7.0, il gruppo "I miei strumenti" (Preferiti e Routine) dalla 0.14.0, il pulsante "Importa ed esporta" e la voce "Copia come..." dalla 0.14.2, il gruppo "Foglio di lavoro" (Righe e colonne, Celle, Fogli, prima in "Strumenti") dalla 0.15.1: chi aveva installato prima deve usare **Ripara** (o ricaricare il manifest su Excel web) per vederlo. **Ripara cancella i preferiti e le Routine**: prima conviene esportarle con "Esporta tutte".
Il nome, la descrizione e i testi della barra stanno anch'essi nel manifest: chi aveva la versione chiamata ESK Online deve scaricare il nuovo installatore, usare **Ripara** e poi Aggiungi.
Indirizzo fisso del manifest: `https://app.eskneo.com/manifest.xml`.

### 4. Cosa provare

Vedi la checklist in [docs/porting-notes.md](docs/porting-notes.md#checklist-di-prova-in-excel).

## Rami e rilasci

| Ramo | Contenuto | Indirizzo | In Excel |
|---|---|---|---|
| `main` | Solo versioni rilasciate | `https://app.eskneo.com/` | ESK Neo |
| `beta` | Novità pronte, in accesso anticipato per chi ha donato | `https://app.eskneo.com/beta/` | ESK Neo, con il codice |
| `dev` | Sviluppo in corso | Solo per chi sviluppa | ESK Neo DEV |

ESK Neo e ESK Neo DEV hanno id diversi e si possono installare insieme.

La **DEV** non è per il pubblico: nessuna pagina la collega, i motori di ricerca non devono indicizzarla e chi ne apre l'indirizzo trova solo un rimando alla versione pubblica.
Per installarla si aggiunge `?installa` al suo indirizzo. Non è una protezione: per una password GitHub Pages richiede
[GitHub Enterprise Cloud](https://docs.github.com/en/enterprise-cloud@latest/pages/getting-started-with-github-pages/changing-the-visibility-of-your-github-pages-site).

La **BETA** non si installa: Excel conserva i componenti già aggiunti, quindi un secondo componente lascerebbe due schede. Chi ha donato riceve un codice e lo scrive
nella casella di ricerca del riquadro. Da quel momento la versione installata carica il programma pubblicato in `/beta/`; un pulsante in fondo all'elenco riporta alla versione normale.
Il codice funziona anche nella DEV. In `packages/addin/src/channel.ts` c'è solo la sua impronta SHA-256: per cambiarlo si sostituisce quella. La barra di Excel resta quella
della versione installata, quindi le modifiche al manifest non si possono provare in BETA.

Il percorso è sempre `dev` → `beta` → `main`:

1. **Sviluppo**: ogni modifica parte da `dev` e ci torna con una PR. Dopo il merge si prova in Excel con **ESK Neo DEV**.
2. **Beta**: quando un gruppo di novità è provato, su `dev` si aumenta la versione in `package.json` e si lancia `npm run manifest`, poi si apre una PR da `dev` a `beta`.
3. **Rilascio pubblico**, ogni tre mesi: si apre una PR da `beta` a `main`. Contiene solo ciò che chi usa la BETA ha già provato.

Le PR di rilascio si uniscono con **Create a merge commit** (non squash, altrimenti i rami divergono).
Una correzione urgente alla versione pubblica parte da `main` e ci torna con una PR; subito dopo si riporta `main` in `beta` e `beta` in `dev`.

La BETA non contiene funzioni esclusive e non è protetta: il repository e il sito sono pubblici, quindi il codice è un invito, non una
serratura, e chi lo riceve può passarlo ad altri. La pagina non è collegata da nessuna parte e chiede ai motori di ricerca di non elencarla.

## Sviluppo

Serve Node.js 22.

```bash
npm install
npm test            # test di esk-core (Vitest)
npm run typecheck
npm run dev         # task pane su https://localhost:3000 (installa i certificati di sviluppo la prima volta)
npm run build       # sito in dist/ e manifest generati
```

Per provare la versione locale carica `manifest/manifest.local.xml` (scheda "ESK Neo (locale)", id diverso, convive con quella pubblicata).
I manifest si generano da `manifest/manifest.template.xml` con `npm run manifest`: non modificarli a mano.

### Dimostrazione per il sito

`npm run build` crea anche `dist/demo/`: il riquadro compilato, senza modifiche, accanto a un foglio disegnato con dati inventati. Excel non c'è:
`demo/office-mock.js` simula la parte di Office.js che serve ai quattro strumenti scelti in `demo/demo.js` e alle Routine. Per aggiungerne uno,
va messo in quell'elenco e provato, perché può usare parti di Office.js non ancora simulate. Niente è salvato nel browser di chi la prova.
Per inserirla in una pagina: `<iframe src=".../demo/?lang=it">` (o `lang=en`), alta circa 680 px, 820 px sul telefono.

### Cambiare indirizzo

Nome e indirizzo del programma sono in `scripts/channels.mjs` (`NAME` e `site`), quelli del sito in `packages/addin/src/links.ts`. L'indirizzo è scritto nel manifest di chi ha installato:
va cambiato prima del lancio, perché dopo ognuno dovrebbe rifare l'installazione. Restano da cambiare a mano gli indirizzi citati qui, `ONLINE_MANIFEST_URL` in ESK desktop e, su GitHub Pages, il dominio personalizzato.
Rinominare il repository cambia l'indirizzo di GitHub Pages: va fatto insieme, non prima.

### Lingue

ESK Neo è in italiano per chi usa Excel in italiano, in inglese per tutti gli altri. Nelle Informazioni si può scegliere l'altra lingua per il riquadro.

- **Riquadro**: `it.json` ed `en.json` hanno le stesse chiavi. Se ne manca una in `en.json`, `npm run typecheck` fallisce: ogni testo nuovo va scritto subito nelle due lingue.
- **Barra e clic destro**: nel modello del manifest, `DefaultValue` in inglese e `Override` in italiano. Seguono sempre la lingua di Excel.
- **Installatore**: due file, uno per lingua. La pagina di installazione propone quello giusto e si apre in inglese con `?lang=en`.
- **Termini inglesi**: dove esistono si usano quelli di ESK desktop (fogli `menu_lng`, `userforms_lng` e `cnst_lng` dell'.xlam), per i comandi di Excel quelli dell'interfaccia inglese di Microsoft.
- **Sito**: i collegamenti aprono le pagine sotto `/en/` quando il riquadro è in inglese.

### Come si porta uno strumento

0. Verifica che cosa offre già Excel recente, su web e desktop, nella documentazione Microsoft attuale. Se lo strumento non aggiunge nulla non si porta; altrimenti annota in `docs/porting-notes.md` che cosa ha in più.
1. Leggi la maschera e il modulo VBA (estratti con `olevba` dall'asset `.xlam` della release).
2. Scrivi la logica in `packages/esk-core/src` come funzioni pure su matrici, con i test che riproducono i casi VBA.
3. Se lo strumento trasforma una cella alla volta, la logica è una `CellTransform` e la maschera usa `CellTool` (intervallo, anteprima, celle nascoste ed esecuzione sono già pronti). Altrimenti scrivi l'adattatore in `packages/addin/src/excel/tools.ts` e, se serve l'anteprima, una funzione in `esk-core/src/previewTools.ts` da mostrare con `PreviewPanel`.
4. Scrivi la maschera in `packages/addin/src/ui`, con i testi in `it.json` e `en.json`, e aggiungila a `ui/registry.tsx` (elenco, ricerca e comando `open<Id>` nascono da lì).
5. Non toccare il manifest: lo strumento compare da solo nell'elenco e nella sua categoria.

## Licenza

GPL-3.0-or-later ([LICENSE](LICENSE)), come ESK desktop, con un permesso aggiuntivo per usare ESK Neo insieme a Office.js ([LICENSE-EXCEPTION.md](LICENSE-EXCEPTION.md)). © 2017-2026 Enrico Galli.

- **Office.js** è di Microsoft e non è libera. ESK Neo non la contiene: la pagina la carica dai server Microsoft. Non va copiata nel repository né nel programma compilato.
- **Componenti di terze parti**: `npm run build` ne scrive l'elenco, con i testi delle licenze, in `dist/third-party-licenses.txt`. Comprende solo quelli finiti davvero nel programma.
  Prima di aggiungere una dipendenza, controlla che la sua licenza sia compatibile con la GPL 3.0 (MIT, BSD, ISC, 0BSD e Apache-2.0 lo sono).
- **Contributi**: l'eccezione vale solo se la concede ogni autore del codice. Chi propone una modifica la rilascia alle stesse condizioni, eccezione compresa.
