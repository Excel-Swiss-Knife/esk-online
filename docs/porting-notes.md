# Note di porting

Riferimento: ESK 26.1.0, asset `Excel_Swiss_Knife_26.1.0_PORTABLE.xlam` della release v26.1.0, estratto con `olevba`.

## Tempi

Misurati il 21 dicembre 2026 sul lavoro di Claude (lettura del VBA, scrittura del codice, test), senza la prova in Excel reale.

| Fase | Tempo | Note |
|---|---|---|
| Lettura piano ed estrazione VBA dei 3 strumenti | ~5 min | olevba sull'.xlam, testi delle maschere dai flussi binari |
| esk-core: logica dei 3 strumenti + area dati + 31 test (5 su area dati e utilità) | ~5 min | |
| Adattatore Office.js + 3 maschere React + i18n | ~5 min | |
| Manifest, icone, GitHub Actions, prova con Office simulato | ~5 min | |
| **Totale Claude** | **~20 min** | per i 3 strumenti più tutta l'infrastruttura comune |

| Strumento | Righe VBA (senza commenti) | Righe TypeScript logica | Righe adattatore + maschera | Test |
|---|---|---|---|---|
| Elimina spazi | 209 | 85 | ~25 + 55 | 8 |
| Dividi colonna | 312 (form + engine + token) | 137 | ~30 + 126 | 9 |
| Righe duplicate | 351 | 164 | ~50 + 171 | 9 |

**Cosa vuol dire per il piano.** Il tempo di scrittura del codice non è il collo di bottiglia: con Claude uno strumento
verde si porta in pochi minuti. I tempi reali dipendono da quanto serve per **provare in Excel e correggere**, che è lavoro di Enrico.
Il prossimo dato da raccogliere è quindi: quanto tempo serve a Enrico per provare questi 3 strumenti su web e desktop
e quanti giri di correzione servono. Con quel numero si ricalibrano le fasi del piano. Annotalo qui sotto.

| Prova | Piattaforma | Tempo | Problemi trovati |
|---|---|---|---|
| 21/12/2026, primo test di Enrico | Excel web | | Nessuno: i tre strumenti hanno eseguito le operazioni come previsto. Unico intoppo prima del test: il manifest salvato con Ctrl+S dal browser non era valido (risolto scaricando il file direttamente). |
| 22/12/2026, test di Enrico dal PC di casa (account personale, manifest da cartella condivisa) | Excel Windows | | Nessuno: i tre strumenti del prototipo funzionano anche su desktop. |
| 23/12/2026, test di Enrico sulla 0.2.0 | Excel | | Nessuno: tutti i 14 strumenti funzionano. Apprezzati l'aspetto e Ctrl+Z. |

## Differenze rispetto a ESK desktop

### Comuni
- **Nessuna modalità batch** (elaborazione di altri file su disco): un add-in vede solo la cartella di lavoro aperta.
- **Nessun backup del foglio**: le modifiche fatte con Office.js si annullano con Ctrl+Z, cosa che in VBA non era possibile.
- **Nessuna barra di avanzamento**: l'elaborazione avviene in memoria e si scrive in blocco. Da rivalutare con intervalli di 100.000 righe.
- **Opzioni "Ultime"**: si ricordano automaticamente nel browser. "Ripristina predefinite" equivale a "Default" (non c'è ancora in Elimina spazi, Dividi colonna, Righe duplicate, Concatena).
- **Si scrivono solo le celle che cambiano**: le altre mantengono formule e formati.
- Il campo intervallo segue la selezione del foglio; con una sola cella selezionata propone l'area dati attorno, come ESK desktop.

### Elimina spazi
- "Spazi eccessivi all'interno": VBA comprimeva solo una sequenza su due quando erano vicine (`"a  b  c"` → `"a b  c"`, effetto della regex `(\S)\s{2,}(\S)`); qui si comprimono tutte.
- Testo che sembra un numero (`" 12 "`): VBA lo saltava per via di `IsNumeric`; qui viene ripulito (e Excel lo converte in numero, come se si digitasse). I codici con zeri iniziali o più di 15 cifre (`" 007 "`) restano testo.
- Con le opzioni singole (iniziali/finali/interni) VBA sostituiva **sempre** le formule col valore; qui solo se il risultato cambia.
- "Mantieni le formule" non racchiude di nuovo in TRIM una formula che lo è già.
- Un risultato che inizia con `=`, `+`, `-` o `@` (`" -abc"`) si scrive come testo, altrimenti Excel lo leggerebbe come formula.

### Dividi colonna
- Testo che inizia con un delimitatore: VBA perdeva il primo pezzo vuoto (`";a;b"` → `a | b`); qui si comporta come in mezzo al testo e come Testo in colonne di Excel (`"" | a | b`).
- I numeri si dividono sul loro valore con il punto decimale (`1.5`), non con la virgola del formato italiano come faceva `CStr`. Da decidere se usare il testo visualizzato.

- "A capo" divide sia Alt+Invio (LF) sia CRLF; in VBA cercava solo CRLF, che nelle celle digitate a mano non c'è mai.

### Strumenti cella per cella (0.2.0)
Maiuscole, Vocali accentate, Aggiungi testo, Estrai, Cancella/sostituisci caratteri, Ricodifica, Numeri testuali, Zeri iniziali, Arrotonda.
- **Anteprima** delle prime modifiche per tutti; in VBA c'era solo in Aggiungi testo.
- Date: si lavora sul testo visualizzato, i numeri usano il separatore decimale di Excel.
- Il risultato diventa numero solo se è scritto nel formato locale. `007`, `1.234` e i codici di più di 15 cifre restano testo, così non si perdono cifre.
- Celle con errori e celle il cui valore non cambia non si toccano (le formule con risultato già giusto restano formule).
- **Vocali accentate**: VBA, se nella cella c'erano sia `è` sia `È`, convertiva solo la minuscola; qui entrambe.
- **Aggiungi testo**: le virgolette nel testo aggiunto alle formule vengono raddoppiate (in VBA la formula dava errore).
- **Estrai**: con "separa i gruppi con" non resta un separatore in fondo.
- **Cancella/sostituisci caratteri**: sostituzione in un solo passaggio (il testo sostitutivo non viene sostituito a sua volta); l'opzione Unicode non cancella più `€`, `’` e gli altri caratteri che sono nell'elenco.
- **Ricodifica**: aggiungere un valore già presente aggiorna la sostituzione. I file `.sub` sono compatibili con ESK desktop nei due sensi.
- **Numeri testuali**: le migliaia devono essere a gruppi di tre (`192.168.1.1` non diventa un numero). Si accettano `€ 5`, `123-` e `7%`. Le date scritte come testo non si convertono. Il formato Generale si applica solo alle celle convertite (VBA lo applicava a tutte, date comprese). I codici con più di 15 cifre intere restano testo, perché Excel ne perderebbe le ultime, e dopo l'esecuzione si dice quanti sono.
- **Zeri iniziali**: con i negativi il segno resta davanti (`-5` → `-005`).
- **Arrotonda**: le date non si toccano.

### Concatena colonne e righe
- Le righe nascoste non vengono modificate (VBA ne svuotava la prima cella) e le colonne nascoste, che non vengono unite, non si eliminano.
- La destinazione deve essere sullo stesso foglio. Se contiene dati serve la spunta "Sovrascrivi"; se è tra le colonne da eliminare lo strumento si ferma.
- "A capo" inserisce LF, come Alt+Invio.

### Righe duplicate
- Stessi criteri di VBA (maiuscole/minuscole distinte, 1 e "1" uguali) ma con una mappa invece del doppio ciclo: molto più veloce su intervalli grandi.
- Il rapporto finale appare nel riquadro invece che in un MsgBox.
- Il colore si sceglie con il selettore del browser.

### Dividi foglio in più fogli/file (0.3.0)
- **File separati**: un add-in non può scrivere in una cartella, quindi i file si scaricano (uno per uno o in un unico .zip) oppure si aprono come nuove cartelle da salvare. Excel web non permette nemmeno di leggere il file .xlsx aperto (`getFileAsync` lì dà solo PDF): i file si costruiscono da valori e formati letti con Office.js (`esk-core/src/xlsx.ts`).
- Formati dei file: .xlsx e .csv (delimitatore a scelta, UTF-8). Non ci sono PDF, .xls, .ods, .txt e XML.
- Nei file .xlsx si conservano valori, formule, formati delle celle, celle unite, formattazione condizionale, tabelle (con lo stile), larghezze e altezze. Mancano convalide, commenti, immagini, grafici e impostazioni di pagina.
- **Formule** (senza "Solo valori"): i riferimenti seguono le righe copiate e gli intervalli si restringono, come se le altre righe fossero state eliminate; una quota sul totale diventa quindi una quota sul totale della parte. In VBA i riferimenti si spostavano soltanto, e puntavano a righe sbagliate. Vedi `esk-core/src/moveFormula.ts`.
  - Nei nuovi fogli le celle rimaste fuori si leggono dal foglio di partenza.
  - Nei file diventano valori le formule che usano celle rimaste fuori, altri fogli, nomi definiti, matrici dinamiche, LET/LAMBDA o funzioni personalizzate. In entrambi i casi anche INDIRETTO, SCARTO e CELLA. Il riquadro dice quante sono.
- **Formattazione condizionale nei file**: non si trasferiscono le regole che confrontano righe vicine quando mancano righe in mezzo, quelle che usano celle rimaste fuori e i set di icone a stelle, triangoli e riquadri. I bordi delle regole non si copiano.
- Se l'intervallo è una tabella (divisa per righe, con una riga di intestazione) ogni parte è di nuovo una tabella.
- Il foglio di partenza non viene toccato: VBA toglieva il filtro automatico e separava le celle unite.
- "Ogni N righe" conta le righe visibili; VBA contava anche quelle nascoste.
- "Sostituisci il foglio esistente" non elimina mai il foglio di partenza e agisce solo quando i nuovi fogli sono completi. Se qualcosa va storto i fogli già creati si eliminano.
- Le celle vuote diventano `(vuoto)` invece di `{Empty}`. Massimo 200 fogli per volta.
- Pulsante "Elimina i fogli appena creati" per tornare indietro.

### Copia/incolla celle visibili (0.3.0)
- Solo dentro la cartella di lavoro aperta; in VBA la destinazione poteva essere in un'altra cartella.
- Se la destinazione contiene dati serve la spunta "Sovrascrivi"; se si sovrappone alle celle da copiare lo strumento si ferma.

### Indice dei fogli (0.3.0)
- Manca la colonna "Tipo foglio": Office.js non vede i fogli grafico e i fogli macro.
- Usa lo stesso foglio `ESK_Sheets` di ESK desktop.

### Elimina righe/colonne vuote o nascoste (0.4.0)
- Una riga è vuota se lo è in tutto il foglio. In VBA, con "Considera vuote anche le formule", bastava che fosse vuota nell'intervallo e si perdevano i dati ai lati.
- Si agisce solo dentro l'intervallo; VBA per colonne e righe nascoste partiva sempre dalla prima. Le "prime N" restano quelle del foglio, contate dopo le altre eliminazioni.
- "Incolla valori prima di eliminare" funziona: in VBA la casella c'era ma non aveva effetto.
- Con righe o colonne nascoste da eliminare il filtro attivo viene tolto (VBA lo faceva per le colonne). Altrimenti il filtro resta e si elimina una riga alla volta, perché Excel salta le righe nascoste di un blocco.
- Con una sola cella selezionata si propone tutto il foglio: l'area dati attorno a una cella non contiene mai righe vuote.

### Elimina righe parzialmente vuote (0.4.0)
- La riga di intestazione non viene mai eliminata.

### Inserisci righe e Inserisci colonne (0.4.0)
- I subtotali sono formule `SUBTOTAL(9;…)` (SUBTOTALE) invece di valori: si aggiornano e non si sommano tra loro. Le righe filtrate non si contano.
- Si sommano solo i campi con numeri; VBA scriveva 0 sotto i testi e sommava le date.
- L'ultimo subtotale "ogni N" va in una riga inserita: VBA lo scriveva sopra ciò che c'era sotto la tabella.
- "Ripeti la riga superiore" vale anche con "a ogni cambiamento"; in VBA non aveva effetto.

### Riempi celle vuote e Togli le ripetizioni (0.4.0)
- Riunisce Riempi in basso, Riempi a destra e i due annullamenti di ESK desktop.
- La domanda sulle formule con risultato vuoto è diventata una casella (VBA controllava solo la prima formula).
- Anche "Togli le ripetizioni" salta le celle nascoste.

### Svuota celle apparentemente vuote (0.4.0)
- Le formule si toccano solo con la loro casella: in VBA "solo spazi" svuotava anche quelle con risultato vuoto.
- Con entrambe le caselle si svuotano anche le celle con spazi e caratteri non stampabili insieme.

### Celle duplicate (0.4.0)
- Si modificano solo le celle duplicate; VBA riscriveva l'intero intervallo come valori e le altre formule andavano perse.
- Le celle con errori non si confrontano (in VBA fermavano la procedura).
- Il riepilogo `ESK_Report` si riscrive e non diventa il foglio attivo.

### Elenco univoco (0.4.0)
- Se la destinazione contiene dati serve la spunta "Sovrascrivi".
- Date e numeri mantengono il formato; le formule con risultato vuoto non diventano una voce.
- Tipo "Numeri" o "Testo": VBA, se c'erano sia costanti sia formule, finiva per considerare tutte le celle.

### Compatta, Specchia, Ordina in modo casuale e Mescola (0.5.0)
- Le formule seguono i dati: un riferimento a una cella spostata punta alla sua nuova posizione e il risultato non cambia (`relocateFormula`). In VBA Specchia copiava il testo della formula senza adattarla e gli altri tre strumenti la trasformavano in valore.
- Diventano valori, e il riquadro dice quante sono: le formule con intervalli le cui celle si sparpagliano, con INDIRETTO, SCARTO e CELLA, e tutte se nell'intervallo c'è una matrice dinamica. Le formule fuori dall'intervallo non si adattano.
- Le funzioni che dipendono dall'ordine (per esempio INDICE con una posizione fissa) possono dare un altro risultato.
- I bordi restano dove sono; si spostano carattere, riempimento, allineamento e formato numerico. Un riempimento bianco si perde, perché Excel non lo distingue da "nessun riempimento".
- Le celle vuote con una formula contano come vuote per Compatta, ma non vengono cancellate.
- Le disposizioni casuali sono tutte ugualmente probabili; il metodo di VBA ne favoriva alcune.
- Con celle unite nell'intervallo lo strumento si ferma. Manca "Chiudi dopo l'esecuzione".
- Mescola in un altro punto: se la destinazione contiene dati serve la spunta "Sovrascrivi".

### Riempi con numeri casuali (0.5.0)
- Gli estremi hanno la stessa probabilità degli altri numeri; in VBA la metà.
- Se i numeri diversi non bastano per evitare i duplicati lo strumento lo dice prima di scrivere. Massimo 500.000 celle.

### Aggiungi SE.ERRORE e Sostituisci risultato delle formule (0.5.0)
- Una formula come `=SE.ERRORE(A1;0)+B1` viene racchiusa: VBA la saltava perché inizia con SE.ERRORE.
- Le due finestre di richiesta sono diventate campi, con l'anteprima. Rilanciare lo strumento con gli stessi valori non racchiude di nuovo le formule.

### Percentuali in numeri (0.5.0)
- Le formule restano formule (`=(A1/B1)*100`), a scelta; in VBA diventavano valori. Lo stile della cella non torna a "Normale", cambia solo il formato numerico.

### Crea fogli da un elenco, Ordina i fogli, Mostra i fogli nascosti (0.5.0)
- Crea fogli: i nomi già esistenti si saltano e vengono elencati. Le date diventano il testo che si vede nella cella. Massimo 200 fogli per volta.
- Ordina i fogli: Office.js non sa quali schede sono selezionate, quindi per ordinarne solo una parte si scelgono il primo e l'ultimo foglio. I numeri seguono il loro valore (Foglio2 prima di Foglio10).
- Mostra i fogli nascosti: si sceglie quali; spostarli in fondo è una casella, in VBA avveniva sempre.

### Clic destro, preferiti e ultimi usati (0.6.0)
- Un componente può aggiungere **una sola voce** al clic destro sulle celle ([OfficeMenu](https://learn.microsoft.com/en-us/javascript/api/manifest/officemenu)): qui è un menu fisso, senza sottomenu. Non ci sono voci per le schede dei fogli, le intestazioni di riga e colonna e le pivot, che ESK desktop aveva.
- Su Excel desktop il menu **non compare dentro le tabelle** di Excel, che hanno un clic destro diverso; su Excel web sì ([office-js#6612](https://github.com/OfficeDev/office-js/issues/6612)).
- Le voci sono quelle del menu Celle di ESK desktop già portate online. Mancano formato numerico, copia come e incolla valori, che online non ci sono ancora.
- Senza puntini la voce agisce subito sulla selezione (le "CTX" di VBA); con i puntini apre lo strumento. Le voci immediate non chiedono conferma, perché Ctrl+Z annulla, e se non c'è nulla da modificare aprono lo strumento con un avviso.
- Le voci immediate mantengono le formule (VBA le trasformava in valori) e saltano le celle nascoste, anche nelle conversioni tra testo e numeri. "Testo in numeri" usa gli ultimi separatori scelti nello strumento.
- Ultimi usati: 5, come "LastRunLimit" ma non configurabile. Conta l'esecuzione, non l'apertura. I preferiti non si ripetono tra gli ultimi usati.
- Preferiti e ultimi usati stanno nel browser (o nel PC) dell'utente, come le opzioni: valgono per tutti i file ma non passano da un computer all'altro, e "Ripara" li azzera.

### Donazioni e sito web
- Il promemoria per le donazioni è un riquadro sotto il risultato di uno strumento, non una finestra: non blocca il lavoro. Compare dopo un numero casuale di esecuzioni riuscite (25-50) e non più di una volta ogni 14 giorni; 180 giorni dopo aver aperto la pagina delle donazioni; mai più con "Non mostrare più". I valori sono in `esk-core/src/reminder.ts`.
- Il conteggio è un solo numero, resta sul dispositivo e non viene inviato. Contano anche le voci del clic destro, ma il promemoria aspetta il riquadro.
- Sulla barra ci sono Donazioni, Sito web e Informazioni. Le informazioni (versione, data di rilascio, licenza, autore, contatti) stanno nel riquadro, non in una finestra. "Contatti" apre la pagina del sito: niente form in finestra, email precompilata o social, che fanno comparire troppi avvisi di Excel.
- La data di rilascio è quella dell'ultimo commit del ramo pubblicato: non va scritta a mano.
- I siti si aprono con `openBrowserWindow` su desktop, che accetta solo http e https, e in una nuova scheda su Excel web, dove l'API non c'è; se il browser la blocca, i pulsanti della barra aprono le informazioni con i collegamenti ([Microsoft](https://learn.microsoft.com/javascript/api/requirement-sets/common/open-browser-window-api-requirement-sets)).

### Avviso dopo un aggiornamento
- `whatsNew.ts` ricorda sul dispositivo l'ultima versione vista e, se cambia il primo o il secondo numero, mostra negli elenchi una riga con il collegamento a eskneo.com/novita/. Resta finché non la si chiude o non si apre il collegamento.
- Non compare a chi usa ESK Neo per la prima volta, per le correzioni (1.0.1) e nella BETA, le cui versioni non sono nella pagina Novità. Nella pubblica si accende con `LAUNCHED`; la DEV la mostra anche prima, per poterla provare.

### Anteprima dal vivo (0.8.0, su tutti gli strumenti dalla 0.12.0)
- In ESK desktop non c'è. Elimina spazi e gli strumenti cella per cella mostrano le celle che cambiano, prima e dopo; Dividi colonna le colonne che si otterranno; Righe duplicate i gruppi trovati, con l'originale seguito dai duplicati.
- Gli altri strumenti di righe, colonne, celle e fogli mostrano il risultato nella sua posizione: in verde ciò che si aggiunge, barrato ciò che sparisce, in azzurro ciò che si sposta, in giallo ciò che verrà sovrascritto. Se la destinazione contiene già dei dati il riquadro lo dice prima di eseguire.
- **Senza anteprima, per scelta**: Indice dei fogli (non ha opzioni e scrive solo in un foglio suo) e Mostra i fogli nascosti (l'elenco da spuntare è già l'anteprima).
- I calcoli sono in `esk-core/src/preview.ts` e `previewTools.ts` e usano le stesse funzioni dell'esecuzione. Ogni funzione `build…Preview` restituisce una `PreviewTable`, che `ui/Preview.tsx` disegna sempre allo stesso modo: per un altro strumento basta una nuova funzione.
- L'intervallo si legge una volta e a ogni opzione si ricalcola in memoria. Si rilegge quando cambia la selezione o il contenuto del foglio (`worksheets.onChanged`, ExcelApi 1.9; dove manca, solo dopo l'esecuzione).
- Si leggono al massimo 20.000 celle (5.000 righe in Dividi colonna): oltre, l'anteprima e i suoi conteggi riguardano le prime righe e il riquadro lo dice. In elenco ci sono al massimo 50 righe e 12 colonne.
- Oltre quel limite Compatta (in verticale), Specchia (righe), Ordina in modo casuale (righe) e Mescola non hanno anteprima: per sapere che cosa finisce in alto servirebbero tutte le celle. Si possono eseguire lo stesso.
- Strumenti casuali: i numeri nascono da un seme, lo stesso per anteprima ed esecuzione, quindi Esegui dà proprio ciò che si vede. "Rimescola" cambia il seme; dopo ogni esecuzione cambia da solo.
- Inserisci righe e colonne: il subtotale è mostrato come Σ se ci sono celle nascoste, errori o altri subtotali, perché il risultato di SUBTOTALE dipende da loro.
- Dopo aver eliminato righe o colonne il campo intervallo si accorcia (0.14.1), e con lui la selezione nel foglio se è ancora quella: prima comprendeva le righe rimaste vuote, o dati saliti da sotto, e l'anteprima proponeva di eliminare anche quelli. Se Ctrl+Z rimette le celle com'erano, torna l'intervallo di prima. Allo stesso modo si allunga dopo Inserisci righe e Inserisci colonne, che lasciavano fuori gli ultimi dati. Uno strumento nuovo che elimina o inserisce passa da `range.resizing` (`ui/common.tsx`).
- Righe duplicate: i colori oltre i 13 di base non cambiano più a ogni esecuzione, così l'anteprima mostra quelli veri.

### Routine (0.13.0)
In ESK desktop non esistono. Una Routine è una sequenza di strumenti che si registra usandoli, si ritocca e si rilancia su altri dati. Nel codice si chiamano ancora `recipe`, il primo nome scelto.
- **Registrazione** (`addin/src/recording.ts`): si sceglie la tabella, poi ogni Esegui diventa un passaggio con le sue opzioni. `recorded()` avvolge l'esecuzione dentro gli strumenti e i comandi immediati del clic destro. Se le celle sono fuori dalla tabella, o lo strumento non è ammesso, il riquadro dice perché il passaggio non c'è.
- **Colonne**: si ricordano per intestazione, senza badare a maiuscole e spazi, o per posizione (`#3`) se la tabella non ha intestazioni. Se una manca la Routine non parte e chiede quale usare; la scelta vale solo per quella volta.
- **Strumenti ammessi**: i 12 cella per cella, Elimina spazi, Dividi colonna, Concatena colonne (sul posto), Righe duplicate, Elimina righe/colonne (senza quelle nascoste), Elimina righe parzialmente vuote, Riempi celle vuote, Svuota celle. L'elenco è `RECIPE_TOOLS` in `esk-core/src/recipes.ts`.
- **Anteprima**: `simulateRecipe` calcola tutta la sequenza in memoria con le stesse funzioni degli strumenti. Le formule non si ricalcolano: si vede il risultato attuale e il riquadro lo dice.
- **Esecuzione** (`addin/src/excel/recipes.ts`): tutti i passaggi in un solo `Excel.run`, perché gli adattatori accettano un contesto già aperto. Se uno non riesce ci si ferma lì e il riquadro dice quale e perché.
- **Ctrl+Z**: uno solo con `mergeUndoGroup` (ExcelApi 1.20); dove manca, uno per ogni modifica, e il messaggio lo dice.
- **Intero foglio**: la tabella attorno a una cella finisce alla prima riga vuota, quindi per eliminare le righe vuote serve questa opzione. Se sotto restano dati il riquadro lo segnala.
- **Salvataggio**: con i preferiti, nel browser. "Ripara" le cancella: per questo c'è l'esportazione in un file `.json`, che serve anche a passare le Routine ad altri.

### Preferiti e Routine sulla barra (0.14.0)
- Il gruppo "I miei strumenti" ha due pulsanti, che aprono il riquadro sui soli preferiti o sulle sole Routine (`openFavorites`, `openRoutines`). Mentre si registra una Routine il secondo apre l'elenco completo, perché servono gli strumenti.
- I pulsanti di una barra sono fissi: i singoli preferiti non possono comparirvi uno per uno.
- È un gruppo a parte: vedi "Pulsanti grandi sulla barra".

### Genera codice SQL (INSERT) (0.11.0)
Riferimento: `frmGenerateSQL` di ESK 27.0.0. La logica è in `esk-core/src/sql.ts`.
- "Altro" diventa MySQL, PostgreSQL e SQLite, perché cambiano virgolette dei nomi, tipi e date (`DATE '…'` in SQLite è un errore).
- Il tipo di una colonna si ricava da tutte le righe, non dalla prima cella piena, e ci sono anche "Data e ora" (VBA perdeva l'orario) e "Vero/falso". La lunghezza proposta cresce se i testi superano i 50 caratteri.
- Una cella incompatibile con il tipo scelto blocca la generazione e viene indicata; in VBA produceva codice non valido. Un testo che è un numero nel formato di Excel ("12,5") si converte. Le celle con errori diventano `NULL`; le righe del tutto vuote si saltano.
- SQL Server: date in un formato che non dipende dalla lingua del server, `N'…'` per i caratteri fuori da Latin-1, al massimo 1000 righe per INSERT ([Microsoft](https://learn.microsoft.com/en-us/sql/t-sql/queries/table-value-constructor-transact-sql)).
- Access: niente commenti e sempre un INSERT per riga, le uniche forme che accetta. MySQL: le barre rovesciate si raddoppiano. `COMMIT` come in VBA; SQLite apre anche la transazione.
- TRUNCATE, CREATE e DROP sono una scelta sola, perché in VBA si escludevano già a vicenda. In Access e SQLite "Svuota" scrive `DELETE FROM`.
- I nomi sono proposti già corretti, con le stesse regole e parole riservate di VBA; in più non possono ripetersi e la tabella può avere lo schema (`dbo.Vendite`).
- I preset `.cpr` sono gli stessi di ESK desktop, che però non conosce i tipi "Data e ora" e "Vero/falso".
- Dalla 0.14.2 sta in "Importa ed esporta"; prima era in Fogli.

### Trasponi colonne in righe, unpivot (0.11.0)
Riferimento: `frmAdvancedPivot` di ESK 27.0.0. La logica è in `esk-core/src/unpivot.ts`.
- Le colonne fisse e le righe di intestazione proposte si ricavano, come in VBA, dalle celle vuote nell'angolo; se non ce ne sono, le colonne fisse sono le prime che non contengono solo numeri.
- Date e formati numerici si conservano (in VBA le date diventavano numeri) e i testi come "007" restano testi.
- Con più righe di intestazione si possono ripetere i valori delle celle unite. In VBA solo la prima colonna di ogni gruppo aveva l'intestazione.
- I nomi delle nuove colonne si scelgono; in VBA erano "Var1" e "Data". Il risultato può andare anche a partire da una cella.
- L'ordine predefinito è riga per riga; quello di VBA è "Una colonna di partenza alla volta". L'ordinamento crescente considera tutte le righe.
- `frmRowsToColumns`, l'operazione inversa, non è ancora portata.

### Riempi con testo casuale (0.14.2)
Riferimento: `frmRandomTxtFill` di ESK 27.0.0. La logica è in `esk-core/src/randomText.ts`, gli elenchi in `names.ts`.
- I nomi italiani sono quelli di ESK desktop; l'elenco inglese è nuovo. L'elenco proposto segue la lingua del riquadro.
- Il testo resta testo anche se somiglia a un numero, a una data o a una formula.
- Il Lorem ipsum finisce con una frase o una parola intera quando i limiti lo permettono.
- Al massimo 100.000 celle, meno se i testi sono lunghi. Non è un generatore di password: i valori nascono da un seme, per poter mostrare l'anteprima.

### Copia come (0.14.2)
Riferimenti: `frmCopyRangeAs`, `RangeToTxt` e `frmExportRangeToASCII` di ESK 27.0.0, qui un solo strumento. La logica è in `esk-core/src/copyAs.ts`.
- In JSON numeri e valori logici restano tali, le date sono nel formato ISO e gli errori diventano `null`. Le intestazioni ripetute ricevono un numero, altrimenti un valore andrebbe perso.
- In Markdown si proteggono `|` e `\`, e gli a capo diventano `<br>`.
- Il testo si copia subito; se Excel non lo permette resta nel riquadro, da copiare o salvare. I CSV hanno il BOM, senza il quale Excel sbaglia le lettere accentate.
- Non portata: la divisione della tabella ASCII secondo le interruzioni di pagina.

### Importa ed esporta (0.14.2)
- Pulsante della barra in un gruppo a parte (`openCategoryExchange`) e voce "Copia come..." nel clic destro (`openCopyAs`).

### Pulsanti grandi sulla barra (0.15.1)
- La dimensione delle icone non si imposta nel manifest: la decide Excel. Con più di tre pulsanti in un gruppo ne può mostrare alcuni piccoli ([Microsoft](https://learn.microsoft.com/office/dev/add-ins/design/add-in-commands)).
- Per questo "Strumenti" è diviso in due: "Strumenti" (Tutti gli strumenti, Testo, Numeri) e "Foglio di lavoro" (Righe e colonne, Celle, Fogli). Nessun gruppo ha più di tre pulsanti.
- Se la finestra è stretta Excel li rimpicciolisce comunque. Microsoft consiglia al massimo sei gruppi per scheda: ora sono cinque.

### Errori imprevisti
- Un errore durante il disegno, o un file del programma che non si carica, lasciava il riquadro bianco. Ora `crash.ts` mostra che cosa è successo con **Ricarica**, senza usare React né Fluent UI; se manca anche il primo file ci pensa uno script in `index.html`. Se è in uso la BETA c'è anche il pulsante per tornare alla versione normale.
- Sotto gli errori imprevisti di strumenti, clic destro e Routine ci sono **Copia dettagli** e il collegamento ai Contatti. Gli errori previsti (`ToolError`) restano com'erano: si spiegano da soli. Tra questi c'è una cella ancora in modifica, riconosciuta dal codice `InvalidOperationInCellEditMode`.
- I dettagli contengono versione, strumento, tipo di Excel, tipo e codice dell'errore e punto del programma. Il messaggio completo no, perché può citare dati del foglio: `esk-core/src/errorSummary.ts` ne riporta solo parti fisse riconosciute. Non contengono nemmeno il nome della Routine. Nulla viene inviato in automatico.
- Per risalire dal punto (`main-….js:riga:colonna`) al codice: ricompilare lo stesso commit e canale con `vite build --sourcemap`.

## Confronto con le funzioni integrate di Excel

Verifica del 26/12/2026 sulla documentazione Microsoft, per gli strumenti della 0.5.0.

| Strumento | In Excel recente | Che cosa aggiunge ESK |
|---|---|---|
| Specchia | Solo formule (DATI.ORDINA.PER, SCEGLI.RIGA) o una colonna d'appoggio | Sul posto, a gruppi, con formule e formati |
| Ordina in modo casuale, Mescola | Formule con MATR.CASUALE, che cambiano a ogni ricalcolo | Sul posto, risultato fisso, con formule e formati |
| Compatta | Vai a → Celle vuote → Elimina, solo in alto o a sinistra | Quattro direzioni, senza spostare le celle fuori dall'intervallo |
| Numeri casuali | MATR.CASUALE: si ricalcola e può ripetere i numeri | Numeri fissi, senza duplicati, decimali a scelta |
| Aggiungi SE.ERRORE | Nessun comando per più formule insieme | Tutto |
| Sostituisci risultato | Solo per gli zeri: opzione del foglio o formato numerico | Qualsiasi risultato e valore sostitutivo |
| Percentuali in numeri | Incolla speciale → Moltiplica per 100, poi cambio di formato | Un solo passaggio, solo sulle percentuali |
| Crea fogli da un elenco | Pagine filtro di una tabella pivot, che copiano la pivot | Fogli vuoti da un elenco |
| Ordina i fogli | Nessuna funzione trovata | Tutto |
| Mostra i fogli nascosti | Scopri accetta più fogli in Microsoft 365 | Solo i fogli "molto nascosti" e lo spostamento in fondo |

Verifica del 30/12/2026, per la 0.11.0:

| Strumento | In Excel recente | Che cosa aggiunge ESK |
|---|---|---|
| Genera codice SQL (INSERT) | Nessuna funzione trovata | Tutto |
| Trasponi colonne in righe | [Power Query](https://support.microsoft.com/en-us/Excel/unpivot-columns-power-query), su Windows e ora anche [sul web](https://support.microsoft.com/en-us/Excel/use-power-query-in-excel-for-the-web), dove però per creare le query serve un piano Business o Enterprise | Un solo passaggio senza query, anche con i piani personali sul web; intestazioni su più righe; celle vuote a scelta; formati conservati; risultato in qualsiasi cella. Power Query resta migliore se il risultato va aggiornato quando cambiano i dati |

Verifica del 31/12/2026, per la 0.14.2:

| Strumento | In Excel recente | Che cosa aggiunge ESK |
|---|---|---|
| Riempi con testo casuale | Nessuna funzione per i testi; solo formule con MATR.CASUALE e CODICE.CARATT, che si ricalcolano | Tutto |
| Copia come | Salva con nome in CSV, per un foglio intero; per Markdown, JSON e ASCII nessuna funzione trovata | Un intervallo qualsiasi, anche filtrato, direttamente negli appunti; separatore a scelta; Markdown, JSON e ASCII |

Verifica del 30/12/2026, per la 0.13.0:

| Funzione | In Excel recente | Che cosa aggiunge ESK |
|---|---|---|
| Routine | Macro VBA (solo desktop), [Office Scripts](https://support.microsoft.com/en-us/office/record-your-actions-as-office-scripts-453ab58d-708f-40a9-ab87-99a743bfa69a) (serve un piano Microsoft 365 che li comprende), Power Query (crea una copia dei dati) | Nessun codice; colonne trovate per nome; anteprima dell'intera sequenza prima di modificare il foglio; passaggi con gli strumenti di ESK; stesso comportamento su web e desktop |

## Checklist di prova in Excel

Su un foglio con dati di prova, su Excel web e su Excel per Windows:

- [ ] La scheda **ESK Neo** compare con "Tutti gli strumenti" e i menu Testo, Numeri, Righe e colonne, Celle, Fogli, Importa ed esporta; ogni voce apre lo strumento giusto.
- [ ] Per ogni strumento della 0.2.0: l'anteprima corrisponde al risultato; Ctrl+Z annulla.
- [ ] Ignora le celle nascoste: con un filtro attivo e con una colonna nascosta le celle non visibili restano intatte.
- [ ] Ricodifica: importare un file `.sub` di ESK desktop; esportare (su desktop il download potrebbe non partire).
- [ ] Concatena: sul posto e con destinazione; svuota ed elimina originali.
- [ ] Cliccando una cella dentro una tabella il campo intervallo propone l'area dati; cambiando selezione si aggiorna.
- [ ] Elimina spazi: tutte le opzioni; una formula con spazi con e senza "Mantieni le formule"; Ctrl+Z annulla.
- [ ] Dividi colonna: delimitatore `;`, più delimitatori (`-` e `--`), Spazio e A capo; inserire colonne sì/no; mantenere originale; sovrascrivere sì/no.
- [ ] Righe duplicate: evidenziare (un colore, colori diversi), cancellare, eliminare con dati sotto l'intervallo (non devono spostarsi), soglia minima, rapporto.
- [ ] Dividi foglio in fogli: per valore e ogni N righe; con un filtro attivo; da una tabella; elimina i fogli creati; sostituisci i fogli esistenti.
- [ ] Dividi foglio in file: lo .zip si scarica (web e desktop); "Apri in Excel"; i file si aprono senza avvisi e con i formati giusti.
- [ ] Dividi foglio con "Solo valori" disattivato, in fogli e in file: formule sulla riga, totali, riferimenti a tabelle, celle esterne; i file si aprono senza richieste di riparazione.
- [ ] Dividi foglio in file: celle unite, regole condizionali (colori, barre, icone) e stile della tabella.
- [ ] Copia celle visibili: da un intervallo filtrato verso un altro foglio e verso righe filtrate; testi come `007` restano testi.
- [ ] Indice dei fogli: i collegamenti funzionano; rilanciandolo si aggiorna.
- [ ] Dividi foglio con migliaia di righe non ordinate: tempi accettabili su web (si copia un blocco di righe contigue alla volta).
- [ ] Elimina righe/colonne: vuote; nascoste a mano, raggruppate e filtrate; con "Trasforma prima in valori"; righe vuote con un filtro attivo su altre righe.
- [ ] Inserisci righe: a ogni cambiamento con subtotali; numero preso da una colonna con riempimento; dentro una tabella di Excel.
- [ ] Riempi celle vuote: in basso, a destra, con righe filtrate; poi "Togli le ripetizioni" riporta allo stato iniziale.
- [ ] Svuota celle: con celle "fantasma" vere (per esempio `=""` incollato come valore), poi Vai a → Celle vuote le trova.
- [ ] Celle duplicate con foglio di riepilogo; Elenco univoco in un nuovo foglio e a partire da una cella.
- [ ] Specchia e Ordina in modo casuale: tabella con formule sulla riga, un totale fuori dall'intervallo e righe colorate; Ctrl+Z annulla anche i formati.
- [ ] Compatta nelle quattro direzioni; Mescola sul posto e in un altro foglio.
- [ ] Numeri casuali in un foglio vuoto, senza duplicati e con decimali.
- [ ] SE.ERRORE su formule con errori; Sostituisci risultato con 0; Percentuali con e senza formule.
- [ ] Crea fogli da un elenco; Ordina i fogli, tutti e in parte, con un foglio nascosto in mezzo; Mostra i fogli nascosti con lo spostamento in fondo.
- [ ] Clic destro su celle: compare ESK Neo; le voci immediate agiscono sulla selezione anche con il riquadro chiuso, Ctrl+Z annulla; quelle con i puntini aprono lo strumento. Provare anche dentro una tabella.
- [ ] Preferiti e ultimi usati restano dopo il riavvio di Excel e in un'altra cartella di lavoro.
- [ ] "Preferiti" e "Routine" sulla barra: compaiono dopo Ripara + Aggiungi; aprono il riquadro anche come primo clic dopo l'avvio.
- [ ] "Donazioni" e "Sito web" sulla barra aprono il browser, "Informazioni" il riquadro; con quali avvisi (web e desktop).
- [ ] Avviso dopo un aggiornamento: alla prima versione DEV con il secondo numero più alto compare in cima agli elenchi; "Scopri le novità" apre il browser; una volta chiuso non torna, nemmeno riavviando Excel.
- [ ] Anteprima dal vivo in Elimina spazi, Dividi colonna e Righe duplicate: si aggiorna cambiando opzioni, selezione, una cella del foglio e con Ctrl+Z; corrisponde al risultato.
- [ ] Dopo Esegui in Righe duplicate (eliminare), Elimina righe parzialmente vuote, Elimina righe/colonne, Concatena con eliminazione e nelle Routine: il campo intervallo e la selezione si accorciano, l'anteprima non propone altro; con Ctrl+Z tornano quelli di prima. In Inserisci righe e Inserisci colonne si allungano.
- [ ] Anteprima dal vivo negli altri strumenti (0.12.0): corrisponde al risultato, soprattutto con righe filtrate (Copia/incolla celle visibili, Elimina righe/colonne, Inserisci righe con subtotali), formule che si espandono e tabelle (Specchia, Compatta), date nei formati del PC.
- [ ] Routine: registrare almeno quattro passaggi, tra cui Righe duplicate (elimina) e Dividi colonna, e rilanciarli su un'altra tabella; il risultato corrisponde all'anteprima.
- [ ] Routine: **un solo Ctrl+Z** annulla tutto, comprese righe eliminate e colonne inserite (web e desktop).
- [ ] Routine: colonna mancante; "Intero foglio" con righe vuote in mezzo; tabella di Excel; foglio protetto.
- [ ] Routine: esporta e importa su web e desktop; la registrazione prosegue passando da uno strumento all'altro con i pulsanti della barra.
- [ ] "Rimescola" in Mescola celle, Ordina in modo casuale e Riempi con numeri casuali: Esegui dà ciò che si vede.
- [ ] Genera codice SQL: date, numeri con decimali e testi con apostrofi; "Copia" e "Salva in file .sql" su web e desktop; il codice funziona nel database; preset `.cpr` di ESK desktop.
- [ ] Riempi con testo casuale: nomi, caratteri (solo cifre: restano testo) e Lorem ipsum; "Rimescola"; Ctrl+Z.
- [ ] "Importa ed esporta" sulla barra e "Copia come..." nel clic destro compaiono dopo Ripara + Aggiungi e aprono il riquadro.
- [ ] Con la finestra a tutto schermo i pulsanti della barra sono tutti grandi, anche "Righe e colonne", "Celle" e "Fogli" (0.15.1, dopo Ripara + Aggiungi).
- [ ] Copia come: ogni formato incollato in un altro programma; date e decimali; righe filtrate; "Copia" e "Salva" su web e desktop.
- [ ] Trasponi colonne in righe: tabella semplice; due righe di intestazione con celle unite; colonne con date; in un nuovo foglio e a partire da una cella; Ctrl+Z.
- [ ] Copia dettagli negli appunti, su web e desktop, e collegamento ai Contatti (serve un errore imprevisto: per esempio Elimina spazi su un foglio protetto).
- [ ] Esegui mentre si sta scrivendo in una cella: il messaggio dice di confermare la modifica, senza "Copia dettagli".
- [ ] Tema scuro di Office: il riquadro è leggibile.
- [ ] Intervallo di 10.000+ righe: tempi accettabili su web.
- [ ] Dimostrazione (`/demo/`): su computer e telefono, in italiano e in inglese; i quattro strumenti, una Routine, Annulla e Ricomincia.

## Prove automatiche

Le versioni 0.4.0, 0.5.0, 0.6.0, 0.8.0, 0.11.0, 0.12.0, 0.13.0, 0.14.0, 0.14.1 e 0.14.2 sono state provate con Excel simulato (un Office.js in memoria), non ancora in un Excel vero; i file .xlsx creati si aprono in LibreOffice, che ne ricalcola le formule, e openpyxl.
Restano ipotesi da confermare in Excel: per la 0.4.0, le celle "fantasma" riconosciute con `valueTypes` e l'eliminazione di righe con un filtro attivo; per la 0.5.0, lo spostamento dei fogli nascosti e i formati spostati con `setCellProperties`; poi il download dal riquadro su desktop, `createWorkbook` su web e le righe filtrate lette con `rowHidden`.
API oltre il minimo del manifest (ExcelApi 1.7; il runtime condiviso, richiesto anch'esso, porta il minimo effettivo a Excel 2021): 1.9 per Dividi foglio, Copia celle visibili, Elimina righe/colonne, Inserisci righe e Inserisci colonne (che altrimenti avvisano), 1.9 per le celle nascoste e 1.11 per il separatore decimale, entrambe con ripiego se mancano. 1.9 anche per spostare i formati (casella disattivata se manca), 1.12 per riconoscere le matrici dinamiche e 1.13 per le celle unite (controlli saltati se mancano).
