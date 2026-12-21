# Note di porting del prototipo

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
| | Excel Windows | | |

## Differenze rispetto a ESK desktop

### Comuni
- **Nessuna modalità batch** (elaborazione di altri file su disco): un add-in vede solo la cartella di lavoro aperta.
- **Nessun backup del foglio**: le modifiche fatte con Office.js si annullano con Ctrl+Z, cosa che in VBA non era possibile.
- **Nessuna barra di avanzamento**: l'elaborazione avviene in memoria e si scrive in blocco. Da rivalutare con intervalli di 100.000 righe.
- **Opzioni "Ultime"**: si ricordano automaticamente nel browser. Manca il pulsante "Default".
- **Si scrivono solo le celle che cambiano**: le altre mantengono formule e formati.
- Il campo intervallo segue la selezione del foglio; con una sola cella selezionata propone l'area dati attorno, come ESK desktop.

### Elimina spazi
- "Spazi eccessivi all'interno": VBA comprimeva solo una sequenza su due quando erano vicine (`"a  b  c"` → `"a b  c"`, effetto della regex `(\S)\s{2,}(\S)`); qui si comprimono tutte.
- Testo che sembra un numero (`" 12 "`): VBA lo saltava per via di `IsNumeric`; qui viene ripulito (e Excel lo converte in numero, come se si digitasse).
- Con le opzioni singole (iniziali/finali/interni) VBA sostituiva **sempre** le formule col valore; qui solo se il risultato cambia.
- "Mantieni le formule" non racchiude di nuovo in TRIM una formula che lo è già.
- Manca "Ignora le celle nascoste": da aggiungere (richiede di leggere righe e colonne nascoste).

### Dividi colonna
- Testo che inizia con un delimitatore: VBA perdeva il primo pezzo vuoto (`";a;b"` → `a | b`); qui si comporta come in mezzo al testo e come Testo in colonne di Excel (`"" | a | b`).
- I numeri si dividono sul loro valore con il punto decimale (`1.5`), non con la virgola del formato italiano come faceva `CStr`. Da decidere se usare il testo visualizzato.

### Righe duplicate
- Stessi criteri di VBA (maiuscole/minuscole distinte, 1 e "1" uguali) ma con una mappa invece del doppio ciclo: molto più veloce su intervalli grandi.
- Il rapporto finale appare nel riquadro invece che in un MsgBox.
- Il colore si sceglie con il selettore del browser.
- Lo strumento "Celle duplicate" (frmManageDuplicateCells) non è nel prototipo.

## Checklist di prova in Excel

Su un foglio con dati di prova, su Excel web e su Excel per Windows:

- [ ] La scheda **ESK Online** compare con 3 pulsanti e icone; ogni pulsante apre il riquadro sullo strumento giusto.
- [ ] Cliccando una cella dentro una tabella il campo intervallo propone l'area dati; cambiando selezione si aggiorna.
- [ ] Elimina spazi: tutte le opzioni; una formula con spazi con e senza "Mantieni le formule"; Ctrl+Z annulla.
- [ ] Dividi colonna: delimitatore `;`, più delimitatori (`-` e `--`), Spazio e A capo; inserire colonne sì/no; mantenere originale; sovrascrivere sì/no.
- [ ] Righe duplicate: evidenziare (un colore, colori diversi), cancellare, eliminare con dati sotto l'intervallo (non devono spostarsi), soglia minima, rapporto.
- [ ] Tema scuro di Office: il riquadro è leggibile.
- [ ] Intervallo di 10.000+ righe: tempi accettabili su web.
