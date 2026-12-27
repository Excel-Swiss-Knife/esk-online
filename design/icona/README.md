# Icona di ESK Online

"Lame a ventaglio", scelta da Enrico il 27/12/2026.

- `esk-online.svg`: disegno per tutte le misure da 32 pixel in su
- `esk-online-16.svg`: versione semplificata (senza perno) per i 16 pixel

Da questi disegni sono esportati i file `packages/addin/public/assets/esk-online-*.png` (16, 32, 64, 80, 128), usati dal manifest.

Excel conserva una copia delle icone, legata al loro indirizzo. Se il disegno cambia ancora:

- pubblica i nuovi file con un nome nuovo e aggiorna il manifest, così chi installa non riceve la copia vecchia;
- sostituisci anche i file con i nomi precedenti (`esk-*.png`, `esk-online-*.png`) senza eliminarli: chi ha già installato usa ancora quegli indirizzi.
