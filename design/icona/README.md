# Icona di Excel Swiss Knife

"Lame a ventaglio", scelta da Enrico il 27/12/2026. Dal 28/12/2026 la stessa forma ha due colori:

- **verde** per ESK desktop: `esk-desktop.svg`
- **blu** per ESK Neo: `esk-online.svg`

I file `-16.svg` sono la versione semplificata per i 16 pixel, gli altri valgono da 32 pixel in su. Il punto bianco del perno c'è in tutte le misure (Enrico, 01/01/2027).

Da `esk-online*.svg` sono esportati i file `packages/addin/public/assets/esk-online-blue-*.png` (16, 32, 64, 80, 128), usati dal manifest. Anche le icone delle categorie (`menu-*-blue-*.png`) sono blu: `#123a6b` per i contorni, `#1f78c8` per i tratti, `#7fd3f0` per i fondi.

Excel conserva una copia delle icone, legata al loro indirizzo. Se il disegno cambia ancora:

- pubblica i nuovi file con un nome nuovo e aggiorna il manifest, così chi installa non riceve la copia vecchia;
- sostituisci anche i file con i nomi precedenti (`esk-*.png`, `esk-online-*.png`, `menu-*.png`) senza eliminarli: chi ha già installato usa ancora quegli indirizzi.
