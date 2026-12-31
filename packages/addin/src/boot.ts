import { betaProgram, ownKey, wantsBeta } from "./channel";
import { showCrash } from "./crash";

/** Primo codice eseguito: sceglie quale programma avviare (vedi channel.ts). */
async function start(): Promise<void> {
  if (wantsBeta()) {
    window.eskChannelKey = ownKey();
    try {
      await import(/* @vite-ignore */ betaProgram());
      return;
    } catch (e) {
      // La BETA non si carica: meglio la versione installata che un riquadro vuoto
      console.error(e);
    }
  }
  await import("./main");
}

start().catch((e: unknown) => showCrash(e));
