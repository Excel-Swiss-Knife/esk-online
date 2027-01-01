/**
 * Promemoria che compare ogni tanto, dopo un numero casuale di utilizzi.
 * Lo stato è un semplice contatore che resta sul dispositivo dell'utente: non dice quali strumenti sono stati usati.
 */
export interface ReminderState {
  /** Utilizzi dall'ultima comparsa. */
  runs: number;
  /** Utilizzi necessari per la prossima comparsa, estratti a sorte ogni volta. */
  threshold: number;
  /** Non prima di questo momento (millisecondi). */
  notBefore: number;
  /** L'utente ha chiesto di non vederlo più. */
  off: boolean;
}

export const REMINDER = {
  minRuns: 25,
  maxRuns: 50,
  /** Giorni di pausa dopo una comparsa. */
  pauseDays: 14,
  /** Giorni di pausa dopo che l'utente ha aperto la pagina delle donazioni. */
  thanksDays: 180,
};

const DAY = 24 * 60 * 60 * 1000;

const drawThreshold = (random: () => number) => REMINDER.minRuns + Math.floor(random() * (REMINDER.maxRuns - REMINDER.minRuns + 1));

export function newReminder(random: () => number = Math.random): ReminderState {
  return { runs: 0, threshold: drawThreshold(random), notBefore: 0, off: false };
}

export function countRun(state: ReminderState): ReminderState {
  return { ...state, runs: state.runs + 1 };
}

export function isReminderDue(state: ReminderState, now: number): boolean {
  return !state.off && state.runs >= state.threshold && now >= state.notBefore;
}

/** Da applicare quando il promemoria viene mostrato: il conteggio riparte e c'è una pausa minima. */
export function reminderShown(state: ReminderState, now: number, random: () => number = Math.random): ReminderState {
  return { ...newReminder(random), off: state.off, notBefore: now + REMINDER.pauseDays * DAY };
}

/** Da applicare quando l'utente apre la pagina delle donazioni. */
export function reminderThanked(state: ReminderState, now: number): ReminderState {
  return { ...state, runs: 0, notBefore: now + REMINDER.thanksDays * DAY };
}
