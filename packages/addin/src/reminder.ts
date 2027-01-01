/** Promemoria per le donazioni. Il conteggio resta nel browser o nel PC dell'utente e non viene inviato a nessuno. */
import { countRun, isReminderDue, newReminder, reminderShown, reminderThanked, type ReminderState } from "@esk/core";
import { read, write } from "./store";

type Listener = () => void;
const listeners = new Set<Listener>();

const load = (): ReminderState => ({ ...newReminder(), ...(read("reminder") as Partial<ReminderState> | null) });
const save = (state: ReminderState) => write("reminder", state);

/**
 * Da chiamare dopo un'esecuzione riuscita.
 * @param canShow false per le azioni del clic destro: contano, ma il promemoria aspetta il riquadro
 */
export function noteRun(canShow: boolean): void {
  const now = Date.now();
  let state = countRun(load());
  if (canShow && isReminderDue(state, now)) {
    state = reminderShown(state, now);
    listeners.forEach((l) => l());
  }
  save(state);
}

export function subscribeReminder(l: Listener): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

export const thankReminder = () => save(reminderThanked(load(), Date.now()));
export const stopReminder = () => save({ ...load(), off: true });
