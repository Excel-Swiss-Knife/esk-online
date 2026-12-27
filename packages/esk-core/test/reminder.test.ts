import { describe, expect, it } from "vitest";
import { REMINDER, countRun, isReminderDue, newReminder, reminderShown, reminderThanked, type ReminderState } from "../src";

const DAY = 24 * 60 * 60 * 1000;
const NOW = 1_800_000_000_000;
const runs = (state: ReminderState, n: number) => Array.from({ length: n }).reduce<ReminderState>(countRun, state);

describe("promemoria", () => {
  it("la soglia è casuale ma sta sempre tra minimo e massimo", () => {
    expect(newReminder(() => 0).threshold).toBe(REMINDER.minRuns);
    expect(newReminder(() => 0.9999).threshold).toBe(REMINDER.maxRuns);
  });

  it("compare solo quando gli utilizzi raggiungono la soglia", () => {
    const start = newReminder(() => 0);
    expect(isReminderDue(runs(start, REMINDER.minRuns - 1), NOW)).toBe(false);
    expect(isReminderDue(runs(start, REMINDER.minRuns), NOW)).toBe(true);
  });

  it("dopo una comparsa aspetta sia gli utilizzi sia i giorni di pausa", () => {
    const shown = reminderShown(runs(newReminder(() => 0), 30), NOW, () => 0);
    expect(shown.runs).toBe(0);
    const used = runs(shown, 200);
    expect(isReminderDue(used, NOW + (REMINDER.pauseDays - 1) * DAY)).toBe(false);
    expect(isReminderDue(used, NOW + REMINDER.pauseDays * DAY)).toBe(true);
    expect(isReminderDue(shown, NOW + 365 * DAY)).toBe(false);
  });

  it("chi apre la pagina delle donazioni ha una pausa lunga", () => {
    const thanked = runs(reminderThanked(newReminder(() => 0), NOW), 500);
    expect(isReminderDue(thanked, NOW + (REMINDER.thanksDays - 1) * DAY)).toBe(false);
    expect(isReminderDue(thanked, NOW + REMINDER.thanksDays * DAY)).toBe(true);
  });

  it("se disattivato non compare più", () => {
    expect(isReminderDue({ ...runs(newReminder(() => 0), 500), off: true }, NOW)).toBe(false);
  });
});
