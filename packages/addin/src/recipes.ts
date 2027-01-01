/** Le Ricette dell'utente: stanno con le opzioni e i preferiti, nel browser o nel PC. */
import { freeName, parseRecipes, serializeRecipes, type Recipe } from "@esk/core";
import { read, setView, write } from "./store";

/** Si rileggono ogni volta: un'altra cartella aperta ha il suo riquadro ma lo stesso archivio. */
export function loadRecipes(): Recipe[] {
  const saved = read("recipes");
  return Array.isArray(saved) ? saved : [];
}

const save = (recipes: Recipe[]) => write("recipes", recipes);

/** Aggiunge la Ricetta o ne aggiorna una con lo stesso id. Restituisce false se non si può salvare. */
export function saveRecipe(recipe: Recipe): boolean {
  const all = loadRecipes();
  return save(all.some((r) => r.id === recipe.id) ? all.map((r) => (r.id === recipe.id ? recipe : r)) : [...all, recipe]);
}

export const deleteRecipe = (id: string) => save(loadRecipes().filter((r) => r.id !== id));

export const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`;

/** Nome non usato da altre Ricette. */
export const freeRecipeName = (name: string, except?: string) =>
  freeName(
    name,
    loadRecipes()
      .filter((r) => r.id !== except)
      .map((r) => r.name),
  );

export function duplicateRecipe(recipe: Recipe): Recipe | null {
  const copy = { ...structuredClone(recipe), id: newId(), name: freeRecipeName(recipe.name) };
  return saveRecipe(copy) ? copy : null;
}

/** Aggiunge le Ricette di un file. Quelle con un nome già usato ne prendono uno nuovo. */
export function importRecipes(text: string): { count: number } | { reason: "invalid" | "newer" | "storage" } {
  const file = parseRecipes(text);
  if (!file.ok) return { reason: file.reason };
  const all = loadRecipes();
  for (const r of file.recipes) all.push({ ...r, id: newId(), name: freeName(r.name, all.map((x) => x.name)) });
  return save(all) ? { count: file.recipes.length } : { reason: "storage" };
}

/** Nome del file e contenuto, per una o più Ricette. */
export function recipesFile(recipes: Recipe[], name: string): { name: string; text: string } {
  return { name: `${name.replace(/[\\/:*?"<>|\x00-\x1f]+/g, "_").replace(/[. ]+$/, "") || "ESK"}.json`, text: serializeRecipes(recipes) };
}

let openId: string | null = null;

export const openedRecipe = (): Recipe | undefined => loadRecipes().find((r) => r.id === openId);

export function openRecipe(id: string, view: "recipe" | "recipeEdit" = "recipe"): void {
  openId = id;
  setView(view);
}
