/** Tema scuro di Office. */
export function isDarkTheme(): boolean {
  const bg = window.Office?.context?.officeTheme?.bodyBackgroundColor;
  if (!bg) return false;
  const n = parseInt(bg.replace("#", ""), 16);
  const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
  return lum < 128;
}
