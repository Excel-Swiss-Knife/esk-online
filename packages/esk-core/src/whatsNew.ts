const parts = (version: string) => version.split(".").map((n) => parseInt(n, 10) || 0);

/**
 * True se `current` porta novità rispetto a `seen`: cambia il primo o il secondo numero (1.0.4 → 1.1.0).
 * Le correzioni (1.1.0 → 1.1.1) e il ritorno a una versione precedente non contano.
 */
export function hasNews(current: string, seen: string): boolean {
  const [major = 0, minor = 0] = parts(current);
  const [seenMajor = 0, seenMinor = 0] = parts(seen);
  return major > seenMajor || (major === seenMajor && minor > seenMinor);
}
