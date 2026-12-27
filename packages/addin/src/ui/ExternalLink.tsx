import type { MouseEvent, ReactNode } from "react";
import { Link } from "@fluentui/react-components";
import { hasBrowserWindow } from "../links";

/** Gestore del clic per un collegamento a un sito esterno, da usare insieme a target="_blank". */
export function openOutside(e: MouseEvent<HTMLElement>, url: string): void {
  if (!hasBrowserWindow()) return;
  e.preventDefault();
  Office.context.ui.openBrowserWindow(url);
}

export function ExternalLink({ href, onOpen, children }: { href: string; onOpen?: () => void; children: ReactNode }) {
  return (
    <Link
      href={href}
      target="_blank"
      rel="noopener noreferrer"
      onClick={(e: MouseEvent<HTMLElement>) => {
        onOpen?.();
        openOutside(e, href);
      }}
    >
      {children}
    </Link>
  );
}
