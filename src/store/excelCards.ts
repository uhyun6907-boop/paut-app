import { useSyncExternalStore } from "react";
import type { ListPointRow } from "../domain/listCards";

export type ExcelCardSource =
  | { site: string; status: "loading" }
  | { site: string; status: "loaded"; rows: ListPointRow[]; mock: boolean; loadedAt: number }
  | { site: string; status: "failed"; reason: string; mock: boolean };

let source: ExcelCardSource | null = null;
const listeners = new Set<() => void>();

export function setExcelCards(next: ExcelCardSource | null): void {
  source = next;
  for (const listen of listeners) listen();
}

export function getExcelCards(): ExcelCardSource | null {
  return source;
}

export function useExcelCards(): ExcelCardSource | null {
  return useSyncExternalStore(
    (listen) => {
      listeners.add(listen);
      return () => listeners.delete(listen);
    },
    getExcelCards,
    getExcelCards,
  );
}
