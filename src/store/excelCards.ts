/**
 * 입력 탭이 보는 엑셀 리스트 행. 읽기 결과(또는 mock)만 넣고, 카드는 여기서 체크를 정한다.
 */
import { useSyncExternalStore } from "react";
import type { ListPointRow } from "../domain/listCards";

export interface ExcelCardSource {
  site: string;
  rows: ListPointRow[];
  mock: boolean;
  loadedAt: number;
}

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
