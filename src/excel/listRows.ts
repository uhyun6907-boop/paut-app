import type { ListPointRow } from "../domain/listCards";
import { cellText, normalizeResult, type LiveRow } from "./liveList";

/** 리스트 시트 행 → 카드가 보는 날짜·라인·포인트. 날짜 칸이 비면 위 행 날짜를 잇는다. */
export function listRowsFromTable(rows: LiveRow[]): ListPointRow[] {
  let carried = "";
  const out: ListPointRow[] = [];
  for (const row of rows) {
    const text = (col: string) => {
      const cell = row.cells.find((item) => item.col === col);
      return cell ? cellText(cell).trim() : "";
    };
    let date = text("E");
    if (date) carried = date;
    else date = carried;
    const line = text("F");
    const point = text("G");
    if (!date || !line || !point) continue;
    out.push({ date, line, point, result: normalizeResult(text("P")), note: text("S") });
  }
  return out;
}
