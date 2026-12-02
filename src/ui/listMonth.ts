/** 리스트 탭 월별 보기: 검사일(E열) 기준 달로 행을 거른다. 앱 안 보기만 바꾼다(엑셀은 그대로). */
import { cellText, type LiveRow } from "../excel/liveList";

export const ALL_MONTHS = "all";

/** 행의 검사일 달(YYYY-MM). 날짜가 없으면 "". */
export function rowMonth(row: LiveRow): string {
  const cell = row.cells.find((c) => c.col === "E");
  if (!cell) return "";
  const iso = cellText(cell);
  return /^\d{4}-\d{2}/.test(iso) ? iso.slice(0, 7) : "";
}

/** 시트에 있는 달(최근 먼저)과 달마다 행 수. */
export function monthsOfRows(rows: LiveRow[]): { ym: string; count: number }[] {
  const counts = new Map<string, number>();
  for (const r of rows) {
    const ym = rowMonth(r);
    if (ym) counts.set(ym, (counts.get(ym) ?? 0) + 1);
  }
  return [...counts].sort((a, b) => b[0].localeCompare(a[0])).map(([ym, count]) => ({ ym, count }));
}

export function filterByMonth(rows: LiveRow[], ym: string): LiveRow[] {
  if (!ym || ym === ALL_MONTHS) return rows;
  return rows.filter((r) => rowMonth(r) === ym);
}

export function monthChipLabel(ym: string): string {
  if (ym === ALL_MONTHS) return "전체";
  const [y, m] = ym.split("-");
  return `${y.slice(2)}.${Number(m)}월`;
}
