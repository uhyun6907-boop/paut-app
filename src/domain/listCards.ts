/**
 * 입력 화면 카드의 체크 상태. 엑셀 NDT 리스트의 그 현장·라인·날짜 행만 본다.
 * 리스트에 있는 포인트만 카드가 된다.
 * IndexedDB 에 기록이 있는지만으로는 켜지지 않는다.
 */
import { canonicalPoint, parsePoint } from "./point";

export interface ListPointRow {
  date: string;
  line: string;
  point: string;
  result?: string;
  /** 비고(S열). '재검'이 적혀 있으면 재검사. */
  note?: string;
}

export interface LineCardState {
  point: string;
  checked: boolean;
  /** 마지막으로 판정이 적힌 행의 판정. 판정 칸이 모두 비면 합격. */
  result: "합격" | "불합격";
  /** 불합격 뒤 합격 행이 있거나 비고에 '재검'. */
  reinspect: boolean;
}

export function lineKey(line: string): string {
  return line.replace(/\s+/g, "").toUpperCase();
}

export function pointKey(point: string): string {
  const raw = point.trim();
  if (!raw) return "";
  return canonicalPoint(raw) ?? raw.toUpperCase();
}

/** 그 날짜의 고유 포인트. 재검사로 같은 포인트가 여러 줄이어도 한 번만. */
export function uniquePointsOnDay(rows: ListPointRow[], date: string): string[] {
  const set = new Set<string>();
  for (const row of rows) {
    if (row.date !== date) continue;
    const point = pointKey(row.point);
    if (point) set.add(point);
  }
  return [...set].sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
}

export function uniquePointCount(rows: ListPointRow[], date: string): number {
  return uniquePointsOnDay(rows, date).length;
}

function verdict(result: string | undefined): "합격" | "불합격" | "" {
  const text = (result ?? "").trim();
  if (!text) return "";
  if (text === "불합격" || /불|FAIL|REJ/i.test(text)) return "불합격";
  return "합격";
}

/**
 * 한 라인·날짜·접두어의 카드. 리스트에 실제 있는 포인트만, 번호 순서.
 * 판정은 마지막으로 판정이 적힌 행. 재검사는 파일 순서상 불합격 행 뒤에 합격 행이 오거나 비고에 '재검'이 있을 때만.
 * 같은 판정이 두 줄(합격·합격)이면 한 포인트이고 재검사가 아니다.
 */
export function cardsForLine(rows: ListPointRow[], opts: { line: string; date: string; prefix?: string }): LineCardState[] {
  const want = lineKey(opts.line);
  const prefix = (opts.prefix ?? "").toUpperCase();
  const byPoint = new Map<string, { result: "합격" | "불합격" | ""; failed: boolean; reinspect: boolean }>();
  for (const row of rows) {
    if (row.date !== opts.date || lineKey(row.line) !== want) continue;
    const point = pointKey(row.point);
    if (!point || (prefix && parsePoint(point)?.prefix !== prefix)) continue;
    const info = byPoint.get(point) ?? { result: "", failed: false, reinspect: false };
    const result = verdict(row.result);
    if (result === "합격" && info.failed) info.reinspect = true;
    if (result === "불합격") info.failed = true;
    if (result) info.result = result;
    if (row.note?.includes("재검")) info.reinspect = true;
    byPoint.set(point, info);
  }
  return [...byPoint.entries()]
    .map(([point, info]) => ({ point, info, parsed: parsePoint(point) }))
    .sort((a, b) => {
      const an = a.parsed?.num ?? 0;
      const bn = b.parsed?.num ?? 0;
      if (an !== bn) return an - bn;
      return a.point.localeCompare(b.point, "en", { numeric: true });
    })
    .map(({ point, info }) => ({ point, checked: true, result: info.result || "합격", reinspect: info.reinspect }));
}

/** 그 라인·날짜에서 체크된 포인트(접두어 전부). 화면 한 줄 요약용. */
export function checkedPointLabels(rows: ListPointRow[], opts: { line: string; date: string }): string[] {
  const want = lineKey(opts.line);
  const set = new Set<string>();
  for (const row of rows) {
    if (row.date !== opts.date || lineKey(row.line) !== want) continue;
    const point = pointKey(row.point);
    if (point) set.add(point);
  }
  return [...set].sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
}
