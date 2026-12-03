/**
 * 입력 화면 카드의 체크 상태. 엑셀 NDT 리스트의 그 현장·라인·날짜 행만 본다.
 * 그 포인트가 리스트에 있으면 체크(재검사 = 같은 포인트가 두 줄 이상). 없으면 미체크.
 * IndexedDB 에 기록이 있는지만으로는 켜지지 않는다.
 */
import { canonicalPoint, fmtPoint, parsePoint } from "./point";

export interface ListPointRow {
  date: string;
  line: string;
  point: string;
  result?: string;
}

export interface LineCardState {
  point: string;
  checked: boolean;
  /** 체크된 카드의 마지막 행 판정. 미체크면 빈 문자열. */
  result: "합격" | "불합격" | "";
  /** 같은 날짜·라인·포인트가 두 줄 이상(재검사). */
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
 * 한 라인·날짜·접두어의 카드. 리스트에 있는 번호는 체크, 그 사이 빈 번호(S06 과 S08 사이의 S07)는 미체크.
 * 같은 포인트의 나중 행이 판정을 덮고, 줄이 둘 이상이면 재검사.
 */
export function cardsForLine(rows: ListPointRow[], opts: { line: string; date: string; prefix?: string }): LineCardState[] {
  const want = lineKey(opts.line);
  const prefix = (opts.prefix ?? "").toUpperCase();
  const byPoint = new Map<string, { count: number; result: "합격" | "불합격" | "" }>();
  for (const row of rows) {
    if (row.date !== opts.date || lineKey(row.line) !== want) continue;
    const point = pointKey(row.point);
    const parsed = parsePoint(point);
    if (!point || (prefix && parsed?.prefix !== prefix)) continue;
    const prev = byPoint.get(point);
    const result = verdict(row.result) || prev?.result || "";
    if (!prev) byPoint.set(point, { count: 1, result });
    else byPoint.set(point, { count: prev.count + 1, result: result || prev.result });
  }
  const nums = [...byPoint.keys()].map((point) => parsePoint(point)).filter((parsed) => parsed && !parsed.suffix);
  if (prefix && nums.length) {
    const min = Math.min(...nums.map((parsed) => parsed!.num));
    const max = Math.max(...nums.map((parsed) => parsed!.num));
    for (let n = min; n <= max; n++) {
      const label = fmtPoint(prefix, n);
      if (!byPoint.has(label)) byPoint.set(label, { count: 0, result: "" });
    }
  }
  return [...byPoint.entries()]
    .map(([point, info]) => ({ point, info, parsed: parsePoint(point) }))
    .sort((a, b) => {
      const an = a.parsed?.num ?? 0;
      const bn = b.parsed?.num ?? 0;
      if (an !== bn) return an - bn;
      return a.point.localeCompare(b.point, "en", { numeric: true });
    })
    .map(({ point, info }) => ({
      point,
      checked: info.count > 0,
      result: info.count > 0 ? info.result || "합격" : "",
      reinspect: info.count > 1,
    }));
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
