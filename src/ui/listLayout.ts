/**
 * 리스트 탭 휴대폰 보기: 걸러진 행 전체를 엑셀 같은 표 하나로, 시트 행 순서 그대로 보인다(날짜로 묶지 않음).
 * 표의 열은 시트 열 순서: 주요 열(날짜·라인·포인트·판정·비고) 또는 모든 열(A–S).
 */
import { cellText, isDateCol, type LiveCell, type LiveRow } from "../excel/liveList";
import { columnIndex } from "../excel/ooxml";

/** 주요 열: E 날짜 · F 라인(도면) · G 포인트 · P 판정 · S 비고 */
export const KEY_COLS = ["E", "F", "G", "P", "S"] as const;
/** '모든 열' 의 마지막 열(비고). 그 오른쪽(T–Y, Y 앱 ID)은 보이지 않는다. */
export const ALL_LAST_COL = "S";
export type ColumnMode = "key" | "all";
export const MODE_LABEL: Record<ColumnMode, string> = { key: "주요 열", all: "모든 열" };
/** 한 번에 그리는 행 수. '더 보기' 로 늘린다. */
export const ROW_PAGE = 100;

const FALLBACK_TITLE: Record<string, string> = { E: "날짜", F: "라인", G: "포인트", P: "판정", S: "비고" };

/** 엑셀 머리글(여러 줄) → 표 머리글 한 줄. 영어·한글이 섞인 머리글은 한글 줄만. */
export function gridTitle(title: string, col: string): string {
  const lines = title.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  if (!lines.length) return FALLBACK_TITLE[col] ?? col;
  const korean = lines.filter((l) => /[가-힣]/.test(l));
  return (korean.length && korean.length < lines.length ? korean : lines).join(" ");
}

/** 보여 줄 열(시트 열 순서). key: 주요 다섯, all: A–S. */
export function visibleColumns(header: { col: string; title: string }[], mode: ColumnMode): { col: string; title: string }[] {
  const keys = new Set<string>(KEY_COLS);
  const last = columnIndex(ALL_LAST_COL);
  return header
    .filter((h) => (mode === "key" ? keys.has(h.col) : columnIndex(h.col) <= last))
    .map((h) => ({ col: h.col, title: gridTitle(h.title, h.col) }));
}

/** 표 칸 글자: 날짜 칸은 26.06.18, 나머지는 엑셀 값 그대로. */
export function gridText(cell: Pick<LiveCell, "col" | "value">): string {
  const text = cellText(cell);
  return isDateCol(cell.col) ? dotDate(text) : text;
}

const textOf = (row: LiveRow, col: string): string => {
  const cell = row.cells.find((c) => c.col === col);
  return cell ? cellText(cell).trim() : "";
};

export type Verdict = "ok" | "bad" | "";

/** 합부(P): 불합격이면 bad, 다른 값이면 ok, 비었으면 "". */
export function verdictOf(row: LiveRow): Verdict {
  const text = textOf(row, "P");
  return /불|FAIL|REJ/i.test(text) ? "bad" : text ? "ok" : "";
}

/** 2026-06-18 → 26.06.18. 날짜 모양이 아니면 그대로. */
export function dotDate(text: string): string {
  return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text.slice(2).replace(/-/g, ".") : text;
}
