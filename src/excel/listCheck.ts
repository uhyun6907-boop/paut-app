/**
 * 리스트 숫자 점검: 동기화 뒤 리스트를 다시 읽어, 이번에 보낸 날짜마다
 * 앱이 아는 고유 포인트 수와 리스트의 고유 포인트 수가 같은지 본다.
 *
 * 예전에는 날짜+라인별 줄 수를 세고, 재검사(같은 포인트의 추가 행)를 중복으로 경고했다.
 * 그래서 합정 11/25(고유 8, 라인이 둘이라 한쪽만 보면 4)와 아전 11/17(고유 12, 주 라인만 보면 11)이
 * 4와 11로 어긋나 보였다. 재검사 행은 한 포인트로 치고, 그 날 시트 전체의 고유 포인트만 센다.
 */
import { isoToExcelSerial, parseFlexibleDate } from "../domain/dates";
import { canonicalPoint } from "../domain/point";
import type { InspectionRecord, ListCheckIssue } from "../domain/types";

export interface ListCheckRow {
  /** 엑셀 행 번호 */
  row: number;
  date: unknown;
  line: unknown;
  point: unknown;
}

function serialOf(v: unknown): number | null {
  if (typeof v === "number") return Math.floor(v);
  if (typeof v === "string" && v.trim()) {
    const t = v.trim();
    if (/^\d+(\.\d+)?$/.test(t)) return Math.floor(Number(t));
    const iso = parseFlexibleDate(t);
    return iso ? isoToExcelSerial(iso) : null;
  }
  return null;
}

const md = (iso: string) => `${Number(iso.slice(5, 7))}/${Number(iso.slice(8, 10))}`;

function pointId(raw: unknown): string {
  const text = String(raw ?? "").trim();
  if (!text) return "";
  return canonicalPoint(text) ?? text.toUpperCase();
}

/**
 * 그 날짜의 고유 포인트(시트 행 순서). 날짜 칸이 비어 있으면 바로 위 날짜를 잇는다.
 * 재검사로 같은 포인트가 여러 줄이어도 한 번만 들어간다.
 */
export function uniquePointsForDay(rows: ListCheckRow[], dateIso: string): string[] {
  const serial = isoToExcelSerial(dateIso);
  const set = new Set<string>();
  let carried: number | null = null;
  for (const row of rows) {
    const serialValue = serialOf(row.date);
    if (serialValue != null) carried = serialValue;
    const point = pointId(row.point);
    if (!point) continue;
    const use = serialValue ?? carried;
    if (use !== serial) continue;
    set.add(point);
  }
  return [...set].sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
}

/**
 * targets: 이번에 보낸 기록(그 날짜만 점검, 라인은 나누지 않는다). sheetRecs: 이 기기가 아는 그 시트 기록 전부.
 * 돌려주는 값: 점검한 키(시트|날짜)와, 리스트 고유 포인트가 앱보다 많은 날.
 */
export function checkListRows(
  sheetName: string,
  rows: ListCheckRow[],
  targets: InspectionRecord[],
  sheetRecs: InspectionRecord[],
  /** 이번 동기화에서 리스트에 쓴(또는 찾은) 앱 기록 ID */
  written: ReadonlySet<string> | ReadonlyMap<string, unknown> = new Set(),
): { checked: string[]; issues: ListCheckIssue[] } {
  const dates = new Set<string>();
  for (const rec of targets) if (rec.date) dates.add(rec.date);
  const checked: string[] = [];
  const issues: ListCheckIssue[] = [];
  const unsent = (rec: InspectionRecord) =>
    rec.src === "user" && (rec.sync === "pending" || rec.sync === "error" || rec.sync === "syncing") && rec.steps?.list?.status !== "done" && !written.has(rec.id);
  for (const date of [...dates].sort()) {
    const key = `${sheetName}|${date}`;
    checked.push(key);
    const app = new Set<string>();
    for (const rec of sheetRecs) {
      if (rec.deleted || rec.result === "없음" || unsent(rec) || rec.date !== date) continue;
      const point = pointId(rec.point);
      if (point) app.add(point);
    }
    const list = uniquePointsForDay(rows, date);
    // 재검사 때문에 줄 수가 많아도 고유 포인트가 앱 이하면 경고하지 않는다.
    if (list.length <= app.size) continue;
    const head = `${sheetName.replace(/\s*PA$/i, "").trim()} ${md(date)}: 앱 ${app.size}개 · 리스트 ${list.length}개`;
    issues.push({ key, text: head });
  }
  return { checked, issues };
}

/** 지난 점검 결과에 이번 결과를 합친다: 이번에 다시 본 키는 새 결과로, 안 본 키는 그대로 남긴다. */
export function mergeListChecks(prev: ListCheckIssue[] | undefined, checked: string[] | undefined, next: ListCheckIssue[] | undefined): ListCheckIssue[] {
  const seen = new Set(checked ?? []);
  return [...(prev ?? []).filter((c) => !seen.has(c.key)), ...(next ?? [])];
}

