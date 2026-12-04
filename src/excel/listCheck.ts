/**
 * 리스트 숫자 점검: 리스트를 읽을 때마다(동기화 뒤 다시 읽기, 입력·리스트 탭 읽기) 날짜마다
 * 앱의 고유 포인트 집합과 리스트의 고유 포인트 집합이 같은지 본다.
 * 라인은 나누지 않고, 재검사·중복 행은 한 포인트로 센다.
 */
import { isoToExcelSerial, parseFlexibleDate } from "../domain/dates";
import { canonicalPoint } from "../domain/point";
import type { InspectionRecord, ListCheckIssue } from "../domain/types";

export interface ListCheckRow {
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
 * targets: 점검할 날짜를 정하는 기록. sheetRecs: 이 기기가 아는 그 시트 기록 전부.
 * 그 날짜에 아직 리스트로 안 간 기록이 있으면 비교할 수 없어 건너뛴다.
 * 돌려주는 값: 점검한 키(시트|날짜)와, 앱과 리스트의 고유 포인트가 다른 날.
 */
export function checkListRows(
  sheetName: string,
  rows: ListCheckRow[],
  targets: InspectionRecord[],
  sheetRecs: InspectionRecord[],
  /** 이번 동기화에서 리스트에 쓴(또는 찾은) 앱 기록 ID */
  written: ReadonlySet<string> | ReadonlyMap<string, unknown> = new Set(),
): { checked: string[]; issues: ListCheckIssue[] } {
  const counts = (rec: InspectionRecord) => !rec.deleted && rec.result !== "없음" && !!rec.date;
  const unsent = (rec: InspectionRecord) =>
    rec.src === "user" && (rec.sync === "pending" || rec.sync === "error" || rec.sync === "syncing") && rec.steps?.list?.status !== "done" && !written.has(rec.id);
  const dates = new Set(targets.filter(counts).map((rec) => rec.date));
  const checked: string[] = [];
  const issues: ListCheckIssue[] = [];
  for (const date of [...dates].sort()) {
    const key = `${sheetName}|${date}`;
    checked.push(key);
    const dayRecs = sheetRecs.filter((rec) => counts(rec) && rec.date === date);
    if (dayRecs.some(unsent)) continue;
    const app = new Set(dayRecs.map((rec) => pointId(rec.point)).filter(Boolean));
    const list = uniquePointsForDay(rows, date);
    if (list.length === app.size && list.every((point) => app.has(point))) continue;
    issues.push({ key, text: `${sheetName.replace(/\s*PA$/i, "").trim()} ${md(date)}: 앱 ${app.size}개 · 리스트 ${list.length}개` });
  }
  return { checked, issues };
}

/** 리스트를 읽은 뒤: 그 시트의 지난 점검 결과를 모두 버리고 이번 결과로 바꾼다. */
export function replaceSheetChecks(prev: ListCheckIssue[] | undefined, sheetName: string, next: ListCheckIssue[]): ListCheckIssue[] {
  return [...(prev ?? []).filter((c) => !c.key.startsWith(`${sheetName}|`)), ...next];
}

/** 지난 점검 결과에 이번 결과를 합친다: 이번에 다시 본 키는 새 결과로, 안 본 키는 그대로 남긴다. */
export function mergeListChecks(prev: ListCheckIssue[] | undefined, checked: string[] | undefined, next: ListCheckIssue[] | undefined): ListCheckIssue[] {
  const seen = new Set(checked ?? []);
  return [...(prev ?? []).filter((c) => !seen.has(c.key)), ...(next ?? [])];
}

