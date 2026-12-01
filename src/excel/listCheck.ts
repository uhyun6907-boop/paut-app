/**
 * 리스트 숫자 점검: 동기화 뒤 리스트를 다시 읽어, 이번에 보낸 날짜·라인마다
 * 앱 기록 수와 리스트 줄 수가 같은지, 같은 포인트가 두 줄 이상 있는지 본다.
 * 고치지 않고 알려만 준다(11/17 아전 군포: 실제 12개인데 리스트에 중복 줄이 섞여 명세서가 20개로 나간 일).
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

const lineKey = (v: unknown) => String(v ?? "").replace(/\s+/g, "").toUpperCase();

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

/**
 * targets: 이번에 보낸 기록(그 날짜·라인만 점검). sheetRecs: 이 기기가 아는 그 시트 기록 전부.
 * 돌려주는 값: 점검한 키(시트|날짜|라인)와 안 맞는 것.
 */
export function checkListRows(
  sheetName: string,
  rows: ListCheckRow[],
  targets: InspectionRecord[],
  sheetRecs: InspectionRecord[],
  /** 이번 동기화에서 리스트에 쓴(또는 찾은) 앱 기록 ID */
  written: ReadonlySet<string> | ReadonlyMap<string, unknown> = new Set(),
): { checked: string[]; issues: ListCheckIssue[] } {
  const keys = new Map<string, { date: string; line: string }>();
  for (const r of targets) {
    if (!r.date || !r.line.trim()) continue;
    keys.set(`${r.date}|${lineKey(r.line)}`, { date: r.date, line: r.line.trim() });
  }
  const checked: string[] = [];
  const issues: ListCheckIssue[] = [];
  for (const [k, { date, line }] of [...keys].sort((a, b) => a[0].localeCompare(b[0]))) {
    const key = `${sheetName}|${k}`;
    checked.push(key);
    const serial = isoToExcelSerial(date);
    const lk = lineKey(line);
    // 아직 리스트에 안 쓴 기록(대기·실패)은 세지 않는다: 리스트에서 읽어 온 줄 + 리스트 단계가 끝난 앱 기록만.
    const unsent = (r: InspectionRecord) =>
      r.src === "user" && (r.sync === "pending" || r.sync === "error" || r.sync === "syncing") && r.steps?.list?.status !== "done" && !written.has(r.id);
    const inBook = (r: InspectionRecord) => !unsent(r);
    const app = sheetRecs.filter((r) => !r.deleted && r.result !== "없음" && inBook(r) && r.date === date && lineKey(r.line) === lk).length;
    const inList = rows.filter((x) => serialOf(x.date) === serial && lineKey(x.line) === lk);
    const byPoint = new Map<string, number>();
    for (const x of inList) {
      const raw = String(x.point ?? "").trim();
      if (!raw) continue;
      const p = canonicalPoint(raw) ?? raw.toUpperCase();
      byPoint.set(p, (byPoint.get(p) ?? 0) + 1);
    }
    const dups = [...byPoint].filter(([, n]) => n > 1).sort((a, b) => a[0].localeCompare(b[0], "en", { numeric: true }));
    // 리스트가 앱보다 많거나(중복·덧붙인 줄 → 명세서가 부풀려짐) 같은 포인트가 두 줄이면 알린다.
    // 리스트가 적은 경우는 다음 동기화가 빠진 줄을 다시 쓰므로(백필) 여기서는 알리지 않는다.
    if (inList.length <= app && !dups.length) continue;
    const head = `${sheetName.replace(/\s*PA$/i, "")} ${md(date)} ${line}: 앱 ${app}개 · 리스트 ${inList.length}줄`;
    const tail = dups.length ? ` (${dups.map(([p, n]) => `${p} ${n}줄`).join(", ")})` : "";
    issues.push({ key, text: head + tail });
  }
  return { checked, issues };
}

/** 지난 점검 결과에 이번 결과를 합친다: 이번에 다시 본 키는 새 결과로, 안 본 키는 그대로 남긴다. */
export function mergeListChecks(prev: ListCheckIssue[] | undefined, checked: string[] | undefined, next: ListCheckIssue[] | undefined): ListCheckIssue[] {
  const seen = new Set(checked ?? []);
  return [...(prev ?? []).filter((c) => !seen.has(c.key)), ...(next ?? [])];
}

