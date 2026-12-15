import { buildBill, iljiDiameterLabel, passingRecords } from "../domain/billing";
import type { AppConfig, DayMeta, DayStaff, DriveFile, FileSteps, InspectionRecord, ListBookKind, SyncFile, SyncStatus } from "../domain/types";
import { LIST_BOOK_LABEL, LIST_GM_FILE, LIST_MERGED_FILE, STATEMENT_AJ_FILE, SYNC_FILE_LABEL } from "../domain/types";
import { findMonthSheet, isRemovedSite, mappingFor, REMOVED_SITE_MAPPINGS } from "../domain/mapping";
import { readDayStaff, readInspectors, readWorkLog, applyIljiDay, type IljiGroup, type WorkLogDay } from "./iljiBook";
import { appIdRows, LIST_LAYOUT, listBookOf, listSheetOf, orderForAppend, parseListWorkbook, planLineReorder, writeListRow, type ListWrite } from "./listBook";
import { dropCalcChain, unzipXlsx, workbookSheets, zipXlsx, type ZipFiles } from "./ooxml";
import { expectedMonthSheetName, readLengths, writePautLines, type PautLine, type SheetOwnership } from "./statementBook";
import { GraphError, type GraphClient } from "../sync/graph";

/** 이 기기에 사본을 두는 통합 문서. 검사리스트는 두 묶음(평택 list, 군포·마전 listGm)이고 기본은 같은 합본 파일이다. */
export type BookKind = SyncFile | "listGm" | "statementAj";

const OLD_LIST_NAME = /평택에너지.*NDT 리스트/;
const OLD_GM_LIST_NAME = /군포,?\s*마전/;

/**
 * 설정의 파일. 예전 두 리스트 파일(평택, 군포·마전)은 합본(LIST_MERGED_FILE)으로 합쳐져 없어졌으므로
 * 그 이름이 남은 설정은 합본을 쓴다. 군포·마전 칸이 없는 예전 설정(undefined)도 합본. 직접 고른 다른 파일은 그대로.
 */
export function fileOf(config: AppConfig, kind: BookKind): DriveFile | null {
  if (kind === "list") {
    const picked = config.files.list;
    return picked && OLD_LIST_NAME.test(picked.name) ? { ...LIST_MERGED_FILE } : picked;
  }
  if (kind === "listGm") {
    const picked = config.files.listGm;
    const old = picked && OLD_GM_LIST_NAME.test(picked.name) && picked.name.includes("NDT 리스트");
    return picked === undefined || old ? { ...LIST_GM_FILE } : picked;
  }
  if (kind === "statementAj") {
    // 예전 .xls(옛 형식)를 골라 둔 설정은 쓸 수 없으므로 기본 .xlsx 파일로 바꿔 쓴다.
    const picked = config.files.statementAj;
    return picked === undefined || (picked && /\.xls$/i.test(picked.name)) ? { ...STATEMENT_AJ_FILE } : picked;
  }
  return config.files[kind];
}

/** 화면·상태에 보일 리스트 이름. 평택만 쓰면 예전처럼 '검사리스트'. */
export function listLabel(book: ListBookKind): string {
  return book === "list" ? SYNC_FILE_LABEL.list : LIST_BOOK_LABEL[book];
}

const work: Partial<Record<BookKind, ZipFiles>> = {};
const baseline: Partial<Record<BookKind, Uint8Array>> = {};

/**
 * 거래명세서에서 앱이 쓴 줄. 엑셀(비고 등)에는 표시를 남기지 않으므로 이 기기에 기억한다.
 * 키는 `통합 문서|시트 이름`, 값은 그 시트의 `날짜|관경` → 쓴 개수. 세션이 IndexedDB 에 저장·복원한다.
 */
export type StatementOwnership = Record<string, SheetOwnership>;

let ownership: StatementOwnership = {};

export function statementOwnership(): StatementOwnership {
  return ownership;
}

export function restoreStatementOwnership(saved: StatementOwnership | undefined | null): void {
  ownership = saved && typeof saved === "object" ? { ...saved } : {};
}

const LOCAL_BOOK = "local";

function ownershipKey(book: string, sheet: string): string {
  return `${book}|${sheet}`;
}

/**
 * 거래명세서에 그 달 시트가 없을 때 사용자에게 보이는 요청. 앱은 시트를 만들지 않는다.
 * 예: "11월 거래명세서 시트를 만들어주세요 (지성 마전 26.11)". 기록은 대기로 두고, 시트가 생기면 다음 동기화 때 채운다.
 */
export function missingSheetText(sheet: string, month: number): string {
  return `${month}월 거래명세서 시트를 만들어주세요 (${sheet})`;
}

/** 위 요청 문장을 다시 읽는다(여러 시트를 한 줄로 모을 때). */
export function parseMissingSheetText(message: string): { month: number; sheets: string[] } | null {
  const m = /^(\d{1,2})월 거래명세서 시트를 만들어주세요 \((.+)\)$/.exec(message);
  return m ? { month: Number(m[1]), sheets: m[2].split(", ") } : null;
}

/** 여러 시트 요청을 달별로 모은다. 예: "11월 거래명세서 시트를 만들어주세요 (A, B) · 12월 … (C)" */
export function missingSheetsText(items: { sheet: string; month: number }[]): string {
  const byMonth = new Map<number, string[]>();
  for (const { sheet, month } of items) {
    const list = byMonth.get(month) ?? [];
    if (!list.includes(sheet)) list.push(sheet);
    byMonth.set(month, list);
  }
  return [...byMonth.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([month, sheets]) => missingSheetText(sheets.join(", "), month)).join(" · ");
}

export function rememberBaseline(kind: BookKind, bytes: Uint8Array): void {
  baseline[kind] = bytes;
  work[kind] = unzipXlsx(bytes);
}

export function rememberWork(kind: BookKind, bytes: Uint8Array): void {
  work[kind] = unzipXlsx(bytes);
}

export function hasBook(kind: BookKind): boolean {
  return !!work[kind];
}

export function listRecordsOnDevice(book: ListBookKind): Map<string, InspectionRecord> {
  const files = work[book];
  if (!files) return new Map();
  return new Map(parseListWorkbook(files, book).flatMap((site) => site.records).map((rec) => [rec.id, rec]));
}

export function exportBook(kind: BookKind): Uint8Array {
  const files = work[kind];
  if (!files) throw new Error("통합 문서가 아직 없습니다.");
  return zipXlsx(files);
}

export function bootstrapFromSamples(bytes: Record<SyncFile, Uint8Array> & { listGm?: Uint8Array }): {
  records: InspectionRecord[];
  inspectors: string[];
  lengths: Record<string, number>;
} {
  rememberBaseline("list", bytes.list);
  rememberBaseline("ilji", bytes.ilji);
  rememberBaseline("statement", bytes.statement);
  if (bytes.listGm) rememberBaseline("listGm", bytes.listGm);
  const records = parseListWorkbook(work.list!).flatMap((s) => s.records);
  if (work.listGm) records.push(...parseListWorkbook(work.listGm, "listGm").flatMap((s) => s.records));
  const inspectors = readInspectors(work.ilji!);
  const lengths = readLengths(work.statement!);
  return { records, inspectors, lengths };
}

let staffCache: { files: ZipFiles; map: Record<string, { insp1: string; insp2: string }> } | null = null;

export function inspectorsOnDate(date: string): { insp1: string; insp2: string } | null {
  if (!work.ilji) return null;
  if (!staffCache || staffCache.files !== work.ilji) staffCache = { files: work.ilji, map: readDayStaff(work.ilji) };
  return staffCache.map[date] ?? null;
}

let workLogCache: { files: ZipFiles; map: Record<string, WorkLogDay> } | null = null;

/**
 * 기기에 있는 작업일지(동기화가 쓰고 받는 그 사본)에서 날짜별 근무자·근무시간. 네트워크를 부르지 않고 쓰지도 않는다.
 * 작업일지가 아직 없으면 빈 객체.
 */
export function workLogByDate(): Record<string, WorkLogDay> {
  if (!work.ilji) return {};
  if (!workLogCache || workLogCache.files !== work.ilji) {
    try {
      workLogCache = { files: work.ilji, map: readWorkLog(work.ilji) };
    } catch {
      workLogCache = { files: work.ilji, map: {} };
    }
  }
  return workLogCache.map;
}

export function sheetNameFor(records: InspectionRecord[], site: string): string | null {
  return records.find((r) => r.site === site)?.sheetName ?? null;
}

function toWrite(rec: InspectionRecord): ListWrite {
  return {
    id: rec.id,
    date: rec.date,
    line: rec.line,
    point: rec.point,
    result: rec.result,
    material: rec.material || undefined,
    clear: !!rec.deleted,
    excelRow: rec.src === "xlsx" ? rec.excelRow : undefined,
  };
}

/** 그날 작업일지에 쓸 검사자·근무시간. 저장 때 남긴 값 → 오늘이면 지금 값 → 모르면 비움/유지. */
export function staffFor(meta: DayMeta, date: string, site?: string): Partial<DayStaff> {
  const own = site ? meta.siteStaff?.[`${date}|${site}`] : undefined;
  if (own) return own;
  // 그날 다른 현장은 현장별로 저장해 뒀는데 이 현장은 없다(예전 판에서 저장): 그날 값(=다른 현장 사람일 수 있음)을 쓰면
  // 이 현장이 다른 사람 줄로 옮겨 간다(12/2 합정이 이연행 줄로 간 일). 검사자·시간은 '모름'으로 두고 지금 있는 줄에 개수만 쓴다.
  if (site && Object.keys(meta.siteStaff ?? {}).some((k) => k.startsWith(`${date}|`))) return {};
  const saved = meta.dayStaff?.[date];
  if (saved) return saved;
  if (date === meta.workDate) {
    return { dayType: meta.dayType, insp1: meta.insp1, insp2: meta.insp2, timeStart: meta.timeStart, timeEnd: meta.timeEnd };
  }
  // 나중에 보내는 지난 날(백필). 검사자 1은 앱 사용자, 2는 그날 고른 값이 있으면 그 값. 근무시간은 모르므로 쓰지 않는다.
  const insp2 = meta.insp2ByDate?.[date];
  return { insp1: meta.insp1, insp2 };
}

/** 하루·현장 → 작업일지 열과 관경별 합격 개소. 같은 열을 쓰는 다른 현장도 같이 센다(그 외). */
export function iljiPlan(site: string, date: string, records: InspectionRecord[], config: AppConfig): { column: string; groups: IljiGroup[] } {
  const mapping = mappingFor(config.mappings, site);
  const column = mapping.iljiColumn || "그 외";
  // 지운 현장(택지 드림 등)도 같은 열의 기존 개소를 지우지 않도록 함께 센다.
  const known = [...config.mappings, ...REMOVED_SITE_MAPPINGS.filter((h) => !config.mappings.some((m) => m.site === h.site))];
  const sitesInColumn = known.filter((m) => (m.iljiColumn || "그 외") === column).map((m) => m.site);
  if (!sitesInColumn.includes(site)) sitesInColumn.push(site);
  return { column, groups: groupsFor(records, sitesInColumn, column, date) };
}

/** staff=false: 날짜를 옮겨 옛 날짜의 개수만 다시 쓸 때. 그날 검사자·시간은 건드리지 않는다. */
function applyDayIlji(files: ZipFiles, site: string, date: string, records: InspectionRecord[], config: AppConfig, meta: DayMeta, staff = true, inserted?: { at: number; count: number }[]): void {
  const plan = iljiPlan(site, date, records, config);
  // 같은 「저장」으로 들어간 다른 현장 열: 그 현장들과만 한 줄, 따로 저장한 현장은 다른 줄.
  const group = meta.siteStaff?.[`${date}|${site}`]?.group;
  const together =
    staff && group != null
      ? Object.entries(meta.siteStaff ?? {})
          .filter(([k, v]) => k.startsWith(`${date}|`) && v.group === group && k !== `${date}|${site}`)
          .map(([k]) => mappingFor(config.mappings, k.slice(date.length + 1)).iljiColumn || "그 외")
      : undefined;
  const { group: _g, ...who } = staff ? (staffFor(meta, date, site) as DayStaff) : ({} as DayStaff);
  applyIljiDay(files, { date, column: plan.column, groups: plan.groups, ...who, together }, inserted ?? []);
}

/** 같은 시트에 있는 리스트 기록(같은 파일·같은 시트). */
function sheetMates(all: InspectionRecord[], book: ListBookKind, sheet: string): InspectionRecord[] {
  return all.filter((r) => r.result !== "없음" && listBookOf(r) === book && listSheetOf(r) === sheet && !isRemovedSite(r.site));
}

/** 로컬 사본: 날짜를 바꾼 기록이 있는 라인의 앱 행을 그 자리들 안에서 다시 정렬한다. */
function reorderMovedLocally(pending: InspectionRecord[], all: InspectionRecord[]): void {
  const seen = new Set<string>();
  for (const rec of pending) {
    if (!rec.movedFrom?.length || rec.deleted || !rec.sheetName) continue;
    const book = listBookOf(rec);
    const target = listSheetOf(rec);
    const key = `${book}|${target}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const files = work[book];
    if (!files) continue;
    const sheet = workbookSheets(files).find((x) => x.name === rec.sheetName) ?? workbookSheets(files).find((x) => x.name.trim() === target);
    if (!sheet) continue;
    const moves = planLineReorder(appIdRows(files, sheet.name), sheetMates(all, book, target));
    for (const { rec: mate, row } of moves.values()) {
      writeListRow(files, sheet.name, { ...toWrite(mate), atRow: row }, LIST_LAYOUT[book]);
      mate.excelRow = row;
    }
  }
}

/** 그 달 거래명세서 줄(합격만, 길이를 아는 관경만). */
export function statementLines(site: string, ym: string, records: InspectionRecord[], config: AppConfig): PautLine[] {
  const mapping = mappingFor(config.mappings, site);
  if (mapping.unitPrice == null) return [];
  const monthRecs = records.filter((r) => !r.deleted && r.site === site && r.date.startsWith(ym));
  const bill = buildBill(monthRecs, mapping.unitPrice, config.weldLengths);
  return bill.lines
    .filter((l) => l.lengthM != null && l.amount != null)
    .map((l) => ({ date: l.date, diameter: l.diameter, lengthM: l.lengthM!, count: l.count, unitPrice: mapping.unitPrice! }));
}

/**
 * 그 달 시트에 쓴다. 시트가 없으면 만들지 않고(사용자가 직접 만든다) 쓸 줄이 있을 때만 없는 시트 이름을 돌려준다.
 */
function applyMonthStatement(files: ZipFiles, site: string, ym: string, records: InspectionRecord[], config: AppConfig): string | null {
  const mapping = mappingFor(config.mappings, site);
  const lines = statementLines(site, ym, records, config);
  const [year, month] = ym.split("-").map(Number);
  const names = workbookSheets(files).map((x) => x.name);
  const found = findMonthSheet(names, mapping.statementPrefix, year, month);
  if (!found) return lines.length ? expectedMonthSheetName(names, mapping.statementPrefix, year, month) : null;
  const key = ownershipKey(LOCAL_BOOK, found.name);
  const res = writePautLines(files, found.name, lines, ownership[key]);
  ownership[key] = res.owned;
  return null;
}

/** 로컬 통합 문서에 쓴다. 돌려주는 값: 거래명세서 시트가 없어 못 쓴 `현장|YYYY-MM` → 없는 시트 이름. */
export function applyRecordsLocally(pending: InspectionRecord[], all: InspectionRecord[], config: AppConfig, meta: DayMeta): Map<string, string> {
  if (!work.list || !work.ilji || !work.statement) throw new Error("로컬 통합 문서가 없습니다.");
  // 새 행은 날짜 → 라인 → 포인트 순으로 붙는다. 이미 있는 행(Y 앱 ID·excelRow)은 writeListRow 가 제자리를 고친다.
  // 기록마다 자기 리스트 파일에만 쓴다(군포·마전 ↔ 평택 섞이지 않음). 그 파일 사본이 없으면 건너뛴다.
  for (const rec of orderForAppend(pending)) {
    if (!rec.sheetName || rec.result === "없음") continue;
    const book = listBookOf(rec);
    const files = work[book];
    if (!files) continue;
    const target = listSheetOf(rec);
    const sheet = workbookSheets(files).find((x) => x.name === rec.sheetName) ?? workbookSheets(files).find((x) => x.name.trim() === target);
    if (!sheet) continue;
    const row = writeListRow(files, sheet.name, toWrite(rec), LIST_LAYOUT[book]);
    if (row > 0) rec.excelRow = row;
  }
  reorderMovedLocally(pending, all);
  const days = new Set<string>();
  const months = new Set<string>();
  const oldDays = new Set<string>();
  const oldMonths = new Set<string>();
  for (const rec of pending) {
    if (rec.result === "없음") continue;
    days.add(`${rec.site}|${rec.date}`);
    if (!statementSkipReason(config, rec.site)) months.add(`${rec.site}|${rec.date.slice(0, 7)}`);
    // 날짜를 바꾼 기록: 옛 날짜·옛 달도 다시 계산해 옛 자리의 개수를 뺀다.
    for (const from of rec.movedFrom ?? []) {
      oldDays.add(`${rec.site}|${from}`);
      if (!statementSkipReason(config, rec.site)) oldMonths.add(`${rec.site}|${from.slice(0, 7)}`);
    }
  }
  for (const key of days) {
    const [site, date] = key.split("|");
    applyDayIlji(work.ilji, site, date, all, config, meta);
  }
  for (const key of oldDays) {
    if (days.has(key)) continue;
    const [site, date] = key.split("|");
    applyDayIlji(work.ilji, site, date, all, config, meta, false);
  }
  const missing = new Map<string, string>();
  for (const key of months) {
    const [site, ym] = key.split("|");
    const sheet = applyMonthStatement(work.statement, site, ym, all, config);
    if (sheet) missing.set(key, sheet);
  }
  for (const key of oldMonths) {
    if (months.has(key)) continue;
    const [site, ym] = key.split("|");
    // 옛 달 시트가 없으면 지울 것도 없다(안내도 띄우지 않음).
    applyMonthStatement(work.statement, site, ym, all, config);
  }
  dropCalcChain(work.list);
  if (work.listGm) dropCalcChain(work.listGm);
  dropCalcChain(work.ilji);
  dropCalcChain(work.statement);
  return missing;
}

function groupsFor(records: InspectionRecord[], sites: string[], column: string, date: string): IljiGroup[] {
  const map = new Map<string, number>();
  for (const rec of passingRecords(records)) {
    if (rec.date !== date || !sites.includes(rec.site)) continue;
    const label = iljiDiameterLabel(rec.diameter || "미상", column, rec.site);
    map.set(label, (map.get(label) || 0) + 1);
  }
  return [...map.entries()].map(([diameter, count]) => ({ diameter, count }));
}

/** 이 현장 명세서를 쓰는 파일. 아전 군포는 01(아전·승재) 파일(예전 설정에 statementBook 이 없어도). */
export function statementBookOf(config: AppConfig, site: string): "statement" | "statementAj" {
  const mapping = mappingFor(config.mappings, site);
  if (mapping.statementBook === "statementAj") return "statementAj";
  return site.replace(/\s+/g, "").replace(/PA$/i, "") === "아전군포" ? "statementAj" : "statement";
}

export function statementSkipReason(config: AppConfig, site: string): string | undefined {
  const mapping = mappingFor(config.mappings, site);
  // 아전 군포: 01(아전·승재) 파일 전용 입력이 생길 때까지 '대기'(건너뜀이 아님 — 나중에 채운다).
  if (statementBookOf(config, site) === "statementAj") return undefined;
  if (!mapping.prefixConfirmed || !mapping.statementPrefix) return "거래명세서 접두어가 확정되지 않아 그 파일은 건너뛰었습니다.";
  if (mapping.unitPrice == null) return "단가가 없어 거래명세서 금액은 쓰지 않았습니다.";
  return undefined;
}

export interface SyncResult {
  status: SyncStatus;
  note?: string;
  error?: string;
  excelRow?: number;
  steps?: FileSteps;
}

export function errorText(error: unknown): string {
  if (error instanceof GraphError) return error.message;
  if (error instanceof Error && error.message) return error.message;
  return "알 수 없는 오류";
}

export const AJEON_DEMO_TEXT = "아전 군포 명세서는 로그인 후 01 파일에 채웁니다";

export async function fetchWorkbook(client: GraphClient, file: DriveFile): Promise<{ value: Uint8Array; file: DriveFile }> {
  await client.refreshToken();
  return client.withFile(file, (id) => client.download(id));
}

/** 데모(로그인 없음): 이 기기 안의 통합 문서에만 쓴다. */
export function syncPendingDemo(pending: InspectionRecord[], all: InspectionRecord[], config: AppConfig, meta: DayMeta): Map<string, SyncResult> {
  const missing = applyRecordsLocally(pending, all, config, meta);
  const results = new Map<string, SyncResult>();
  const at = Date.now();
  for (const rec of pending) {
    // 데모에는 01(아전·승재) 파일이 없다: 아전 군포 명세서는 건너뜀으로 둔다.
    const skip = statementBookOf(config, rec.site) === "statementAj" ? AJEON_DEMO_TEXT : statementSkipReason(config, rec.site);
    const sheet = missing.get(`${rec.site}|${rec.date.slice(0, 7)}`);
    const statement: FileSteps["statement"] = skip
      ? { status: "skip", message: skip, at }
      : sheet && rec.result !== "없음"
        ? { status: "wait", message: missingSheetText(sheet, Number(rec.date.slice(5, 7))), at }
        : { status: "done", at };
    results.set(rec.id, {
      // 명세서 시트가 없으면 그 기록은 대기로 남아 시트가 생긴 뒤 다음 동기화 때 채운다.
      status: statement.status === "wait" ? "pending" : "synced",
      note: skip,
      excelRow: rec.excelRow,
      steps: {
        list: { status: "done", at },
        ilji: { status: "done", at },
        statement,
      },
    });
  }
  return results;
}
