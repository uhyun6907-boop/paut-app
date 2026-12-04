import { buildBill, iljiDiameterLabel, passingRecords } from "../domain/billing";
import { isoToExcelSerial, parseFlexibleDate } from "../domain/dates";
import type { AppConfig, DayMeta, DayStaff, DriveFile, FileSteps, InspectionRecord, ListBookKind, SyncFile, SyncReport, SyncStatus } from "../domain/types";
import { FAIL, LIST_BOOKS, LIST_BOOK_LABEL, LIST_GM_FILE, STATEMENT_AJ_FILE, PASS, SYNC_FILE_LABEL } from "../domain/types";
import { findMonthSheet, isRemovedSite, mappingFor, REMOVED_SITE_MAPPINGS } from "../domain/mapping";
import { readDayStaff, readInspectors, readWorkLog, applyIljiDay, findIljiSheet, readIljiDay, type IljiGroup, type WorkLogDay } from "./iljiBook";
import { appIdRows, LIST_LAYOUT, listBookOf, listDiameterValue, listSheetOf, orderForAppend, parseListWorkbook, planLineReorder, styleAppendedRow, writeListRow, type ListWrite } from "./listBook";
import { dropCalcChain, moveRowCells, readSheet, setXml, shiftRowNumbers, unzipXlsx, workbookSheets, xmlText, zipXlsx, type ZipFiles } from "./ooxml";
import { expectedMonthSheetName, readLengths, readPautRows, writePautLines, type PautLine, type SheetOwnership } from "./statementBook";
import { diffSheet, toRangeWrites } from "./cellDiff";
import { checkListRows } from "./listCheck";
import { ajeonLines, expectedAjeonSheet, findAjeonSheet, writeAjeonLines } from "./ajeonStatement";
import { GraphError, listRowFormulas, type GraphCell, type GraphClient, type WorkbookSession } from "../sync/graph";
import { duplicateRowsText, excelRowPatch } from "./liveList";
import { copyRowFormat } from "../sync/rowFormat";

/** 이 기기에 사본을 두는 통합 문서. 검사리스트는 두 파일(평택 list, 군포·마전 listGm). */
export type BookKind = SyncFile | "listGm" | "statementAj";

/** 설정의 파일. 군포·마전은 예전 설정에 칸이 없으면(undefined) 드라이브 루트의 기본 파일을 쓴다. */
export function fileOf(config: AppConfig, kind: BookKind): DriveFile | null {
  if (kind === "listGm") return config.files.listGm === undefined ? { ...LIST_GM_FILE } : config.files.listGm;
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

/** 거래명세서 항목 ID 가 바뀌어도(다시 올림) 앱이 쓴 줄을 사람 줄로 보지 않게 기억을 새 ID 로 옮긴다. */
function moveOwnership(owned: StatementOwnership, from: string, to: string): void {
  if (from === to) return;
  for (const key of Object.keys(owned)) {
    if (!key.startsWith(`${from}|`)) continue;
    owned[ownershipKey(to, key.slice(from.length + 1))] = owned[key];
    delete owned[key];
  }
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

/* ───────────────────────── Graph 동기화 (파일별 단계) ───────────────────────── */

export interface GraphSyncArgs {
  client: GraphClient;
  /** 보낼 기록(대기·실패). 파일별 steps 에서 done/skip 인 파일은 다시 보내지 않는다. */
  jobs: InspectionRecord[];
  /** 개소 집계에 쓰는 전체 기록 */
  all: InspectionRecord[];
  config: AppConfig;
  meta: DayMeta;
  /** 이미 보낸 앱 기록이 작업일지·명세서에 빠졌는지 확인해 채운다. */
  backfill?: boolean;
  /** 백필 때 검사리스트 파일도 받아 Y열 앱 ID 행을 후보에 넣는다. */
  scanList?: boolean;
  /** 시트가 Graph 에 보일 때까지 기다리는 함수(테스트에서 0). */
  sleep?: (ms: number) => Promise<void>;
  /** 거래명세서에서 앱이 쓴 줄 기억(생략하면 이 모듈의 기억 = 세션이 저장하는 것). */
  ownership?: StatementOwnership;
}

export interface GraphSyncOutcome {
  /** 이번에 바뀐 파일별 상태. 키는 기록 id. */
  steps: Map<string, FileSteps>;
  excelRows: Map<string, number>;
  report: SyncReport;
  /** 리스트에는 앱 ID 로 있는데 이 기기에 없던 기록 */
  discovered: InspectionRecord[];
  /** 저장된 ID 가 404 라 이름으로 다시 찾은 파일. 설정에 남겨야 한다. */
  files: Map<BookKind, DriveFile>;
  /** 리스트 행(Y)에서 읽어 카드에 맞춘 값(엑셀이 기준). 엑셀에 다시 쓰지 않는다. */
  pulled: ExcelPull[];
}

export interface ExcelPull {
  id: string;
  patch: Partial<InspectionRecord>;
}

function needs(rec: InspectionRecord, file: SyncFile): boolean {
  const st = rec.steps?.[file];
  return st?.status !== "done" && st?.status !== "skip";
}

export function errorText(error: unknown): string {
  if (error instanceof GraphError) return error.message;
  if (error instanceof Error && error.message) return error.message;
  return "알 수 없는 오류";
}

const BACKFILL_DAYS = 62;

class Run {
  steps = new Map<string, FileSteps>();
  excelRows = new Map<string, number>();
  files = new Map<BookKind, DriveFile>();
  report: SyncReport;
  constructor(at: number, private config: AppConfig) {
    this.report = {
      at,
      files: { list: { status: "idle" }, ilji: { status: "idle" }, statement: { status: "idle" } },
    };
  }
  /** 이번 동기화에서 쓸 파일. 앞 단계에서 이름으로 다시 찾았으면 그 파일. */
  file(kind: BookKind): DriveFile | null {
    return this.files.get(kind) ?? fileOf(this.config, kind);
  }
  /** 저장된 항목 ID 대신 쓴 파일(GraphClient.withFile 결과)을 기억한다. */
  found(kind: BookKind, file: DriveFile): void {
    if (file.id !== this.file(kind)?.id) this.files.set(kind, file);
  }
  mark(recs: Iterable<InspectionRecord>, file: SyncFile, status: "done" | "error" | "skip" | "wait", message?: string): void {
    for (const rec of recs) {
      const prev = this.steps.get(rec.id) ?? {};
      prev[file] = { status, message, at: this.report.at };
      this.steps.set(rec.id, prev);
      rec.steps = { ...(rec.steps ?? {}), [file]: prev[file] };
    }
  }
  fail(file: SyncFile, recs: Iterable<InspectionRecord>, error: unknown): void {
    const message = errorText(error);
    this.mark(recs, file, "error", message);
    this.report.files[file] = { status: "error", message: `${SYNC_FILE_LABEL[file]}: ${message}` };
  }
  ok(file: SyncFile, count: number): void {
    if (this.report.files[file].status === "error") return;
    this.report.files[file] = { status: "ok", count };
  }
  /** 리스트 파일 하나의 실패. 기록의 steps.list 와 그 파일 줄, 합친 files.list 에 남긴다. */
  listFail(book: ListBookKind, recs: Iterable<InspectionRecord>, error: unknown): void {
    const message = errorText(error);
    this.mark(recs, "list", "error", message);
    this.report.lists = { ...(this.report.lists ?? {}), [book]: { status: "error", message: `${listLabel(book)}: ${message}` } };
    this.report.files.list = { status: "error", message: `${listLabel(book)}: ${message}` };
  }
  listOk(book: ListBookKind, count: number): void {
    const lists = (this.report.lists ??= {});
    if (lists[book]?.status !== "error") lists[book] = { status: "ok", count };
    const all = this.report.files.list;
    if (all.status === "error") return;
    this.report.files.list = { status: "ok", count: (all.status === "ok" ? all.count ?? 0 : 0) + count };
  }
}

/**
 * 검사리스트 → 작업일지 → 거래명세서를 따로따로 보낸다.
 * - 단계마다 토큰을 새로 받는다(중간 만료 방지). 401·잠김·429·5xx 는 GraphClient 가 다시 보낸다.
 * - 리스트가 성공하고 작업일지가 실패하면, 그 기록은 작업일지만 실패로 남아 다음에 작업일지만 다시 보낸다.
 * - 셋 다 Graph 통합 문서 세션으로 바뀐 칸만 쓴다. 파일 전체 업로드는 하지 않는다.
 * - 거래명세서 새 달 시트는 만들지 않는다. 없으면 그 현장·달만 '대기'로 두고 다음 동기화 때 채운다.
 */
export async function syncGraph(args: GraphSyncArgs): Promise<GraphSyncOutcome> {
  const run = new Run(Date.now(), args.config);
  const discovered: InspectionRecord[] = [];
  // 앱에서 지운 현장은 보내지 않는다(엑셀은 그대로).
  const jobs = args.jobs.filter((r) => r.result !== "없음" && !isRemovedSite(r.site));
  let all = args.all;

  // 백필: 이미 보냈다고 표시된 앱 기록도 검사리스트 Y열(앱 ID)로 확인한다. 없으면 리스트 단계에서 처음부터 다시 보낸다.
  const listChecked = await listStep(args, run, jobs, args.backfill ? sentAppRecords(all, jobs) : []);


  if (args.backfill && args.scanList) {
    for (const book of LIST_BOOKS) {
      const file = run.file(book);
      if (!file?.id) continue;
      // 군포·마전은 그 파일의 기록이 이 기기에 있을 때만 받는다(아직 안 쓰면 요청하지 않음).
      if (book !== "list" && !all.some((r) => listBookOf(r) === book)) continue;
      try {
        const got = await fetchWorkbook(args.client, file);
        run.found(book, got.file);
        const files = unzipXlsx(got.value);
        const known = new Set([...all, ...discovered].map((r) => r.id));
        for (const site of parseListWorkbook(files, book)) {
          for (const rec of site.records) {
            if (rec.src !== "user" || known.has(rec.id) || isRemovedSite(rec.site)) continue;
            rec.steps = { list: { status: "done", at: run.report.at } };
            discovered.push(rec);
          }
        }
      } catch (error) {
        console.warn(`${listLabel(book)} 백필 확인 실패`, error);
      }
    }
    all = [...all, ...discovered];
  }

  const hold = listChecked?.hold ?? new Set<string>();
  const writable = jobs.filter((r) => !hold.has(r.id));
  const candidates = args.backfill ? backfillCandidates(all, jobs).filter((r) => !hold.has(r.id)) : [];
  // 후보는 이미 리스트에 있는 행(동기화됨 또는 리스트에서 읽은 Y 앱 ID). 리스트 단계는 끝난 것으로 둔다.
  // Y열 앱 ID 로 확인한 것만 리스트 완료로 표시한다(확인 못 했으면 표시하지 않음).
  if (listChecked) run.mark(candidates.filter((r) => !r.steps?.list && listChecked.present.has(r.id)), "list", "done");
  await iljiStep(args, run, writable, candidates, all);
  await statementStep(args, run, writable, candidates, all);
  return { steps: run.steps, excelRows: run.excelRows, report: run.report, discovered, files: run.files, pulled: listChecked?.pulled ?? [] };
}

/**
 * 백필 확인 대상: 이 기기에서 이미 보낸(저장된) 최근 앱 기록.
 * 군포·마전 리스트는 기간 제한 없이 그 파일로 갈 앱 기록을 전부 확인한다(새로 연결된 파일이라
 * 예전에 평택 리스트로 보내려다 실패·건너뛴 기록, 리스트 단계가 끝난 것으로 표시된 대기 기록도 포함).
 */
function sentAppRecords(all: InspectionRecord[], jobs: InspectionRecord[]): InspectionRecord[] {
  const jobIds = new Set(jobs.map((r) => r.id));
  const app = (r: InspectionRecord) => r.src === "user" && r.sync !== "local" && !r.deleted && (r.result === PASS || r.result === FAIL) && !isRemovedSite(r.site);
  const gm = all.filter((r) => app(r) && listBookOf(r) === "listGm" && (!jobIds.has(r.id) || !needs(r, "list")));
  const recs = all.filter((r) => app(r) && listBookOf(r) !== "listGm" && !jobIds.has(r.id));
  if (!recs.length) return gm;
  const latest = recs.reduce((max, r) => (r.date > max ? r.date : max), "");
  const [y, m, d] = latest.split("-").map(Number);
  const from = new Date(Date.UTC(y, m - 1, d - BACKFILL_DAYS)).toISOString().slice(0, 10);
  return [...recs.filter((r) => r.date >= from), ...gm];
}

/** 이미 리스트에 들어간 앱 기록(Y=앱 ID) 중 최근 것. 작업일지·명세서 반영이 확인되지 않은 것만. */
function backfillCandidates(all: InspectionRecord[], jobs: InspectionRecord[]): InspectionRecord[] {
  const jobIds = new Set(jobs.map((r) => r.id));
  // 저장 전(local)·보내는 중 기록은 빼고, 이미 동기화된 앱 기록만.
  const appRecs = all.filter((r) => r.src === "user" && r.sync === "synced" && !r.deleted && (r.result === PASS || r.result === FAIL) && !jobIds.has(r.id) && !isRemovedSite(r.site));
  if (!appRecs.length) return [];
  const latest = appRecs.reduce((max, r) => (r.date > max ? r.date : max), "");
  const [y, m, d] = latest.split("-").map(Number);
  const from = new Date(Date.UTC(y, m - 1, d - BACKFILL_DAYS)).toISOString().slice(0, 10);
  return appRecs.filter((r) => r.date >= from && (needs(r, "ilji") || needs(r, "statement")));
}

interface ListCheck {
  /** Y열에서 확인한 앱 ID */
  present: Set<string>;
  /** 보낸 것으로 표시됐지만 Y열에 없어 이번에 다시 쓴 기록 */
  missing: InspectionRecord[];
  pulled: ExcelPull[];
  /** 리스트 행 날짜가 카드 날짜와 달랐던 기록. 이번 동기화에서는 작업일지·명세서에 쓰지 않는다. */
  hold: Set<string>;
}

/**
 * 검사리스트 단계. 기록마다 자기 리스트 파일(평택 / 군포·마전)로 나눠 파일마다 따로 보낸다.
 * 파일마다 토큰을 새로 받고 통합 문서 세션을 따로 연다. 한 파일이 실패해도 다른 파일은 그대로 보낸다.
 * verify(이미 보낸 앱 기록)가 있으면 같은 세션에서 Y열 앱 ID 를 확인해,
 * 없는 기록은 steps 를 지우고 이번 묶음에 넣어 다시 쓴다(작업일지·명세서도 다시 확인).
 * 확인하지 못했으면(파일 없음·시트 없음·오류) 그 기록은 present 에 들어가지 않는다.
 */
async function listStep(args: GraphSyncArgs, run: Run, jobs: InspectionRecord[], verify: InspectionRecord[] = []): Promise<ListCheck | null> {
  const recs = jobs.filter((r) => needs(r, "list"));
  if (!recs.length && !verify.length) return null;
  const listDoneJobs = jobs.filter((r) => r.src === "user" && !r.deleted && !needs(r, "list") && !verify.includes(r));
  const align = verify.length ? [...verify, ...listDoneJobs] : [];
  let check: ListCheck | null = null;
  for (const book of LIST_BOOKS) {
    const bookRecs = recs.filter((r) => listBookOf(r) === book);
    const bookVerify = verify.filter((r) => listBookOf(r) === book);
    if (!bookRecs.length && !bookVerify.length) continue;
    const res = await listBookStep(args, run, book, jobs, bookRecs, bookVerify, align.filter((r) => listBookOf(r) === book));
    if (!res) continue;
    check ??= { present: new Set(), missing: [], pulled: [], hold: new Set() };
    for (const id of res.present) check.present.add(id);
    check.missing.push(...res.missing);
    check.pulled.push(...res.pulled);
    for (const id of res.hold) check.hold.add(id);
  }
  return check;
}

async function listBookStep(
  args: GraphSyncArgs,
  run: Run,
  book: ListBookKind,
  _jobs: InspectionRecord[],
  recs: InspectionRecord[],
  verify: InspectionRecord[],
  align: InspectionRecord[],
): Promise<ListCheck | null> {
  const file = run.file(book);
  if (!file?.id) {
    if (recs.length) run.listFail(book, recs, new Error(`설정에서 ${listLabel(book)} 파일을 고르세요.`));
    return null;
  }
  const layout = LIST_LAYOUT[book];
  const check: ListCheck = { present: new Set(), missing: [], pulled: [], hold: new Set() };
  const remaining = new Set(recs);
  let wb: WorkbookSession | null = null;
  let written = 0;
  try {
    // 파일마다 새 토큰(중간 만료 방지).
    await args.client.refreshToken();
    const opened = await args.client.withFile(file, (id) => args.client.openWorkbook(id));
    wb = opened.value;
    run.found(book, opened.file);
    const bySheet = new Map<string, InspectionRecord[]>();
    const verifyBySheet = new Map<string, InspectionRecord[]>();
    for (const rec of recs) {
      const key = listSheetOf(rec);
      const list = bySheet.get(key) ?? [];
      list.push(rec);
      bySheet.set(key, list);
    }
    for (const rec of verify) {
      const key = listSheetOf(rec);
      verifyBySheet.set(key, [...(verifyBySheet.get(key) ?? []), rec]);
      if (!bySheet.has(key)) bySheet.set(key, []);
    }
    const alignBySheet = new Map<string, InspectionRecord[]>();
    for (const rec of align) {
      const key = listSheetOf(rec);
      alignBySheet.set(key, [...(alignBySheet.get(key) ?? []), rec]);
      if (!bySheet.has(key)) bySheet.set(key, []);
    }
    for (const [sheetName, group] of bySheet) {
      const ws = await wb.sheet(sheetName);
      if (!ws) {
        if (group.length) run.listFail(book, group, new Error(`${listLabel(book)}에 '${sheetName}' 시트가 없습니다.`));
        for (const rec of group) remaining.delete(rec);
        continue;
      }
      const LAST = 6000;
      const colF = await wb.readValues(ws.id, `F6:F${LAST}`);
      const colY = await wb.readValues(ws.id, `Y6:Y${LAST}`);
      // 군포·마전: Y(앱 ID)가 없는 기존 행도 날짜+라인+포인트가 같으면 같은 검사로 보고 다시 쓰지 않는다.
      // 두 리스트 모두: Y(앱 ID)가 없는 기존 줄도 날짜+라인+포인트가 같으면 같은 검사로 보고 다시 쓰지 않는다
      // (12/4 합정: 이미 있던 12/2 S05·S06 줄 아래에 같은 줄을 또 씀).
      const colE = await wb.readValues(ws.id, `E6:E${LAST}`);
      const colG = await wb.readValues(ws.id, `G6:G${LAST}`);
      // 군포·마전: 순번(A)이 비어 있는 새 행에 다음 번호를 쓴다(미리 적힌 번호는 그대로).
      const colA = layout.fillSeq ? await wb.readValues(ws.id, `A6:A${LAST}`) : [];
      const seqAt = (row: number): number | null => {
        const v = colA[row - 6]?.[0];
        if (typeof v === "number") return v;
        if (typeof v === "string" && /^\d+$/.test(v.trim())) return Number(v.trim());
        return null;
      };
      const nextSeq = (row: number): number | undefined => {
        if (!layout.fillSeq || seqAt(row) !== null) return undefined;
        let max = 0;
        for (let r = 6; r < row; r++) max = Math.max(max, seqAt(r) ?? 0);
        return max + 1;
      };
      let last = 5;
      const hasLine = (i: number) => {
        const v = colF[i]?.[0];
        return v !== null && v !== undefined && String(v).trim() !== "";
      };
      colF.forEach((_, i) => {
        if (hasLine(i)) last = 6 + i;
      });
      // 라인·포인트 없이 Y(앱 ID)만 남은 줄(엑셀에서 내용만 지우고 남은 흔적): 앱 기록으로 보지 않고,
      // 새 줄은 그 아래에 붙인다(그 자리가 비어 있지 않아 「덮어쓰기 방지」로 멈추던 반영 실패).
      colY.forEach((row, i) => {
        const v = row?.[0];
        if (typeof v === "string" && v.trim() && !hasLine(i)) last = Math.max(last, 6 + i);
      });
      const lastBefore = last;
      // 읽기 검증: 이 기기가 이 시트에 이미 있다고 아는 행(엑셀에서 읽어 온 행·보낸 앱 행)이 있는데
      // F(라인)·Y(앱 ID)가 통째로 비어 읽혔으면 잘못 읽은 것이다(빈 시트로 보고 6행부터 덮어쓴 사고). 쓰지 않고 멈춘다.
      const knownRows = sheetMates(args.all, book, sheetName).filter((r) => !r.deleted && (r.src === "xlsx" || (r.excelRow ?? 0) > 0)).length;
      const filledF = colF.filter((row) => row?.[0] !== null && row?.[0] !== undefined && String(row[0]).trim() !== "").length;
      const filledY = colY.filter((row) => typeof row?.[0] === "string" && row[0].trim() !== "").length;
      const appRowsKnown = sheetMates(args.all, book, sheetName).filter((r) => r.src === "user" && !r.deleted && (r.excelRow ?? 0) > 0).length;
      void filledY;
      void appRowsKnown;
      if (knownRows >= 3 && filledF === 0) {
        throw new GraphError(502, `「${sheetName}」 시트를 비어 있는 것처럼 읽어서 쓰지 않았습니다(덮어쓰기 방지). 잠시 뒤 다시 시도하세요.`, "empty-read");
      }
      const byId = new Map<string, number>();
      const rowsById = new Map<string, number[]>();
      colY.forEach((row, i) => {
        const v = row?.[0];
        if (typeof v !== "string" || !v.trim() || !hasLine(i)) return;
        byId.set(v.trim(), 6 + i);
        rowsById.set(v.trim(), [...(rowsById.get(v.trim()) ?? []), 6 + i]);
      });
      for (const id of byId.keys()) check.present.add(id);
      await alignWithList(wb, ws.id, alignBySheet.get(sheetName) ?? [], rowsById, check);
      // 같은 앱 ID 가 두 줄 이상(엑셀에서 앱 행을 Y 째로 복사함): 어느 줄이 맞는지 모르므로 그 기록은 쓰지 않고
      // 어느 행들인지 알려 준다(한쪽을 지우면 다음 동기화 때 이어서 보냄). 한 줄만 고치면 두 줄이 서로 달라진다.
      const dups = [...rowsById].filter(([, r]) => r.length > 1).map(([id, rows]) => ({ id, rows }));
      const dupIds = new Set(dups.map((d) => d.id));
      if (dups.length) {
        const stuck = group.filter((r) => dupIds.has(r.id));
        if (stuck.length) run.mark(stuck, "list", "wait", duplicateRowsText(sheetName, dups));
        for (const r of stuck) remaining.delete(r);
        for (let i = group.length - 1; i >= 0; i--) if (dupIds.has(group[i].id)) group.splice(i, 1);
        for (const id of dupIds) byId.delete(id);
      }
      // Y(앱 ID)만 남고 라인·포인트가 지워진 줄 = 사람이 엑셀에서 그 기록 줄을 지운 것(11/17 아전 군포 47~52행).
      // 그 기록은 다시 쓰지 않고(다시 쓰면 줄이 늘어 명세서가 부풀려짐) 이 기기에서도 지운다.
      const erased = new Set<string>();
      colY.forEach((row, i) => {
        const v = row?.[0];
        if (typeof v === "string" && v.trim() && !hasLine(i)) erased.add(v.trim());
      });
      for (const id of byId.keys()) erased.delete(id);
      if (erased.size) {
        const gone = [...group, ...(verifyBySheet.get(sheetName) ?? [])].filter((r) => erased.has(r.id) && !r.deleted);
        for (const r of gone) {
          check.pulled.push({ id: r.id, patch: { deleted: true, sync: "synced", syncError: undefined } });
          r.deleted = true;
          run.mark([r], "list", "done");
          remaining.delete(r);
        }
        for (let i = group.length - 1; i >= 0; i--) if (erased.has(group[i].id)) group.splice(i, 1);
        const v = verifyBySheet.get(sheetName);
        if (v) verifyBySheet.set(sheetName, v.filter((r) => !erased.has(r.id)));
      }
      // 앱 ID 를 쓰지 않으므로 엑셀 줄은 날짜+라인+포인트로 찾는다. 한 줄은 한 기록에만 붙인다.
      const colP = await wb.readValues(ws.id, `P6:P${LAST}`);
      const resultAt = (r: number) => String(colP[r - 6]?.[0] ?? "").replace(/\s+/g, "");
      const plain = new Map<string, number[]>();
      colF.forEach((row, i) => {
        const key = rowKey(colE[i]?.[0], row?.[0], colG[i]?.[0]);
        if (key) plain.set(key, [...(plain.get(key) ?? []), 6 + i]);
      });
      const taken = new Set<number>([...byId.values()]);
      const keyRows = new Map<string, number | undefined>();
      const keyRow = (rec: InspectionRecord): number | undefined => {
        if (keyRows.has(rec.id)) return keyRows.get(rec.id);
        const tries: { date: string; line: string; point: string }[] = [{ date: rec.date, line: rec.line, point: rec.point }];
        // 고친 기록: 고치기 전 날짜·라인·포인트로도 찾는다(그 줄을 고친다).
        if (rec.lastSaved) tries.push({ date: rec.lastSaved.date, line: rec.lastSaved.line, point: rec.lastSaved.point });
        for (const d of rec.movedFrom ?? []) tries.push({ date: d, line: rec.line, point: rec.point });
        // 같은 포인트가 두 줄(불합격 → 재검 합격)이면 합부가 같은 줄을 먼저 고른다.
        const want = String(rec.lastSaved?.result ?? rec.result).replace(/\s+/g, "");
        let found: number | undefined;
        for (const t of tries) {
          const rows = (plain.get(rowKey(isoToExcelSerial(t.date), t.line, t.point) ?? "") ?? []).filter((r) => !taken.has(r));
          // 새 기록은 합부까지 같은 줄만(같은 포인트 재검 합격은 불합격 줄을 덮지 않고 새 줄). 고친·지운 기록은 합부가 달라도 그 줄.
          const edited = !!rec.lastSaved || !!rec.movedFrom?.length || !!rec.deleted;
          found = rows.find((r) => resultAt(r) === want) ?? (edited ? rows[0] : undefined);
          if (found !== undefined) break;
        }
        if (found !== undefined) taken.add(found);
        keyRows.set(rec.id, found);
        return found;
      };
      // 보낸 기록인데 리스트에 그 줄(Y 앱 ID)이 없다 = 엑셀에서 지운 것. 리스트가 정답이므로 다시 쓰지 않고 이 기기에서도 지운다
      // (예전에는 다시 썼다 — 12/4 합정 R04 를 지워도 앱이 켜질 때마다 다시 써 넣음).
      for (const rec of verifyBySheet.get(sheetName) ?? []) {
        if (byId.has(rec.id) || dupIds.has(rec.id)) continue;
        const row = keyRow(rec);
        if (row !== undefined) {
          check.present.add(rec.id);
          run.excelRows.set(rec.id, row);
          rec.excelRow = row;
          continue;
        }
        check.pulled.push({ id: rec.id, patch: { deleted: true, sync: "synced", syncError: undefined } });
      }
      // 이미 엑셀에 있는 행(Y 앱 ID 또는 앱 ID 없는 기존 행)은 제자리를 고치고 옮기지 않는다.
      // 새 행만 날짜 → 라인 → 포인트(S1·S2·…·S10 → R…, 재검사는 원본 바로 뒤) 순으로 마지막 행 아래에 붙인다.
      const known = (rec: InspectionRecord) => byId.get(rec.id) ?? keyRow(rec) ?? (rec.src === "xlsx" && rec.excelRow ? rec.excelRow : undefined);
      // 이미 같은 값으로 적혀 있는 줄(손으로 적었거나 전에 보냄): 다시 쓰지 않고 완료로 둔다.
      for (let i = group.length - 1; i >= 0; i--) {
        const rec = group[i];
        if (byId.has(rec.id) || rec.deleted || rec.lastSaved || rec.movedFrom?.length) continue;
        const row = keyRow(rec);
        if (row === undefined || resultAt(row) !== String(rec.result).replace(/\s+/g, "")) continue;
        check.present.add(rec.id);
        run.excelRows.set(rec.id, row);
        rec.excelRow = row;
        run.mark([rec], "list", "done");
        remaining.delete(rec);
        group.splice(i, 1);
      }
      const fresh: InspectionRecord[] = orderForAppend(group.filter((rec) => !known(rec)));
      // 날짜를 바꾼 기록이 있으면 같은 라인의 앱 행(Y)끼리 자리만 바꿔 날짜 → 라인 → 포인트 순으로 둔다.
      // 행을 끼우거나 지우지 않는다. 이번 묶음이 아닌 같은 라인 앱 행도 자리가 바뀌면 함께 다시 쓴다.
      const moves = planLineReorder(byId, sheetMates(args.all, book, sheetName));
      const mates = [...moves.values()].map((m) => m.rec).filter((r) => !group.includes(r));
      const ordered = [...group.filter((rec) => known(rec)), ...fresh];
      const writeAt = async (rec: InspectionRecord, target: number, reorder: boolean, appended = false) => {
        const input = toWrite(rec);
        const options =
          layout.diameter === "value"
            ? { diameterValue: input.clear ? undefined : listDiameterValue(rec.line), seq: input.clear ? undefined : nextSeq(target) }
            : {};
        const row = listRowFormulas(target, input, options);
        // 자리를 바꿔 쓰는 행: 재질(K)이 없으면 그 자리에 있던 다른 기록의 재질을 지운다.
        if (reorder && row[10] === null) row[10] = "";
        await wb!.writeFormulas(ws.id, `A${target}:Y${target}`, [row]);
        if (typeof row[0] === "number" && colA.length) {
          while (colA.length <= target - 6) colA.push([null]);
          colA[target - 6] = [row[0]];
        }
        run.excelRows.set(rec.id, target);
        rec.excelRow = target;
        mirrorListLocally(rec, target, appended);
      };
      // 덮어쓰기 방지: 새로 붙일 행들이 정말 비어 있는지 엑셀에서 다시 읽어 확인한다(라인·포인트·합부·앱 ID 중 하나라도 있으면 쓰지 않음).
      const appendCount = ordered.filter((rec) => !(moves.get(rec.id)?.row ?? known(rec)) && !rec.deleted).length;
      if (appendCount > 0) {
        const from = last + 1;
        const to = last + appendCount;
        const block = await wb.readValues(ws.id, `A${from}:Y${to}`);
        const busyRow = block.findIndex((cells) => [5, 6, 15, 24].some((i) => cells?.[i] !== null && cells?.[i] !== undefined && String(cells[i]).trim() !== ""));
        if (busyRow >= 0) {
          throw new GraphError(409, `「${sheetName}」 ${from + busyRow}행이 비어 있지 않아 새 줄을 쓰지 않았습니다(덮어쓰기 방지). 리스트 탭에서 확인하세요.`, "append-target-busy");
        }
      }
      for (const rec of mates) await writeAt(rec, moves.get(rec.id)!.row, true);
      for (const rec of mates) byId.set(rec.id, moves.get(rec.id)!.row);
      for (const rec of ordered) {
        // 같은 앱 ID(Y)가 이미 있으면 그 행을 고친다. 다시 보내도 행이 늘지 않는다.
        let target = moves.get(rec.id)?.row ?? known(rec);
        if (rec.deleted && !target) {
          run.mark([rec], "list", "done");
          remaining.delete(rec);
          continue;
        }
        const appended = !target;
        if (!target) {
          last += 1;
          target = last;
        }
        await writeAt(rec, target, moves.has(rec.id), appended);
        byId.set(rec.id, target);
        run.mark([rec], "list", "done");
        remaining.delete(rec);
        written += 1;
      }
      if (last > lastBefore && lastBefore >= 6) {
        await copyRowFormat(wb!, ws.id, lastBefore, lastBefore + 1, last).catch((error) => console.warn(`${listLabel(book)} '${sheetName}' 새 행 서식 복사 실패(값은 저장됨)`, error));
      }
      // 리스트 숫자 점검: 쓴 뒤 다시 읽어 이번 날짜·라인의 줄 수·중복 포인트를 본다. 점검이 실패해도 동기화는 그대로.
      const targets = [...group, ...(verifyBySheet.get(sheetName) ?? [])];
      if (targets.length && last >= 6) {
        try {
          const back = await wb.readValues(ws.id, `E6:G${last}`);
          const rows = back.map((v, i) => ({ row: 6 + i, date: v?.[0], line: v?.[1], point: v?.[2] }));
          const res = checkListRows(sheetName, rows, targets, sheetMates(args.all, book, sheetName), run.excelRows);
          run.report.listChecked = [...(run.report.listChecked ?? []), ...res.checked];
          run.report.listChecks = [...(run.report.listChecks ?? []), ...res.issues];
        } catch (error) {
          console.warn(`${listLabel(book)} '${sheetName}' 리스트 점검 실패(동기화는 그대로)`, error);
        }
      }
    }
    run.listOk(book, written);
  } catch (error) {
    run.listFail(book, remaining, error);
    if (!recs.length && !check.missing.length) return null;
  } finally {
    await wb?.close();
  }
  return check;
}

const LIST_FIELD_COLS = "BCDEFGHIJKLMNOPQRS".split("");

/**
 * 이미 보낸 앱 기록을 Y(앱 ID)가 한 행뿐인 리스트 행 값에 맞춘다(엑셀이 기준). movedFrom 은 남기지 않는다.
 * 날짜가 엑셀과 달랐던 기록(Y 행이 여럿이면 하나라도 다르면)은 이번 동기화에서 작업일지·명세서에 쓰지 않는다.
 */
async function alignWithList(wb: WorkbookSession, sheetId: string, recs: InspectionRecord[], rowsById: Map<string, number[]>, check: ListCheck): Promise<void> {
  const targets = recs.filter((rec) => rowsById.has(rec.id));
  if (!targets.length) return;
  const rows = targets.flatMap((rec) => rowsById.get(rec.id)!);
  const lo = Math.min(...rows);
  const hi = Math.max(...rows);
  const values = await wb.readValues(sheetId, `${LIST_FIELD_COLS[0]}${lo}:${LIST_FIELD_COLS.at(-1)}${hi}`);
  const cellsAt = (row: number) => LIST_FIELD_COLS.map((col, i): { col: string; value: GraphCell } => ({ col, value: values[row - lo]?.[i] ?? null }));
  for (const rec of targets) {
    const recRows = rowsById.get(rec.id)!;
    if (recRows.length > 1) {
      if (recRows.some((row) => excelRowPatch(rec, cellsAt(row)).date)) check.hold.add(rec.id);
      continue;
    }
    const patch = excelRowPatch(rec, cellsAt(recRows[0]));
    if (!Object.keys(patch).length) continue;
    if (patch.date) check.hold.add(rec.id);
    Object.assign(rec, patch);
    check.pulled.push({ id: rec.id, patch });
  }
}

/** 리스트 행의 같은 검사 키(날짜 일련번호|라인|포인트). 셋 중 하나라도 비면 null. */
function rowKey(date: unknown, line: unknown, point: unknown): string | null {
  let serial: number | null = null;
  if (typeof date === "number") serial = Math.floor(date);
  else if (typeof date === "string" && date.trim()) {
    const t = date.trim();
    if (/^\d+(\.\d+)?$/.test(t)) serial = Math.floor(Number(t));
    else {
      const iso = parseFlexibleDate(t);
      if (iso) serial = isoToExcelSerial(iso);
    }
  }
  const l = String(line ?? "").trim();
  const p = String(point ?? "").trim().toUpperCase();
  if (serial === null || !l || !p) return null;
  return `${serial}|${l}|${p}`;
}

/** 앱 화면의 엑셀 미리보기용 사본에도 같은 행을 쓴다. 실패해도 동기화와는 상관없다. */
function mirrorListLocally(rec: InspectionRecord, row: number, appended: boolean): void {
  const book = listBookOf(rec);
  const files = work[book];
  if (!files) return;
  try {
    const sheet = workbookSheets(files).find((x) => x.name.trim() === listSheetOf(rec));
    if (!sheet) return;
    writeListRow(files, sheet.name, { ...toWrite(rec), excelRow: row, atRow: row }, LIST_LAYOUT[book]);
    if (appended) styleAppendedRow(files, sheet.name, row);
  } catch {
    /* 미리보기 사본 */
  }
}

/** 세 번째 탭에서 옮긴 행을 미리보기 사본에도 같은 순서로(B–Y). 사본이 없거나 옮길 수 없으면 false. */
export function mirrorRowMove(book: ListBookKind, sheetName: string, lo: number, sources: number[]): boolean {
  const files = work[book];
  const sheet = files && workbookSheets(files).find((x) => x.name.trim() === sheetName.trim());
  if (!files || !sheet) return false;
  try {
    setXml(files, sheet.path, moveRowCells(xmlText(files, sheet.path), lo, sources, 2, 25));
    return true;
  } catch (error) {
    console.warn(`미리보기 사본 '${sheetName}' 행 순서를 맞추지 못함`, error);
    return false;
  }
}

function cloneFiles(files: ZipFiles): ZipFiles {
  return { ...files };
}

async function iljiStep(args: GraphSyncArgs, run: Run, jobs: InspectionRecord[], candidates: InspectionRecord[], all: InspectionRecord[]): Promise<void> {
  const { config, meta, client } = args;
  const days = new Map<string, InspectionRecord[]>();
  /** 날짜를 바꿔 개수만 다시 쓸 옛 날짜(검사자·시간은 그대로). */
  const oldDays = new Set<string>();
  for (const rec of jobs) {
    if (!needs(rec, "ilji")) continue;
    const key = `${rec.site}|${rec.date}`;
    days.set(key, [...(days.get(key) ?? []), rec]);
    for (const from of rec.movedFrom ?? []) {
      const old = `${rec.site}|${from}`;
      if (old !== key) oldDays.add(old);
      days.set(old, [...(days.get(old) ?? []), rec]);
    }
  }
  for (const key of days.keys()) if (oldDays.has(key) && days.get(key)!.some((r) => `${r.site}|${r.date}` === key)) oldDays.delete(key);
  const verify = new Map<string, InspectionRecord[]>();
  for (const rec of candidates) {
    if (!needs(rec, "ilji")) continue;
    const key = `${rec.site}|${rec.date}`;
    if (days.has(key)) days.get(key)!.push(rec);
    else verify.set(key, [...(verify.get(key) ?? []), rec]);
  }
  if (!days.size && !verify.size) return;
  const allRecs = [...days.values(), ...verify.values()].flat();
  const file = run.file("ilji");
  if (!file?.id) {
    run.fail("ilji", allRecs, new Error("설정에서 작업일지 파일을 고르세요."));
    return;
  }
  try {
    const got = await fetchWorkbook(client, file);
    run.found("ilji", got.file);
    const itemId = got.file.id;
    const before = unzipXlsx(got.value);
    const sheet = findIljiSheet(before);
    // 백필: 작업일지에 그날 그 열이 비어 있을 때만 채운다. 이미 뭔가 적혀 있으면(사람이 적었을 수 있음) 건드리지 않는다.
    for (const [key, recs] of verify) {
      const [site, date] = key.split("|");
      const plan = iljiPlan(site, date, all, config);
      const actual = readIljiDay(before, date, plan.column) ?? [];
      if (!plan.groups.length || actual.length) run.mark(recs, "ilji", "done");
      else days.set(key, recs);
    }
    if (!days.size) {
      run.ok("ilji", 0);
      return;
    }
    const after = cloneFiles(before);
    const okDays: InspectionRecord[][] = [];
    const failed = new Set<InspectionRecord>();
    /** 같은 날 다른 조 줄을 넣으려고 끼운 행(순서대로). OneDrive 에도 같은 순서로 넣는다. */
    const inserted: { at: number; count: number }[] = [];
    for (const [key, recs] of days) {
      const [site, date] = key.split("|");
      try {
        applyDayIlji(after, site, date, all, config, meta, !oldDays.has(key), inserted);
        okDays.push(recs);
      } catch (error) {
        run.fail("ilji", recs, error);
        for (const rec of recs) failed.add(rec);
      }
    }
    let baseXml: string | undefined;
    for (const ins of inserted) baseXml = shiftRowNumbers(baseXml ?? readSheet(before, sheet).xml, ins.at, ins.count);
    const writes = toRangeWrites(diffSheet(before, after, sheet, sheet, baseXml));
    if (writes.length || inserted.length) {
      await client.refreshToken();
      const wb = await client.openWorkbook(itemId);
      try {
        const ws = await wb.sheet(sheet);
        if (!ws) throw new Error(`작업일지 시트(${sheet.trim()})를 OneDrive에서 찾지 못했습니다.`);
        for (const ins of inserted) await wb.insertRows(ws.id, ins.at, ins.count);
        for (const w of writes) await wb.writeFormulas(ws.id, w.address, w.formulas);
      } finally {
        await wb.close();
      }
    }
    for (const recs of okDays) run.mark(recs.filter((r) => !failed.has(r)), "ilji", "done");
    run.ok("ilji", okDays.length);
    work.ilji = after;
  } catch (error) {
    run.fail("ilji", allRecs.filter((r) => r.steps?.ilji?.status !== "done"), error);
  }
}

interface MonthGroup {
  site: string;
  ym: string;
  prefix: string;
  recs: InspectionRecord[];
  lines: PautLine[];
}

async function statementStep(args: GraphSyncArgs, run: Run, jobs: InspectionRecord[], candidates: InspectionRecord[], all: InspectionRecord[]): Promise<void> {
  const aj = (r: InspectionRecord) => statementBookOf(args.config, r.site) === "statementAj";
  const ajRecs = [...jobs, ...candidates].filter(aj);
  if (ajRecs.length) await ajeonStatementStep(args, run, ajRecs, all);
  const rest = (r: InspectionRecord) => !aj(r);
  if (jobs.some(rest) || candidates.some(rest)) await statementStepFor(args, run, jobs.filter(rest), candidates.filter(rest), all);
}

/** 데모(로그인 없음)에서는 아전 명세서를 쓰지 않는다. */
export const AJEON_DEMO_TEXT = "아전 군포 명세서는 로그인 후 01 파일에 채웁니다";

/**
 * 아전 군포 명세서: '01_PAUT 거래명세서 (아전).xlsx' 의 '아전 군포 YYMM' 시트(양식은 ajeonStatement.ts).
 * 사람이 적은 줄(같은 날짜·관경)은 그대로 두고, 앱이 쓴 줄·빈 줄에만 쓴다. 시트가 없으면 만들지 않고 대기.
 */
async function ajeonStatementStep(args: GraphSyncArgs, run: Run, recs: InspectionRecord[], all: InspectionRecord[]): Promise<void> {
  const { client } = args;
  const owned = args.ownership ?? ownership;
  const todo = recs.filter((r) => needs(r, "statement"));
  if (!todo.length) return;
  const months = new Map<string, InspectionRecord[]>();
  const addMonth = (site: string, ym: string, rec?: InspectionRecord) => {
    const k = `${site}|${ym}`;
    const list = months.get(k) ?? [];
    if (rec) list.push(rec);
    months.set(k, list);
  };
  for (const rec of todo) {
    addMonth(rec.site, rec.date.slice(0, 7), rec);
    for (const from of rec.movedFrom ?? []) addMonth(rec.site, from.slice(0, 7));
  }
  const file = run.file("statementAj");
  if (!file?.id && !file?.name) {
    run.fail("statement", todo, new Error("설정에서 아전 거래명세서(01) 파일을 고르세요."));
    return;
  }
  try {
    const got = await fetchWorkbook(client, file);
    run.found("statementAj", got.file);
    const itemId = got.file.id;
    if (file.id) moveOwnership(owned, file.id, itemId);
    const before = unzipXlsx(got.value);
    const after = cloneFiles(before);
    const names = workbookSheets(after).map((x) => x.name);
    const plans: { sheet: string; recs: InspectionRecord[]; owned: SheetOwnership }[] = [];
    const missing: { sheet: string; month: number }[] = [];
    for (const [k, group] of months) {
      const [site, ym] = k.split("|");
      const [year, month] = ym.split("-").map(Number);
      const lines = ajeonLines(site, ym, all);
      const sheet = findAjeonSheet(names, year, month);
      if (!sheet) {
        if (!lines.length) {
          run.mark(group, "statement", "done");
          continue;
        }
        const name = expectedAjeonSheet(names, year, month);
        missing.push({ sheet: name, month });
        run.mark(group, "statement", "wait", missingSheetText(name, month));
        continue;
      }
      const res = writeAjeonLines(after, sheet, lines, owned[ownershipKey(itemId, sheet)]);
      plans.push({ sheet, recs: group, owned: res.owned });
    }
    if (plans.length) {
      await client.refreshToken();
      const wb = await client.openWorkbook(itemId);
      try {
        for (const plan of plans) {
          const ws = await waitForSheet(wb, plan.sheet, args.sleep);
          const writes = toRangeWrites(diffSheet(before, after, plan.sheet, plan.sheet));
          for (const w of writes) await wb.writeFormulas(ws.id, w.address, w.formulas);
          owned[ownershipKey(itemId, plan.sheet)] = plan.owned;
          run.mark(plan.recs, "statement", "done");
        }
      } finally {
        await wb.close();
      }
    }
    run.ok("statement", plans.length);
    if (missing.length && run.report.files.statement.status !== "error") {
      run.report.files.statement = { ...run.report.files.statement, message: missingSheetsText(missing) };
    }
    work.statementAj = after;
  } catch (error) {
    run.fail("statement", todo.filter((r) => r.steps?.statement?.status !== "done"), error);
  }
}

async function statementStepFor(args: GraphSyncArgs, run: Run, jobs: InspectionRecord[], candidates: InspectionRecord[], all: InspectionRecord[]): Promise<void> {
  const { config, client } = args;
  const owned = args.ownership ?? ownership;
  const groups = new Map<string, MonthGroup>();
  const verify = new Map<string, MonthGroup>();
  const skipped: InspectionRecord[] = [];
  let skipNote = "";
  const add = (target: Map<string, MonthGroup>, rec: InspectionRecord) => {
    const reason = statementSkipReason(config, rec.site);
    if (reason) {
      run.mark([rec], "statement", "skip", reason);
      skipped.push(rec);
      skipNote = reason;
      return;
    }
    const ym = rec.date.slice(0, 7);
    const key = `${rec.site}|${ym}`;
    const existing = groups.get(key) ?? target.get(key);
    if (existing) existing.recs.push(rec);
    else target.set(key, { site: rec.site, ym, prefix: mappingFor(config.mappings, rec.site).statementPrefix, recs: [rec], lines: [] });
  };
  for (const rec of jobs) if (needs(rec, "statement")) add(groups, rec);
  // 날짜를 바꿔 달이 바뀐 기록: 옛 달 시트도 다시 계산해 그 줄을 지운다(시트가 없으면 지울 것도 없음, 안내 없음).
  const cleanup = new Set<string>();
  for (const rec of jobs) {
    if (!needs(rec, "statement") || statementSkipReason(config, rec.site)) continue;
    for (const from of rec.movedFrom ?? []) {
      const ym = from.slice(0, 7);
      const key = `${rec.site}|${ym}`;
      if (groups.has(key)) continue;
      cleanup.add(key);
      groups.set(key, { site: rec.site, ym, prefix: mappingFor(config.mappings, rec.site).statementPrefix, recs: [], lines: [] });
    }
  }
  for (const rec of candidates) if (needs(rec, "statement")) add(verify, rec);
  if (!groups.size && !verify.size) {
    if (skipped.length) run.report.files.statement = { status: "skip", message: skipNote };
    return;
  }
  const allRecs = [...groups.values(), ...verify.values()].flatMap((g) => g.recs);
  const file = run.file("statement");
  if (!file?.id) {
    run.fail("statement", allRecs, new Error("설정에서 거래명세서 파일을 고르세요."));
    return;
  }
  try {
    const got = await fetchWorkbook(client, file);
    run.found("statement", got.file);
    const itemId = got.file.id;
    moveOwnership(owned, file.id, itemId);
    const before = unzipXlsx(got.value);
    for (const g of [...groups.values(), ...verify.values()]) g.lines = statementLines(g.site, g.ym, all, config);

    // 백필: 그 달 시트에 이 날짜·관경 줄이 없을 때만 채운다.
    for (const [key, g] of verify) {
      const [year, month] = g.ym.split("-").map(Number);
      const names = workbookSheets(before).map((x) => x.name);
      const found = findMonthSheet(names, g.prefix, year, month);
      const rows = found ? readPautRows(before, found.name) : [];
      const missing = g.lines.some((l) => !rows.some((r) => r.date === l.date && r.diameter === l.diameter.toUpperCase()));
      if (missing) groups.set(key, g);
      else run.mark(g.recs, "statement", "done");
    }
    const todo = [...groups.values()];
    if (!todo.length) {
      run.ok("statement", 0);
      return;
    }

    // 새 달 시트는 만들지 않는다(사용자가 직접 만든다). 시트가 없으면 그 현장·달은 건너뛰고 기록은 대기로 둔다.
    // 실패가 아니므로 다른 현장·다른 파일(리스트·작업일지)에는 영향이 없고, 시트가 생기면 다음 동기화 때 채운다.
    const after = cloneFiles(before);
    const names = workbookSheets(after).map((x) => x.name);
    const plans: { sheet: string; inserted: number; insertAt: number; group: MonthGroup; owned: SheetOwnership }[] = [];
    const missingSheets: { sheet: string; month: number }[] = [];
    for (const g of todo) {
      const [year, month] = g.ym.split("-").map(Number);
      const found = findMonthSheet(names, g.prefix, year, month);
      if (!found) {
        if (cleanup.has(`${g.site}|${g.ym}`) && !g.recs.length) continue;
        if (!g.lines.length) {
          // 쓸 줄이 없고 시트도 없으면 할 일이 없다.
          run.mark(g.recs, "statement", "done");
          continue;
        }
        const sheet = expectedMonthSheetName(names, g.prefix, year, month);
        missingSheets.push({ sheet, month });
        run.mark(g.recs, "statement", "wait", missingSheetText(sheet, month));
        continue;
      }
      const res = writePautLines(after, found.name, g.lines, owned[ownershipKey(itemId, found.name)]);
      plans.push({ sheet: found.name, inserted: res.inserted, insertAt: res.insertAt, group: g, owned: res.owned });
    }

    if (plans.length) {
      await client.refreshToken();
      const wb = await client.openWorkbook(itemId);
      try {
        for (const plan of plans) {
          const ws = await waitForSheet(wb, plan.sheet, args.sleep);
          let baseXml: string | undefined;
          if (plan.inserted > 0) {
            await wb.insertRows(ws.id, plan.insertAt, plan.inserted);
            baseXml = shiftRowNumbers(readSheet(before, plan.sheet).xml, plan.insertAt, plan.inserted);
          }
          const writes = toRangeWrites(diffSheet(before, after, plan.sheet, plan.sheet, baseXml));
          for (const w of writes) await wb.writeFormulas(ws.id, w.address, w.formulas);
          owned[ownershipKey(itemId, plan.sheet)] = plan.owned;
          run.mark(plan.group.recs, "statement", "done");
        }
      } finally {
        await wb.close();
      }
    }
    run.ok("statement", plans.length);
    if (missingSheets.length && run.report.files.statement.status !== "error") {
      run.report.files.statement = { ...run.report.files.statement, message: missingSheetsText(missingSheets) };
    }
    work.statement = after;
  } catch (error) {
    run.fail("statement", allRecs.filter((r) => r.steps?.statement?.status !== "done"), error);
  }
}

/** 시트가 Excel 서비스(세션 목록)에 보일 때까지 잠깐 기다린다. */
async function waitForSheet(wb: WorkbookSession, name: string, sleep?: (ms: number) => Promise<void>) {
  for (let i = 0; i < 4; i++) {
    const ws = await (i === 0 ? wb.sheet(name) : wb.worksheets(true).then(() => wb.sheet(name)));
    if (ws) return ws;
    await (sleep ? sleep(1500 * (i + 1)) : new Promise((r) => setTimeout(r, 1500 * (i + 1))));
  }
  throw new GraphError(404, `거래명세서에 '${name}' 시트가 OneDrive에 아직 보이지 않습니다. 잠시 뒤 다시 시도하세요.`);
}

/** 통합 문서를 새 토큰으로 받는다. 저장된 ID 가 404 면 이름으로 찾은 파일(file 이 바뀜). */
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
