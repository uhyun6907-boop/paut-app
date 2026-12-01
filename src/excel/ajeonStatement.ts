import { isoToExcelSerial, parseFlexibleDate } from "../domain/dates";
import { findMonthSheet, latestSheet, suggestSheetName } from "../domain/mapping";
import { AJEON_POINT_PRICE } from "../domain/monthly";
import { isPassing } from "../domain/billing";
import { diameterNumber } from "../domain/size";
import type { InspectionRecord } from "../domain/types";
import { cellText, readSheet, setCell, setXml, type ZipFiles } from "./ooxml";
import type { SheetOwnership } from "./statementBook";

/**
 * 아전 군포 명세서(01_PAUT 거래명세서 (아전).xlsx) — 02 와 양식이 다르다.
 * 시트 이름: '아전 군포 2611' (접두어 + 공백 + YYMM).
 * 표: '일자' 머리 행 아래부터 '합계' 행 앞까지.
 *   A 일자(날짜) · B 품명 · E 관경 · F 수량(개소) · G 단가(개소당) · H 금액(=F*G) · I 비고 · K 검사원
 * 하루·관경마다 한 줄(합격 개소 수). 사람이 적은 줄은 건드리지 않고, 같은 날짜·관경을 사람이 이미 적었으면 앱은 그 줄을 쓰지 않는다.
 */
export const AJEON_SHEET_PREFIX = "아전 군포";
export const AJEON_ITEM = "위상배열초음파탐상검사";

export interface AjeonLine {
  date: string;
  diameter: string;
  count: number;
  unitPrice: number;
}

/** 그 달 아전 군포 줄: 날짜·관경별 합격 개소 수. 단가를 모르는 관경은 뺀다. */
export function ajeonLines(site: string, ym: string, records: InspectionRecord[]): AjeonLine[] {
  const map = new Map<string, AjeonLine>();
  for (const r of records) {
    if (r.deleted || r.site !== site || !r.date.startsWith(ym) || !isPassing(r.result)) continue;
    const n = diameterNumber(r.diameter);
    const price = AJEON_POINT_PRICE[String(n ?? "")];
    if (n == null || price == null) continue;
    const key = `${r.date}|${n}A`;
    const line = map.get(key) ?? { date: r.date, diameter: `${n}A`, count: 0, unitPrice: price };
    line.count += 1;
    map.set(key, line);
  }
  return [...map.values()].sort((a, b) => a.date.localeCompare(b.date) || a.diameter.localeCompare(b.diameter));
}

export function findAjeonSheet(names: string[], year: number, month: number): string | null {
  return findMonthSheet(names, AJEON_SHEET_PREFIX, year, month)?.name ?? null;
}

export function expectedAjeonSheet(names: string[], year: number, month: number): string {
  return findAjeonSheet(names, year, month) ?? suggestSheetName(AJEON_SHEET_PREFIX, latestSheet(names, AJEON_SHEET_PREFIX), year, month);
}

const key = (date: string, diameter: string) => `${date}|${diameter.toUpperCase()}`;
const flat = (s: string) => s.replace(/\s/g, "");

interface Slot {
  row: number;
  blank: boolean;
  app: boolean;
  key: string;
}

function table(cells: Map<string, { col: string; row: number; v?: string }>): { first: number; last: number } {
  let max = 0;
  for (const c of cells.values()) max = Math.max(max, c.row);
  let header = 0;
  for (let r = 1; r <= Math.min(max, 60) && !header; r++) if (flat(cellText(cells, "A", r)) === "일자") header = r;
  if (!header) throw new Error("아전 명세서 시트에서 '일자' 머리 행을 찾지 못했습니다.");
  let total = 0;
  for (let r = header + 1; r <= max && !total; r++) if (flat(cellText(cells, "A", r)).includes("합계")) total = r;
  if (!total) throw new Error("아전 명세서 시트에서 '합계' 행을 찾지 못했습니다.");
  return { first: header + 1, last: total - 1 };
}

function slots(cells: Map<string, { col: string; row: number; v?: string }>, owned: SheetOwnership): Slot[] {
  const { first, last } = table(cells);
  const out: Slot[] = [];
  for (let r = first; r <= last; r++) {
    const vals = ["A", "B", "C", "D", "E", "F", "G", "H", "I"].map((c) => cellText(cells, c, r));
    const blank = vals.every((v) => !v.trim() || v.trim() === "0");
    const date = parseFlexibleDate(cellText(cells, "A", r));
    const dia = /(\d{2,4})\s*A/i.exec(cellText(cells, "E", r))?.[1];
    const k = key(date, dia ? `${dia}A` : "");
    const count = Number(cellText(cells, "F", r));
    const note = cellText(cells, "I", r).trim();
    const app = !blank && !note && owned[k] != null && owned[k] === count;
    out.push({ row: r, blank, app, key: k });
  }
  return out;
}

/** 시트의 줄(날짜|관경) 중 사람이 적은 것. */
export function ajeonManualKeys(files: ZipFiles, sheet: string, owned: SheetOwnership = {}): Set<string> {
  const { cells } = readSheet(files, sheet);
  return new Set(slots(cells, owned).filter((s) => !s.blank && !s.app).map((s) => s.key));
}

export interface AjeonWriteResult {
  owned: SheetOwnership;
  /** 사람이 이미 적어 앱이 쓰지 않은 줄 수 */
  kept: number;
}

/**
 * 그 달 시트에 쓴다. 앱이 쓴 줄과 빈 줄만 쓰고, 앱이 쓴 줄이 더는 없으면 비운다.
 * 칸이 모자라면 행을 끼워 넣지 않고(합계·서식이 깨질 수 있다) 오류를 낸다.
 */
export function writeAjeonLines(files: ZipFiles, sheet: string, lines: AjeonLine[], owned: SheetOwnership = {}): AjeonWriteResult {
  const { cells, xml, info } = readSheet(files, sheet);
  const all = slots(cells, owned);
  const manual = new Set(all.filter((s) => !s.blank && !s.app).map((s) => s.key));
  const todo = lines.filter((l) => !manual.has(key(l.date, l.diameter)));
  const writable = all.filter((s) => s.blank || s.app);
  if (writable.length < todo.length) {
    throw new Error(`'${sheet}' 시트에 빈 줄이 모자랍니다(필요 ${todo.length}줄, 빈 줄 ${writable.length}줄). 합계 위에 줄을 넣어 주세요.`);
  }
  let next = xml;
  const wrote: SheetOwnership = {};
  writable.forEach((slot, i) => {
    const line = todo[i];
    if (!line) {
      if (slot.app) for (const col of ["A", "B", "E", "F", "G", "H"]) next = setCell(next, col + slot.row, { kind: "empty" });
      return;
    }
    const r = slot.row;
    next = setCell(next, "A" + r, { kind: "number", n: isoToExcelSerial(line.date) });
    next = setCell(next, "B" + r, { kind: "inline", text: AJEON_ITEM });
    next = setCell(next, "E" + r, { kind: "inline", text: line.diameter });
    next = setCell(next, "F" + r, { kind: "number", n: line.count });
    next = setCell(next, "G" + r, { kind: "number", n: line.unitPrice });
    next = setCell(next, "H" + r, { kind: "formula", formula: `F${r}*G${r}`, cached: line.count * line.unitPrice, cachedType: "n" });
    wrote[key(line.date, line.diameter)] = line.count;
  });
  setXml(files, info.path, next);
  return { owned: wrote, kept: lines.length - todo.length };
}
