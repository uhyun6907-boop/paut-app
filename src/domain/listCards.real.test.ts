/** 실제 NDT 리스트(OneDrive)에서 뽑은 행과, 앱 코드와 따로 계산한 정답(realListFull.json)으로 카드·점검을 맞춘다. */
import { describe, expect, it } from "vitest";
import { isoToExcelSerial } from "./dates";
import { cardsForLine, checkedPointLabels, lineKey, pointKey, uniquePointCount, uniquePointsOnDay, type ListPointRow } from "./listCards";
import { parsePoint } from "./point";
import { PASS, type InspectionRecord } from "./types";
import real from "./fixtures/realListFull.json";
import { checkListRows, replaceSheetChecks, uniquePointsForDay } from "../excel/listCheck";
import { listRowsFromTable } from "../excel/listRows";
import type { LiveRow } from "../excel/liveList";
import { rec } from "../test/realBooks";

interface ExpectedCard {
  point: string;
  reinspect: boolean;
  result: string;
  rows: number;
}
interface Expected {
  date: string;
  lineKey: string;
  line: string;
  prefix: string;
  cards: ExpectedCard[];
}
interface RealSheet {
  sheet: string;
  rows: { row: number; date: string; line: string; point: string; result: string }[];
  expected: Expected[];
}

const sheets = (real as { sheets: RealSheet[] }).sheets;
const sheetOf = (name: string) => sheets.find((s) => s.sheet.trim() === name.trim())!;
const pointRows = (s: RealSheet): ListPointRow[] => s.rows.map(({ date, line, point, result }) => ({ date, line, point, result }));
const byPointOrder = (a: string, b: string) => a.localeCompare(b, "en", { numeric: true });
const comboKey = (date: string, line: string, prefix: string) => `${date}|${lineKey(line)}|${prefix}`;
const asCards = (cards: ExpectedCard[]) => cards.map(({ point, reinspect, result }) => ({ point, checked: true, result, reinspect }));

function expectedPointsOnDay(s: RealSheet, date: string): string[] {
  return [...new Set(s.expected.filter((e) => e.date === date).flatMap((e) => e.cards.map((c) => c.point)))].sort(byPointOrder);
}

describe.each(sheets.map((s) => [s.sheet, s] as const))("실제 리스트 '%s'", (_name, s) => {
  const rows = pointRows(s);

  it("모든 날짜·라인·접두어의 카드가 정답과 같다(포인트·순서·재검사·판정, 전부 체크)", () => {
    for (const e of s.expected) {
      expect(cardsForLine(rows, { line: e.line, date: e.date, prefix: e.prefix }), `${e.date} ${e.line} ${e.prefix}`).toEqual(asCards(e.cards));
    }
  });

  it("정답에 없는 날짜·라인·접두어에는 카드가 없다", () => {
    const want = new Set(s.expected.map((e) => comboKey(e.date, e.line, e.prefix)));
    const seen = new Map<string, ListPointRow>();
    for (const row of rows) seen.set(comboKey(row.date, row.line, parsePoint(pointKey(row.point))?.prefix ?? ""), row);
    expect([...seen.keys()].sort()).toEqual([...want].sort());
    for (const [, row] of seen) {
      for (const prefix of ["S", "R", "P"]) {
        if (want.has(comboKey(row.date, row.line, prefix))) continue;
        expect(cardsForLine(rows, { line: row.line, date: row.date, prefix }), `${row.date} ${row.line} ${prefix}`).toEqual([]);
      }
    }
  });

  it("날짜별 고유 포인트(uniquePointCount·uniquePointsOnDay·uniquePointsForDay·checkedPointLabels)가 정답과 같다", () => {
    for (const date of new Set(s.expected.map((e) => e.date))) {
      const points = expectedPointsOnDay(s, date);
      expect(uniquePointCount(rows, date), date).toBe(points.length);
      expect(uniquePointsOnDay(rows, date), date).toEqual(points);
      expect(uniquePointsForDay(rows, date), date).toEqual(points);
      for (const e of s.expected.filter((x) => x.date === date)) {
        const onLine = s.expected.filter((x) => x.date === date && x.lineKey === e.lineKey).flatMap((x) => x.cards.map((c) => c.point)).sort(byPointOrder);
        expect(checkedPointLabels(rows, { line: e.line, date }), `${date} ${e.line}`).toEqual(onLine);
      }
    }
  });
});

describe("사람이 읽는 실제 케이스", () => {
  const hj = pointRows(sheetOf("드림 합정주공"));
  const aj = pointRows(sheetOf("아전 군포 PA"));
  const view = (rows: ListPointRow[], date: string, line: string, prefix: string) =>
    cardsForLine(rows, { line, date, prefix }).map((c) => `${c.point}${c.reinspect ? "재" : ""}`);

  it("합정 12/2 HJ-M-006-350A: 합격 두 줄인 S05·S06 도 재검사 아님", () => {
    expect(view(hj, "2026-12-02", "HJ-M-006-350A", "S")).toEqual(["S05", "S06", "S08"]);
    expect(view(hj, "2026-12-02", "HJ-M-006-350A", "R")).toEqual(["R05", "R06", "R08"]);
  });

  it("합정 12/1 은 S07·S09·S12·S14 / R07·R09·R12·R14 만(빈 번호 없음)", () => {
    expect(view(hj, "2026-12-01", "HJ-M-006-350A", "S")).toEqual(["S07", "S09", "S12", "S14"]);
    expect(view(hj, "2026-12-01", "HJ-M-006-350A", "R")).toEqual(["R07", "R09", "R12", "R14"]);
  });

  it("합정 12/3 은 두 라인", () => {
    expect(view(hj, "2026-12-03", "HJ-M-006-350A", "S")).toEqual(["S10", "S11", "S13"]);
    expect(view(hj, "2026-12-03", "HJ-M-006-350A", "R")).toEqual(["R10", "R11", "R13"]);
    expect(view(hj, "2026-12-03", "HJ-M-007-200A", "S")).toEqual(["S01"]);
    expect(view(hj, "2026-12-03", "HJ-M-007-200A", "R")).toEqual(["R01"]);
  });

  it("합정 11/25 는 불합격 뒤 합격인 R04 만 재검사", () => {
    expect(view(hj, "2026-11-25", "HJ-M-006-350A", "S")).toEqual(["S01", "S02", "S03", "S04"]);
    expect(view(hj, "2026-11-25", "HJ-M-006-350A", "R")).toEqual(["R01", "R02", "R03", "R04재"]);
  });

  it("아전 군포 11/17 = S07–S12 / R07–R12, 12/1 = S13–S20 / R13–R20, 재검사 없음", () => {
    const range = (p: string, a: number, b: number) => Array.from({ length: b - a + 1 }, (_, i) => `${p}${String(a + i).padStart(2, "0")}`);
    expect(view(aj, "2026-11-17", "GP-002-750A", "S")).toEqual(range("S", 7, 12));
    expect(view(aj, "2026-11-17", "GP-002-750A", "R")).toEqual(range("R", 7, 12));
    expect(view(aj, "2026-12-01", "GP-002-750A", "S")).toEqual(range("S", 13, 20));
    expect(view(aj, "2026-12-01", "GP-002-750A", "R")).toEqual(range("R", 13, 20));
  });
});

describe("listRowsFromTable 을 거쳐도 같다", () => {
  it("합정 시트 전체: 날짜 칸이 일련번호이거나(위와 같은 날짜면) 비어 있어도 정답과 같다", () => {
    const s = sheetOf("드림 합정주공");
    const live: LiveRow[] = s.rows.map((r, i) => {
      const sameAsAbove = i > 0 && s.rows[i - 1].date === r.date;
      const cell = (col: string, value: string | number) => ({ address: `${col}${r.row}`, col, row: r.row, value, formula: false });
      return { row: r.row, cells: [cell("E", sameAsAbove ? "" : isoToExcelSerial(r.date)), cell("F", r.line), cell("G", r.point), cell("P", r.result), cell("S", "")] };
    });
    const rows = listRowsFromTable(live);
    expect(rows.map(({ date, line, point, result }) => ({ date, line, point, result }))).toEqual(pointRows(s));
    for (const e of s.expected) {
      expect(cardsForLine(rows, { line: e.line, date: e.date, prefix: e.prefix }), `${e.date} ${e.line} ${e.prefix}`).toEqual(asCards(e.cards));
    }
  });

  it("비고(S열)에 '재검'이 있으면 재검사", () => {
    const cell = (col: string, value: string) => ({ address: `${col}6`, col, row: 6, value, formula: false });
    const rows = listRowsFromTable([{ row: 6, cells: [cell("E", "2026-12-04"), cell("F", "HJ-M-006-350A"), cell("G", "S15"), cell("P", "합격"), cell("S", "재검")] }]);
    expect(cardsForLine(rows, { line: "HJ-M-006-350A", date: "2026-12-04", prefix: "S" })).toEqual([{ point: "S15", checked: true, result: "합격", reinspect: true }]);
  });
});

describe("리스트 숫자 점검(실제 합정 시트)", () => {
  const s = sheetOf("드림 합정주공");
  const sheet = s.sheet.trim();
  const rows = pointRows(s);
  const dates = [...new Set(s.expected.map((e) => e.date))];
  const appRec = (date: string, point: string, partial: Partial<InspectionRecord> = {}) =>
    rec(point, PASS, { date, line: "HJ-M-006-350A", sync: "synced", steps: { list: { status: "done" } }, ...partial });
  const mirror = (only = dates) => only.flatMap((date) => expectedPointsOnDay(s, date).map((point) => appRec(date, point)));
  const check = (recs: InspectionRecord[]) => checkListRows(sheet, rows, recs, recs);

  it("앱 기록이 리스트와 같으면 경고 없음", () => {
    const res = check(mirror());
    expect(res.checked).toHaveLength(dates.length);
    expect(res.issues).toEqual([]);
  });

  it("앱에 포인트 하나가 더 있거나 빠지면 그 날만 경고", () => {
    const extra = check([...mirror(), appRec("2026-12-02", "S07")]);
    expect(extra.issues).toEqual([{ key: `${sheet}|2026-12-02`, text: "드림 합정주공 12/2: 앱 7개 · 리스트 6개" }]);
    const missing = check(mirror().filter((r) => !(r.date === "2026-12-01" && r.point === "R14")));
    expect(missing.issues).toEqual([{ key: `${sheet}|2026-12-01`, text: "드림 합정주공 12/1: 앱 7개 · 리스트 8개" }]);
  });

  it("개수가 같아도 포인트가 다르면 경고", () => {
    const swapped = mirror(["2026-12-01"]).map((r) => (r.point === "S14" ? { ...r, point: "S15" } : r));
    expect(check(swapped).issues.map((i) => i.text)).toEqual(["드림 합정주공 12/1: 앱 8개 · 리스트 8개"]);
  });

  it("앱 기록이 없는 날은 보지 않는다", () => {
    const res = check(mirror(["2026-12-02"]));
    expect(res.checked).toEqual([`${sheet}|2026-12-02`]);
    expect(res.issues).toEqual([]);
  });

  it("그 날 아직 봇으로 안 간 기록이 있으면 건너뛴다", () => {
    const recs = [...mirror(["2026-12-02"]), appRec("2026-12-02", "S07", { sync: "pending", steps: {} })];
    expect(check(recs).issues).toEqual([]);
  });

  it("다시 읽으면 그 시트의 지난 경고는 모두 새 결과로 바뀌고 다른 시트 경고는 남는다", () => {
    const prev = [
      { key: `${sheet}|2026-11-25`, text: "드림 합정주공 11/25: 앱 4개 · 리스트 8개" },
      { key: `${sheet}|2026-10-01`, text: "옛 경고" },
      { key: "아전 군포 PA|2026-11-17", text: "아전 군포 11/17: 앱 11개 · 리스트 12개" },
    ];
    expect(replaceSheetChecks(prev, sheet, check(mirror()).issues)).toEqual([prev[2]]);
    const next = check([...mirror(), appRec("2026-12-02", "S07")]).issues;
    expect(replaceSheetChecks(prev, sheet, next)).toEqual([prev[2], ...next]);
  });
});
