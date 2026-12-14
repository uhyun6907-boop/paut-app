/**
 * 거래명세서:
 * (A) 비고(I열) 등 엑셀 어디에도 '앱' 같은 표시를 쓰지 않는다. 앱이 쓴 행은 이 기기의 기억(날짜·관경·개수)과
 *     옛 버전이 남긴 I='앱'(읽기만)으로 알아본다. 옛 '앱' 셀은 지우려고 다시 쓰지 않는다.
 * (B) 새 달 시트를 만들지 않는다. 없으면 그 현장·달만 'N월 거래명세서 시트를 만들어주세요 (…)'으로 대기, 시트가 생기면 채운다.
 */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { PASS } from "../domain/types";
import { graphRetry } from "../sync/graph";
import { fixture, graphConfig, meta, realListRecords, rec } from "../test/realBooks";
import { userCreatesMonthSheet } from "../test/userSheet";
import * as engine from "./engine";
import { exportBook, restoreStatementOwnership, syncPendingDemo, bootstrapFromSamples } from "./engine";
import { readSheet, setCell, setXml, unzipXlsx, workbookSheets, type ZipFiles } from "./ooxml";
import * as statementBook from "./statementBook";
import { LEGACY_APP_MARK, readPautRows, readStatement, writePautLines, type PautLine } from "./statementBook";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});

beforeEach(() => restoreStatementOwnership({}));

const NOV = "드림합정26.11";

function line(date: string, count: number, diameter = "350A"): PautLine {
  return { date, diameter, lengthM: 1.2, count, unitPrice: 75000 };
}

function novBook(): ZipFiles {
  const files = unzipXlsx(fixture("real-statement.xlsx"));
  userCreatesMonthSheet(files, "드림합정", 2026, 11);
  return files;
}

function iCell(files: ZipFiles, sheet: string, row: number): string {
  return readSheet(files, sheet).cells.get(`I${row}`)?.v ?? "";
}

/** 옛 버전이 쓴 행처럼: 그 행 I열에 '앱' */
function markLegacy(files: ZipFiles, sheet: string, row: number): void {
  const info = workbookSheets(files).find((s) => s.name === sheet)!;
  setXml(files, info.path, setCell(readSheet(files, sheet).xml, `I${row}`, { kind: "inline", text: LEGACY_APP_MARK }));
}

function setD(files: ZipFiles, sheet: string, row: number, n: number): void {
  const info = workbookSheets(files).find((s) => s.name === sheet)!;
  setXml(files, info.path, setCell(readSheet(files, sheet).xml, `D${row}`, { kind: "number", n }));
}

function setI(files: ZipFiles, sheet: string, row: number, text: string): void {
  const info = workbookSheets(files).find((s) => s.name === sheet)!;
  setXml(files, info.path, setCell(readSheet(files, sheet).xml, `I${row}`, { kind: "inline", text }));
}

const counts = (files: ZipFiles, sheet = NOV) => readStatement(files, sheet).paut.map((p) => [p.date, p.count]);

describe("(A) 비고에 '앱' 표시를 쓰지 않는다 — 단위", () => {
  it("새로 쓴 행의 I열(비고)은 비어 있고, 쓴 줄은 기억(owned)으로 돌려준다", () => {
    const files = novBook();
    const res = writePautLines(files, NOV, [line("2026-11-11", 7), line("2026-11-12", 2)]);
    expect(counts(files)).toEqual([["2026-11-11", 7], ["2026-11-12", 2]]);
    expect(iCell(files, NOV, 12)).toBe("");
    expect(iCell(files, NOV, 13)).toBe("");
    expect(readSheet(files, NOV).xml).not.toContain(">앱<");
    expect(res.owned).toEqual({ "2026-11-11|350A": 7, "2026-11-12|350A": 2 });
  });

  it("표시 없이도 기억으로 같은 행을 고친다(개수 7→8): 줄이 늘지 않고 I열은 여전히 비어 있다", () => {
    const files = novBook();
    const first = writePautLines(files, NOV, [line("2026-11-11", 7)]);
    const second = writePautLines(files, NOV, [line("2026-11-11", 8), line("2026-11-12", 3)], first.owned);
    expect(counts(files)).toEqual([["2026-11-11", 8], ["2026-11-12", 3]]);
    expect(readPautRows(files, NOV)).toHaveLength(2);
    expect(iCell(files, NOV, 12)).toBe("");
    expect(second.owned).toEqual({ "2026-11-11|350A": 8, "2026-11-12|350A": 3 });
  });

  it("기억이 없으면(다른 기기) 같은 날짜·관경 행은 사람 행으로 보고 건너뛴다: 중복 행이 생기지 않는다", () => {
    const files = novBook();
    writePautLines(files, NOV, [line("2026-11-11", 7)]);
    writePautLines(files, NOV, [line("2026-11-11", 8)]);
    expect(counts(files)).toEqual([["2026-11-11", 7]]);
  });

  it("사람이 개수를 고친 행(기억과 다름)은 사람 행으로 보고 덮어쓰지 않는다", () => {
    const files = novBook();
    const first = writePautLines(files, NOV, [line("2026-11-11", 7)]);
    setD(files, NOV, 12, 6);
    const res = writePautLines(files, NOV, [line("2026-11-11", 8)], first.owned);
    expect(counts(files)).toEqual([["2026-11-11", 6]]);
    expect(res.owned).toEqual({});
  });

  it("기록이 지워져 줄이 없어지면 앱이 쓴 행만 비우고, 사람이 그 행 I열에 적은 비고는 남긴다", () => {
    const files = novBook();
    const first = writePautLines(files, NOV, [line("2026-11-11", 7), line("2026-11-12", 2)]);
    setI(files, NOV, 13, "재검 포함");
    writePautLines(files, NOV, [line("2026-11-11", 7)], first.owned);
    expect(counts(files)).toEqual([["2026-11-11", 7]]);
    expect(iCell(files, NOV, 13)).toBe("재검 포함");
  });

  it("옛 버전 행(I='앱')은 그대로 앱 행으로 알아보고 제자리를 고친다. '앱' 셀은 지우지도 새로 쓰지도 않는다", () => {
    const files = novBook();
    writePautLines(files, NOV, [line("2026-11-11", 7)]);
    markLegacy(files, NOV, 12); // 옛 버전이 쓴 행
    const res = writePautLines(files, NOV, [line("2026-11-11", 8), line("2026-11-13", 1)]); // 기억 없음
    expect(counts(files)).toEqual([["2026-11-11", 8], ["2026-11-13", 1]]);
    expect(iCell(files, NOV, 12)).toBe(LEGACY_APP_MARK); // 옛 값 그대로
    expect(iCell(files, NOV, 13)).toBe(""); // 새 행에는 표시 없음
    expect(readPautRows(files, NOV)[0]).toMatchObject({ row: 12, app: true });
    expect(res.owned).toEqual({ "2026-11-11|350A": 8, "2026-11-13|350A": 1 });
  });

  it("옛 '앱' 행의 줄이 없어지면 그 행 전체를 비운다(그 행을 지울 때만 옛 표시도 함께)", () => {
    const files = novBook();
    writePautLines(files, NOV, [line("2026-11-11", 7)]);
    markLegacy(files, NOV, 12);
    writePautLines(files, NOV, []);
    expect(counts(files)).toEqual([]);
    expect(iCell(files, NOV, 12)).toBe("");
  });
});

describe("(B) 새 달 시트를 만들지 않는다 — 운영 코드", () => {
  it("거래명세서 모듈에 시트 복제·새 달 시트 만들기 함수가 없다", () => {
    for (const name of ["ensureMonthSheet", "cloneWorksheet", "monthSheetPosition"]) {
      expect(name in statementBook).toBe(false);
      expect(name in engine).toBe(false);
    }
  });
});

describe("(B) 데모(이 기기 통합 문서)도 시트를 만들지 않는다", () => {
  it("시트가 없으면 대기 + 시트 요청, 시트 수는 그대로", () => {
    bootstrapFromSamples({ list: fixture("real-list.xlsx"), ilji: fixture("real-worklog.xlsx"), statement: fixture("real-statement.xlsx") });
    const before = workbookSheets(unzipXlsx(exportBook("statement"))).map((s) => s.name);
    const jobs = [rec("S28", PASS)];
    const res = syncPendingDemo(jobs, [...realListRecords(), ...jobs], graphConfig(), meta());
    expect(res.get(jobs[0].id)).toMatchObject({
      status: "pending",
      steps: { list: { status: "done" }, ilji: { status: "done" }, statement: { status: "wait", message: "11월 거래명세서 시트를 만들어주세요 (드림합정26.11)" } },
    });
    expect(workbookSheets(unzipXlsx(exportBook("statement"))).map((s) => s.name)).toEqual(before);
  });
});
