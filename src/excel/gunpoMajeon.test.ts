/**
 * 군포·마전 PA 시트(listGm). 실제로는 합본 '02_NDT 리스트/PAUT NDT 리스트.xlsx' 안의 시트들.
 * 실제 파일 복사본(fixtures/real-list-gunpo-majeon.xlsx)과 가짜 Graph 로만 시험한다(실제 OneDrive 호출 없음).
 */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import type { InspectionRecord } from "../domain/types";
import { FAIL, LIST_GM_FILE, LIST_MERGED_FILE, PASS } from "../domain/types";
import { graphRetry } from "../sync/graph";
import { fixture,
  graphConfig,
  meta,
  realGmRecords,
  realListRecords,
  rec } from "../test/realBooks";
import { bootstrapFromSamples,
  exportBook,
  fileOf,
  restoreStatementOwnership,
  syncPendingDemo } from "./engine";
import { LIST_LAYOUT, listBookOf, parseListWorkbook, writeListRow } from "./listBook";
import { readSheet, setXml, unzipXlsx, workbookSheets, xmlText, type ZipFiles } from "./ooxml";
import { readPautRows } from "./statementBook";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});

beforeEach(() => restoreStatementOwnership({}));

const GP_LINE = "군포산본 이원화 750A-5";
const MJ_LINE = "MJDH-D-D-P-58-005-200A";

/** 군포·마전 기록. listBook 은 일부러 비워 시트 이름으로 길을 찾게 한다(listBookOf). */
function gp(point: string, result: string, partial: Partial<InspectionRecord> = {}): InspectionRecord {
  return rec(point, result, { site: "지성 군포 PA", sheetName: "지성 군포 PA", line: GP_LINE, diameter: "750A", ...partial });
}

function cells(files: ZipFiles, sheet: string) {
  return readSheet(files, sheet).cells;
}

function v(files: ZipFiles, sheet: string, ref: string): string {
  return cells(files, sheet).get(ref)?.v ?? "";
}

function appRows(files: ZipFiles, book: "list" | "listGm" = "listGm"): InspectionRecord[] {
  return parseListWorkbook(files, book).flatMap((s) => s.records).filter((r) => r.src === "user");
}

function allXml(files: ZipFiles): string {
  return Object.keys(files)
    .filter((k) => k.endsWith(".xml"))
    .map((k) => xmlText(files, k))
    .join("\n");
}

describe("군포·마전 리스트 파일 읽기", () => {
  it("PA 시트 3개(지성 군포·아전 군포·지성 마전)를 현장으로 읽고 RT 시트는 건너뛴다. 열 배치는 평택 리스트와 같다", () => {
    const files = unzipXlsx(fixture("real-list-gunpo-majeon.xlsx"));
    expect(workbookSheets(files).map((s) => s.name)).toEqual(["지성 군포 PA", "아전 군포 PA", "지성 마전 PA", "지성마전 RT"]);
    for (const sheet of ["지성 군포 PA", "아전 군포 PA", "지성 마전 PA"]) {
      expect(v(files, sheet, "F4")).toBe("line No.");
      expect(v(files, sheet, "G4")).toBe("Point");
      expect(v(files, sheet, "E4").trim()).toBe("Examination Date");
      expect(v(files, sheet, "P4")).toBe("합부");
      expect(v(files, sheet, "S4")).toBe("비고");
    }
    const sites = parseListWorkbook(files, "listGm");
    expect(sites.map((s) => [s.site, s.records.length])).toEqual([
      ["지성 군포 PA", 128],
      ["아전 군포 PA", 34],
      ["지성 마전 PA", 308],
    ]);
    const recs = sites.flatMap((s) => s.records);
    expect(recs.every((r) => r.listBook === "listGm" && r.src === "xlsx")).toBe(true);
    // 리스트에는 불합격 행도 있다(리스트 규칙). 재검사 R31 은 같은 번호.
    expect(recs.filter((r) => r.result === FAIL).map((r) => `${r.site}:${r.point}`)).toEqual([
      "지성 군포 PA:R31",
      "아전 군포 PA:R10",
      "지성 마전 PA:R03",
      "지성 마전 PA:S25",
    ]);
    const first = sites[0].records[0];
    expect(first).toMatchObject({ date: "2025-11-21", line: "군포산본 이원화 750A-1", point: "S22", diameter: "750A", material: "SPPS380", result: PASS });
  });

  it("마지막 날 합격 개소가 거래명세서와 같다(1 합격 = 1개소): 지성 군포 11/3 4개·11/4 7개", () => {
    const recs = realGmRecords().filter((r) => r.site === "지성 군포 PA" && r.result === PASS);
    expect(recs.filter((r) => r.date === "2026-11-03")).toHaveLength(4);
    expect(recs.filter((r) => r.date === "2026-11-04")).toHaveLength(7);
    const rows = readPautRows(unzipXlsx(fixture("real-statement.xlsx")), "지성군포 2611");
    expect(rows.map((r) => [r.date, r.diameter, r.count])).toEqual([
      ["2026-11-03", "750A", 4],
      ["2026-11-04", "750A", 7],
    ]);
  });

  it("어느 리스트 파일로 갈지: 군포·마전 PA 시트 → 군포·마전 리스트, 평택 현장 → 평택 리스트", () => {
    expect(listBookOf({ sheetName: "지성 군포 PA" })).toBe("listGm");
    expect(listBookOf({ sheetName: " 아전 군포 PA " })).toBe("listGm");
    expect(listBookOf({ sheetName: "지성 마전 PA" })).toBe("listGm");
    expect(listBookOf({ sheetName: " 드림 합정주공" })).toBe("list");
    expect(listBookOf({ sheetName: " 지성 브레인" })).toBe("list");
    expect(realListRecords().every((r) => listBookOf(r) === "list")).toBe(true);
    expect(realGmRecords().every((r) => listBookOf(r) === "listGm")).toBe(true);
    // 예전 설정(listGm 칸 없음) → 합본
    expect(fileOf(graphConfig(), "listGm")).toEqual({ id: LIST_GM_FILE.id, name: "PAUT NDT 리스트.xlsx" });
    expect(fileOf({ ...graphConfig(), files: { ...graphConfig().files, listGm: null } }, "listGm")).toBeNull();
  });

  it("예전 두 리스트 파일(평택, 군포·마전)을 고른 설정은 합본을 쓰고, 직접 고른 다른 파일·데모는 그대로", () => {
    const merged = { id: LIST_MERGED_FILE.id, name: LIST_MERGED_FILE.name };
    const withFiles = (files: Partial<ReturnType<typeof graphConfig>["files"]>) => ({ ...graphConfig(), files: { ...graphConfig().files, ...files } });
    const oldList = { id: "OLD-PT", name: "평택에너지(택지,브레인,합정주공) NDT 리스트.xlsx" };
    const oldGm = { id: "73DF94A06E5230E0!sb824baa8e2754d6b9cf87409b76546b5", name: "PAUT NDT 리스트(군포, 마전).xlsx" };
    expect(fileOf(withFiles({ list: oldList }), "list")).toEqual(merged);
    expect(fileOf(withFiles({ listGm: oldGm }), "listGm")).toEqual(merged);
    expect(fileOf(withFiles({ listGm: { ...oldGm, name: "PAUT NDT 리스트(군포,마전).xlsx" } }), "listGm")).toEqual(merged);
    expect(fileOf(withFiles({ listGm: undefined }), "listGm")).toEqual(merged);
    expect(fileOf(withFiles({ list: null }), "list")).toBeNull();
    const mine = { id: "MINE", name: "내 리스트.xlsx" };
    expect(fileOf(withFiles({ list: mine, listGm: mine }), "list")).toEqual(mine);
    expect(fileOf(withFiles({ list: mine, listGm: mine }), "listGm")).toEqual(mine);
    expect(fileOf(withFiles({ listGm: { id: "GP", name: "군포 마전 RT 사진.xlsx" } }), "listGm")).toEqual({ id: "GP", name: "군포 마전 RT 사진.xlsx" });
  });

  it("합본처럼 한 파일에 평택·군포 시트가 같이 있으면 list 는 평택 시트만, listGm 은 군포·마전 PA 시트만 읽는다", () => {
    const files = unzipXlsx(fixture("real-list.xlsx"));
    setXml(files, "xl/workbook.xml", xmlText(files, "xl/workbook.xml").replace('name=" 지성 브레인"', 'name=" 아전 군포 PA"'));
    const sheetsOf = (book: "list" | "listGm") => parseListWorkbook(files, book).map((x) => x.sheetName);
    expect(sheetsOf("listGm")).toEqual([" 아전 군포 PA"]);
    expect(sheetsOf("list")).not.toContain(" 아전 군포 PA");
    expect(sheetsOf("list")).toContain(" 드림 합정주공");
    expect(sheetsOf("list").some((name) => name.endsWith(" RT"))).toBe(false);
    expect(parseListWorkbook(unzipXlsx(fixture("real-list-gunpo-majeon.xlsx")), "list")).toEqual([]);
    expect(parseListWorkbook(unzipXlsx(fixture("real-list.xlsx")), "listGm")).toEqual([]);
  });

  it("관경(L)은 값으로 쓴다: '군포산본 이원화 750A-5' 의 RIGHT(F,4) 는 '0A-5' 라서 수식이면 틀린다", () => {
    const files = unzipXlsx(fixture("real-list-gunpo-majeon.xlsx"));
    const row = writeListRow(files, "지성 군포 PA", { id: "x-1", date: "2026-11-12", line: GP_LINE, point: "S07", result: PASS, material: "SPPS380" }, LIST_LAYOUT.listGm);
    expect(row).toBe(134);
    const c = cells(files, "지성 군포 PA");
    expect(c.get("L134")?.v).toBe("750A");
    expect(c.get("L134")?.f).toBeUndefined();
    expect(c.get("A134")?.v).toBe("129"); // 미리 적힌 순번은 그대로
  });
});

describe("데모(이 기기 사본)도 같은 규칙", () => {
  it("군포 기록은 군포·마전 사본에만, 합정 기록은 평택 사본에만 쓴다", () => {
    bootstrapFromSamples({
      list: fixture("real-list.xlsx"),
      ilji: fixture("real-worklog.xlsx"),
      statement: fixture("real-statement.xlsx"),
      listGm: fixture("real-list-gunpo-majeon.xlsx"),
    });
    const jobs = [gp("S07", PASS), gp("R07", FAIL), rec("S28", PASS)];
    const all = [...realListRecords(), ...realGmRecords(), ...jobs];
    syncPendingDemo(jobs, all, graphConfig(), meta());
    const gm = unzipXlsx(exportBook("listGm"));
    const py = unzipXlsx(exportBook("list"));
    expect(appRows(gm).map((r) => [r.point, r.result, r.excelRow])).toEqual([
      ["S07", PASS, 134],
      ["R07", FAIL, 135],
    ]);
    expect(appRows(py, "list").some((r) => r.site.includes("군포"))).toBe(false);
    expect(appRows(py, "list").map((r) => r.id)).toContain(jobs[2].id);
    expect(cells(gm, "지성 군포 PA").get("L134")?.f).toBeUndefined();
    expect(allXml(gm)).not.toContain("앱");
  });
});

describe("새 행 서식은 바로 위 행과 같다(지성 마전 PA 313행: 손으로 만든 행)", () => {
  const MJ = "지성 마전 PA";
  const rowTag = (files: ZipFiles, row: number) => new RegExp(`<row r="${row}"([^>]*?)/?>`).exec(readSheet(files, MJ).xml)?.[1] ?? "";
  const styles = (files: ZipFiles, row: number) => {
    const body = new RegExp(`<row r="${row}"[^>]*>([\\s\\S]*?)</row>`).exec(readSheet(files, MJ).xml)?.[1] ?? "";
    return Object.fromEntries([...body.matchAll(/<c r="([A-Z]+)\d+"([^>]*?)\/?>/g)].map((c) => [c[1], /\bs="(\d+)"/.exec(c[2])?.[1]]));
  };
  const height = (attrs: string) => [/\bht="([^"]*)"/.exec(attrs)?.[1], /\bcustomHeight="([^"]*)"/.exec(attrs)?.[1]];

  it("로컬 사본: 새로 붙인 행은 313행의 칸 서식(s)과 행 높이를 받고, 이미 있는 행을 고치면 그 행 서식은 그대로", () => {
    const files = unzipXlsx(fixture("real-list-gunpo-majeon.xlsx"));
    const above = styles(files, 313);
    expect(above).toMatchObject({ A: "39", C: "13", D: "14", H: "14", I: "29", J: "37", K: "45", L: "46", N: "45", P: "47" });
    const row = writeListRow(files, MJ, { id: "app-1", date: "2026-11-17", line: MJ_LINE, point: "S30", result: PASS, material: "SPPS380" }, LIST_LAYOUT.listGm);
    expect(row).toBe(314);
    expect(styles(files, 314)).toMatchObject(above);
    expect(height(rowTag(files, 314))).toEqual(["19.5", "1"]);
    expect(["E", "F", "G", "K", "L", "P", "Y"].map((c) => v(files, MJ, `${c}314`))).toEqual([String(isoToExcelSerial("2026-11-17")), MJ_LINE, "S30", "SPPS380", "200A", PASS, "app-1"]);
    expect(v(files, MJ, "C314")).toBe("");
    expect(v(files, MJ, "N314")).toBe("");

    const before = { styles: styles(files, 313), tag: rowTag(files, 313) };
    writeListRow(files, MJ, { id: "app-2", date: "2026-11-17", line: MJ_LINE, point: "S31", result: FAIL, excelRow: 313 }, LIST_LAYOUT.listGm);
    expect(v(files, MJ, "G313")).toBe("S31");
    expect(styles(files, 313)).toEqual({ ...before.styles, Y: styles(files, 313).Y });
    expect(rowTag(files, 313)).toBe(before.tag);
  });
});
