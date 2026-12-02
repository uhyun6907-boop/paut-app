import { describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import type { LiveRow } from "../excel/liveList";
import { ALL_MONTHS, filterByMonth, monthChipLabel, monthsOfRows } from "./listMonth";

const row = (n: number, date?: string): LiveRow => ({
  row: n,
  cells: date ? [{ address: `E${n}`, col: "E", row: n, value: isoToExcelSerial(date), formula: false }] : [],
});

describe("리스트 탭 월별 보기", () => {
  const rows = [row(6, "2026-10-08"), row(7, "2026-11-17"), row(8, "2026-11-28"), row(9), row(10, "2026-12-01")];
  it("검사일 기준 달 목록(최근 먼저)과 행 수", () => {
    expect(monthsOfRows(rows)).toEqual([
      { ym: "2026-12", count: 1 },
      { ym: "2026-11", count: 2 },
      { ym: "2026-10", count: 1 },
    ]);
  });
  it("달을 고르면 그 달 행만, 전체면 다", () => {
    expect(filterByMonth(rows, "2026-11").map((r) => r.row)).toEqual([7, 8]);
    expect(filterByMonth(rows, ALL_MONTHS)).toHaveLength(5);
    expect(monthChipLabel("2026-11")).toBe("26.11월");
    expect(monthChipLabel(ALL_MONTHS)).toBe("전체");
  });
});
