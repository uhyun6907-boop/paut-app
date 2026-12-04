import { describe, expect, it } from "vitest";
import { cardsForLine, checkedPointLabels, uniquePointCount, type ListPointRow } from "./listCards";
import { mockGunpoRows, mockHapjeongRows, MOCK_GP_LINE, MOCK_HJ_LINE } from "../ui/mockList";

const labels = (rows: ListPointRow[], date: string, prefix: string, line = MOCK_HJ_LINE) =>
  cardsForLine(rows, { line, date, prefix }).map((card) => card.point);

describe("엑셀 리스트에서 카드", () => {
  const rows = mockHapjeongRows();

  it("드림 합정 12/2 는 S05·S06·S08 와 R05·R06·R08 만, 합격 두 줄은 재검사가 아니다", () => {
    expect(checkedPointLabels(rows, { line: MOCK_HJ_LINE, date: "2026-12-02" })).toEqual(["R05", "R06", "R08", "S05", "S06", "S08"]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-02", prefix: "S" })).toEqual([
      { point: "S05", checked: true, result: "합격", reinspect: false },
      { point: "S06", checked: true, result: "합격", reinspect: false },
      { point: "S08", checked: true, result: "합격", reinspect: false },
    ]);
    expect(labels(rows, "2026-12-02", "R")).toEqual(["R05", "R06", "R08"]);
  });

  it("빈 번호는 카드로 채우지 않는다", () => {
    expect(labels(rows, "2026-12-01", "S")).toEqual(["S07", "S09", "S12", "S14"]);
    expect(labels(rows, "2026-12-03", "S")).toEqual(["S10", "S11", "S13"]);
    expect(labels(rows, "2026-12-03", "S", "HJ-M-007-200A")).toEqual(["S01"]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-04", prefix: "S" })).toEqual([]);
  });

  it("불합격 뒤 합격이 오면 재검사(합정 11/25 R04)", () => {
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-11-25", prefix: "R" }).filter((card) => card.reinspect).map((card) => card.point)).toEqual(["R04"]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-11-25", prefix: "S" }).some((card) => card.reinspect)).toBe(false);
  });

  it("비고에 '재검'이 있으면 재검사, 불합격만 있으면 불합격이고 재검사 아님", () => {
    const own: ListPointRow[] = [
      { date: "2026-12-05", line: "L", point: "S01", result: "합격", note: "재검" },
      { date: "2026-12-05", line: "L", point: "S02", result: "불합격" },
      { date: "2026-12-05", line: "L", point: "S03", result: "합격" },
      { date: "2026-12-05", line: "L", point: "S03", result: "불합격" },
    ];
    expect(cardsForLine(own, { line: "L", date: "2026-12-05", prefix: "S" })).toEqual([
      { point: "S01", checked: true, result: "합격", reinspect: true },
      { point: "S02", checked: true, result: "불합격", reinspect: false },
      { point: "S03", checked: true, result: "불합격", reinspect: false },
    ]);
  });

  it("군포 12/1 은 S13–S20 · R13–R20 16개", () => {
    const gp = mockGunpoRows();
    expect(uniquePointCount(gp, "2026-12-01")).toBe(16);
    expect(labels(gp, "2026-12-01", "S", MOCK_GP_LINE)).toEqual(["S13", "S14", "S15", "S16", "S17", "S18", "S19", "S20"]);
    expect(labels(gp, "2026-12-01", "R", MOCK_GP_LINE)).toHaveLength(8);
  });
});
