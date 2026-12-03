import { describe, expect, it } from "vitest";
import { cardsForLine, checkedPointLabels, uniquePointCount } from "./listCards";
import { mockGunpoRows, mockHapjeongRows, MOCK_GP_LINE, MOCK_HJ_LINE } from "../ui/mockList";

describe("엑셀 리스트에서 카드 체크", () => {
  const rows = mockHapjeongRows();

  it("드림 합정 12/2 는 S05·S06·S08 와 R05·R06·R08 만 체크되고, S06 은 재검사, S07 은 빈 칸", () => {
    expect(checkedPointLabels(rows, { line: MOCK_HJ_LINE, date: "2026-12-02" })).toEqual(["R05", "R06", "R08", "S05", "S06", "S08"]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-02", prefix: "S" })).toEqual([
      { point: "S05", checked: true, result: "합격", reinspect: false },
      { point: "S06", checked: true, result: "합격", reinspect: true },
      { point: "S07", checked: false, result: "", reinspect: false },
      { point: "S08", checked: true, result: "합격", reinspect: false },
    ]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-02", prefix: "R" }).filter((card) => card.checked).map((card) => card.point)).toEqual(["R05", "R06", "R08"]);
  });

  it("같은 날짜의 다른 날 포인트는 켜지지 않는다", () => {
    const dec1 = cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-01", prefix: "S" }).filter((card) => card.checked).map((card) => card.point);
    expect(dec1).toEqual(["S01", "S02", "S03", "S04"]);
    expect(cardsForLine(rows, { line: MOCK_HJ_LINE, date: "2026-12-03", prefix: "S" }).find((card) => card.point === "S10")).toMatchObject({ checked: false });
  });

  it("군포 12/1 은 16개가 모두 체크다", () => {
    const gp = mockGunpoRows();
    expect(uniquePointCount(gp, "2026-12-01")).toBe(16);
    expect(cardsForLine(gp, { line: MOCK_GP_LINE, date: "2026-12-01", prefix: "S" }).every((card) => card.checked)).toBe(true);
    expect(cardsForLine(gp, { line: MOCK_GP_LINE, date: "2026-12-01", prefix: "R" })).toHaveLength(8);
  });
});
