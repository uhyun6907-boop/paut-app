import { describe, expect, it } from "vitest";
import { mergeListAndInputCards, type InputCard, type ListCard } from "./cardMerge";
import { cardsForLine, type ListPointRow } from "./listCards";
import real from "./fixtures/realListFull.json";

const HJ = "HJ-M-006-350A";
const hjRows: ListPointRow[] = (real as { sheets: { sheet: string; rows: ListPointRow[] }[] }).sheets
  .find((s) => s.sheet.trim() === "드림 합정주공")!.rows
  .map(({ date, line, point, result }) => ({ date, line, point, result }));

const view = (cards: (ListCard | InputCard)[]) =>
  cards.map((card) => "list" in card ? `${card.point}${card.list.reinspect ? "재" : ""}✓` : `${card.point}${card.date ?? "*"}`);
const listed = (date: string, prefix: string) => cardsForLine(hjRows, { line: HJ, date, prefix });

describe("리스트 카드 + 입력 카드", () => {
  it("리스트에 그 날 행이 없으면 입력 카드만", () => {
    const inputs: InputCard[] = [{ point: "S02", date: "2026-12-04" }, { point: "S01", date: "2026-12-03" }, { point: "S03", date: null }];
    expect(view(mergeListAndInputCards(listed("2026-12-05", "S"), inputs, "2026-12-05"))).toEqual(["S012026-12-03", "S022026-12-04", "S03*"]);
    expect(view(mergeListAndInputCards([], [], "2026-12-05"))).toEqual([]);
  });

  it("리스트만 있으면 리스트 카드만", () => {
    expect(view(mergeListAndInputCards(listed("2026-12-02", "S"), [], "2026-12-02"))).toEqual(["S05✓", "S06✓", "S08✓"]);
  });

  it("같은 날 같은 포인트의 기록·드래프트는 리스트 카드 한 장, 다른 날 기록은 남는다", () => {
    const inputs: InputCard[] = [
      { point: "S05", date: "2026-12-02" },
      { point: "S6", date: null },
      { point: "S08", date: "2026-11-25" },
    ];
    expect(view(mergeListAndInputCards(listed("2026-12-02", "S"), inputs, "2026-12-02"))).toEqual(["S05✓", "S06✓", "S08✓", "S082026-11-25"]);
  });

  it("합정 12/2 실제 행: S05 S06 S08(재 없음)과 사용자가 추가한 드래프트 S09, 빈 번호 S07 은 채우지 않음", () => {
    const merged = mergeListAndInputCards(listed("2026-12-02", "S"), [{ point: "S09", date: null }], "2026-12-02");
    expect(view(merged)).toEqual(["S05✓", "S06✓", "S08✓", "S09*"]);
    expect(merged.map((card) => card.point)).not.toContain("S07");
  });

  it("합정 11/25 R 은 R04 만 재", () => {
    expect(view(mergeListAndInputCards(listed("2026-11-25", "R"), [], "2026-11-25"))).toEqual(["R01✓", "R02✓", "R03✓", "R04재✓"]);
  });

  it("합정 11/25 R04 재검사 드래프트는 리스트에 R04 가 있어도 숨지 않고, 일반 R04 드래프트는 숨는다", () => {
    const inputs: InputCard[] = [
      { point: "R04", date: null },
      { point: "R04", date: null, re: true, reinspectDraft: true },
    ];
    const merged = mergeListAndInputCards(listed("2026-11-25", "R"), inputs, "2026-11-25");
    expect(view(merged)).toEqual(["R01✓", "R02✓", "R03✓", "R04재✓", "R04*"]);
    expect(merged.at(-1)).toBe(inputs[1]);
  });
});
