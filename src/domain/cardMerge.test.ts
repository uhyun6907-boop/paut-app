import { describe, expect, it } from "vitest";
import { mergeListAndInputCards, type InputCard, type ListCard } from "./cardMerge";
import { cardsForLine, type ListPointRow } from "./listCards";
import real from "./fixtures/realListFull.json";

const HJ = "HJ-M-006-350A";
const hjRows: ListPointRow[] = (real as { sheets: { sheet: string; rows: ListPointRow[] }[] }).sheets
  .find((s) => s.sheet.trim() === "드림 합정주공")!.rows
  .map(({ date, line, point, result }) => ({ date, line, point, result }));

const view = (cards: (ListCard | InputCard)[]) =>
  cards.map((card) => "list" in card ? `${card.point}${card.list.reinspect ? "재" : ""}✓` : `${card.point}${card.date}`);
const listed = (date: string, prefix: string) => cardsForLine(hjRows, { line: HJ, date, prefix });

describe("리스트 카드 + 입력 카드", () => {
  it("리스트에 그 날 행이 없으면 그 날 입력 카드만, 다른 날 기록·드래프트는 안 보인다", () => {
    const inputs: InputCard[] = [{ point: "S02", date: "2026-12-05" }, { point: "S01", date: "2026-12-03" }, { point: "S03", date: "2026-12-04" }];
    expect(view(mergeListAndInputCards(listed("2026-12-05", "S"), inputs, "2026-12-05"))).toEqual(["S022026-12-05"]);
    expect(view(mergeListAndInputCards(listed("2026-12-05", "S"), [], "2026-12-05"))).toEqual([]);
  });

  it("리스트만 있으면 리스트 카드만", () => {
    expect(view(mergeListAndInputCards(listed("2026-12-02", "S"), [], "2026-12-02"))).toEqual(["S05✓", "S06✓", "S08✓"]);
  });

  it("같은 날 같은 포인트의 기록·드래프트는 리스트 카드 한 장", () => {
    const inputs: InputCard[] = [
      { point: "S05", date: "2026-12-02" },
      { point: "S6", date: "2026-12-02" },
      { point: "S08", date: "2026-11-25" },
    ];
    expect(view(mergeListAndInputCards(listed("2026-12-02", "S"), inputs, "2026-12-02"))).toEqual(["S05✓", "S06✓", "S08✓"]);
  });

  it("합정 12/2 실제 행: S05 S06 S08 과 그 날 추가한 S09 만, 다른 날 만든 회색 S01 은 안 보인다", () => {
    const inputs: InputCard[] = [{ point: "S01", date: "2026-12-05" }, { point: "S01", date: "2026-11-25" }, { point: "S09", date: "2026-12-02" }];
    expect(view(mergeListAndInputCards(listed("2026-12-02", "S"), inputs, "2026-12-02"))).toEqual(["S05✓", "S06✓", "S08✓", "S092026-12-02"]);
  });

  it("합정 11/25 R 은 R04 만 재", () => {
    expect(view(mergeListAndInputCards(listed("2026-11-25", "R"), [], "2026-11-25"))).toEqual(["R01✓", "R02✓", "R03✓", "R04재✓"]);
  });

  it("합정 11/25 R04 재검사 드래프트는 리스트에 R04 가 있어도 숨지 않고, 일반 R04 드래프트는 숨는다", () => {
    const inputs: InputCard[] = [
      { point: "R04", date: "2026-11-25" },
      { point: "R04", date: "2026-11-25", re: true, reinspectDraft: true },
    ];
    const merged = mergeListAndInputCards(listed("2026-11-25", "R"), inputs, "2026-11-25");
    expect(view(merged)).toEqual(["R01✓", "R02✓", "R03✓", "R04재✓", "R042026-11-25"]);
    expect(merged.at(-1)).toBe(inputs[1]);
  });
});

describe("앱 기록 카드는 리스트에 있어도 그대로(누르기·길게 누르기 기능)", () => {
  it("리스트 S05 S06 S08 중 앱 기록이 있는 S05·S06 은 앱 카드, S08 만 리스트 카드. 드래프트는 숨김", () => {
    const inputs: InputCard[] = [
      { point: "S05", date: "2026-12-02", live: true },
      { point: "S06", date: "2026-12-02", live: true },
      { point: "S08", date: "2026-12-02" },
    ];
    const merged = mergeListAndInputCards(listed("2026-12-02", "S"), inputs, "2026-12-02");
    expect(view(merged)).toEqual(["S052026-12-02", "S062026-12-02", "S08✓"]);
    expect(merged[0]).toBe(inputs[0]);
  });
});

