/** 같은 날 다른 사람이 다른 현장을 따로 저장: 작업일지에 그 사람 줄(검사자·근무시간)을 따로 쓴다(실제 488·489행처럼). */
import { describe, expect, it } from "vitest";
import { applyIljiDay, findIljiSheet, readIljiDay } from "./iljiBook";
import { cellText, readSheet, unzipXlsx } from "./ooxml";
import { fixture } from "../test/realBooks";

const row = (files: ReturnType<typeof unzipXlsx>, r: number) => {
  const { cells } = readSheet(files, findIljiSheet(files));
  return Object.fromEntries([..."ABCFGJKPQST"].map((c) => [c, cellText(cells, c, r)]));
};

describe("작업일지: 같은 날 다른 조", () => {
  it("합정(이연행) 저장 뒤 마전(조우현) 저장 → 마전은 아래 줄에 조우현으로, 합정 줄의 이연행은 그대로", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const r1 = applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "이연행", insp2: "", timeStart: "08:00", timeEnd: "17:00" });
    const r2 = applyIljiDay(files, { date: "2026-12-01", column: "지성 마전", groups: [{ diameter: "200A", count: 4 }], insp1: "조우현", insp2: "", timeStart: "19:30", timeEnd: "23:00" });
    expect(r2).toBe(r1);
    expect(row(files, r1)).toMatchObject({ J: "350A", K: "6", P: "이연행", F: "", G: "" });
    expect(row(files, r1 + 1)).toMatchObject({ A: "", B: "", F: "200A", G: "4", P: "조우현", J: "" });
    expect(readIljiDay(files, "2026-12-01", "지성 마전")).toEqual([{ diameter: "200A", count: 4 }]);
    expect(readIljiDay(files, "2026-12-01", "드림 합정주공")).toEqual([{ diameter: "350A", count: 6 }]);
    // 마전을 다시 보내도(개수 바뀜) 줄이 늘지 않고 조우현 줄만 고친다. 합정을 다시 보내도 이연행 줄 그대로.
    applyIljiDay(files, { date: "2026-12-01", column: "지성 마전", groups: [{ diameter: "200A", count: 5 }], insp1: "조우현", insp2: "", timeStart: "19:30", timeEnd: "23:00" });
    applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 7 }], insp1: "이연행", insp2: "", timeStart: "08:00", timeEnd: "17:00" });
    expect(row(files, r1)).toMatchObject({ J: "350A", K: "7", P: "이연행", F: "" });
    expect(row(files, r1 + 1)).toMatchObject({ F: "200A", G: "5", P: "조우현", J: "" });
    expect(row(files, r1 + 2).F + row(files, r1 + 2).J).toBe("");
  });

  it("같은 사람이 두 현장을 저장하면 예전처럼 한 줄에 같이", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const r1 = applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "조우현", insp2: "" });
    applyIljiDay(files, { date: "2026-12-01", column: "지성 마전", groups: [{ diameter: "200A", count: 4 }], insp1: "조우현", insp2: "" });
    expect(row(files, r1)).toMatchObject({ J: "350A", K: "6", F: "200A", G: "4", P: "조우현" });
    expect(row(files, r1 + 1).F + row(files, r1 + 1).P).toBe("");
  });

  it("옛 판이 합정을 내 이름으로 덮어쓴 줄: 합정을 이연행으로 다시 보내면 그 줄 검사자가 이연행으로 돌아온다", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const r1 = applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "조우현", insp2: "" });
    applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "이연행", insp2: "" });
    expect(row(files, r1)).toMatchObject({ J: "350A", K: "6", P: "이연행" });
  });
});

describe("실제 12/2: 마전 이연행, 합정 조우현", () => {
  it("합정이 이연행 줄에 잘못 들어가 있어도, 합정을 조우현으로 다시 보내면 조우현 줄로 옮기고 이연행 줄의 합정은 비운다", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const r1 = applyIljiDay(files, { date: "2026-12-02", column: "지성 마전", groups: [], insp1: "조우현", insp2: "", timeStart: "10:30", timeEnd: "18:30" });
    expect(r1).toBe(-1);
    // 지금 실제 모습 만들기: 532 조우현(빈 줄), 533 이연행 마전+합정
    const p = applyIljiDay(files, { date: "2026-12-02", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "조우현", insp2: "", timeStart: "10:30", timeEnd: "18:30" });
    applyIljiDay(files, { date: "2026-12-02", column: "지성 마전", groups: [{ diameter: "200A", count: 18 }], insp1: "이연행", insp2: "", timeStart: "09:00", timeEnd: "18:00" });
    applyIljiDay(files, { date: "2026-12-02", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "이연행", insp2: "", timeStart: "09:00", timeEnd: "18:00" });
    expect(row(files, p)).toMatchObject({ J: "", P: "조우현" });
    expect(row(files, p + 1)).toMatchObject({ F: "200A", J: "350A", P: "이연행" });
    // 검사자를 모르고 보내면(예전 판 저장) 지금 줄에 그대로 — 옮기지 않는다
    applyIljiDay(files, { date: "2026-12-02", column: "지성 마전", groups: [{ diameter: "200A", count: 18 }] });
    expect(row(files, p + 1)).toMatchObject({ F: "200A", G: "18", P: "이연행" });
    // 고치기: 합정을 조우현으로
    applyIljiDay(files, { date: "2026-12-02", column: "드림 합정주공", groups: [{ diameter: "350A", count: 6 }], insp1: "조우현", insp2: "", timeStart: "10:30", timeEnd: "18:30" });
    expect(row(files, p)).toMatchObject({ J: "350A", K: "6", P: "조우현", S: expect.anything() });
    expect(row(files, p + 1)).toMatchObject({ F: "200A", G: "18", J: "", P: "이연행" });
  });
});
