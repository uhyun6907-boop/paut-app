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
    expect(row(files, r1 + 1)).toMatchObject({ B: row(files, r1).B, C: "평일", F: "200A", G: "4", P: "조우현", J: "" });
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

describe("실제 12/1: 합정 조우현 12~17시, 아전 조우현·이연행 19:30~05:00 — 바로 아래가 12/2 줄", () => {
  it("빈 줄이 없으면 그날 줄 아래에 한 줄을 끼워 아전을 따로 쓴다. 12/2 줄은 한 칸 내려가고 그대로", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const d1 = applyIljiDay(files, { date: "2026-12-01", column: "드림 합정주공", groups: [{ diameter: "350A", count: 8 }], insp1: "조우현", insp2: "", timeStart: "12:00", timeEnd: "17:00" });
    applyIljiDay(files, { date: "2026-12-01", column: "아전 군포", groups: [{ diameter: "750A", count: 16 }], insp1: "조우현", insp2: "", timeStart: "12:00", timeEnd: "17:00" });
    const d2 = applyIljiDay(files, { date: "2026-12-02", column: "지성 마전", groups: [{ diameter: "200A", count: 18 }], insp1: "이연행", insp2: "", timeStart: "09:00", timeEnd: "18:00" });
    expect(d2).toBe(d1 + 1);
    const inserted: { at: number; count: number }[] = [];
    applyIljiDay(files, { date: "2026-12-01", column: "아전 군포", groups: [{ diameter: "750A", count: 16 }], insp1: "조우현", insp2: "이연행", timeStart: "19:30", timeEnd: "05:00" }, inserted);
    expect(inserted).toEqual([{ at: d1 + 1, count: 1 }]);
    expect(row(files, d1)).toMatchObject({ J: "350A", K: "8", P: "조우현", Q: "" });
    expect(row(files, d1 + 1)).toMatchObject({ B: row(files, d1).B, C: "평일", J: "", P: "조우현", Q: "이연행" });
    const { cells } = readSheet(files, findIljiSheet(files));
    expect(cellText(cells, "L", d1)).toBe("");
    expect(cellText(cells, "L", d1 + 1)).toBe("750A");
    expect(cellText(cells, "M", d1 + 1)).toBe("16");
    // 12/2 는 한 줄 아래로
    expect(cellText(cells, "F", d1 + 2)).toBe("200A");
    expect(readIljiDay(files, "2026-12-02", "지성 마전")).toEqual([{ diameter: "200A", count: 18 }]);
    expect(readIljiDay(files, "2026-12-01", "아전 군포")).toEqual([{ diameter: "750A", count: 16 }]);
    // 다시 보내도 줄이 또 늘지 않는다
    const again: { at: number; count: number }[] = [];
    applyIljiDay(files, { date: "2026-12-01", column: "아전 군포", groups: [{ diameter: "750A", count: 16 }], insp1: "조우현", insp2: "이연행", timeStart: "19:30", timeEnd: "05:00" }, again);
    expect(again).toEqual([]);
  });
});

describe("동기화(가짜 OneDrive): 12/1 아전을 조우현·이연행으로 다시 보내면 OneDrive 작업일지에도 줄을 끼운다", () => {
  it("엑셀에 행 넣기 요청 뒤 값만 쓰고, 12/2 줄은 한 칸 아래로 그대로", async () => {
    const { realDrive, graphConfig, meta, rec, ILJI_ID } = await import("../test/realBooks");
    const { GraphClient, graphRetry } = await import("../sync/graph");
    const { syncGraph } = await import("./engine");
    const { PASS } = await import("../domain/types");
    graphRetry.baseMs = 0;
    graphRetry.maxWaitMs = 0;
    const d = realDrive();
    const client = new GraphClient({ fetchImpl: d.fetch, sleep: async () => undefined, getToken: async () => d.validToken });
    const hj = [rec("S01", PASS, { date: "2026-12-01", line: "HJ-M-006-350A" })];
    const aj = ["S01", "S02"].map((p) => rec(p, PASS, { site: "아전 군포 PA", sheetName: "아전 군포 PA", line: "GP-003-750A", diameter: "750A", date: "2026-12-01", steps: { list: { status: "done" }, statement: { status: "done" } } }));
    const mj = [rec("S01", PASS, { site: "지성 마전 PA", sheetName: "지성 마전 PA", line: "MJDH-D-D-P-58-003-200A", diameter: "200A", date: "2026-12-02", steps: { list: { status: "done" }, statement: { status: "done" } } })];
    const all = [...hj, ...aj, ...mj];
    const me = { dayType: "평일" as const, insp1: "조우현", insp2: "", timeStart: "12:00", timeEnd: "17:00" };
    // 예전 판: 12/1 은 한 줄(조우현), 12/2 는 그 아래
    await syncGraph({ client, jobs: all, all, config: graphConfig(), meta: meta({ dayStaff: { "2026-12-01": me, "2026-12-02": { ...me, insp1: "이연행", timeStart: "09:00", timeEnd: "18:00" } } }), sleep: async () => undefined });
    const files = d.files(ILJI_ID);
    const { cells: c0 } = readSheet(files, findIljiSheet(files));
    const { isoToExcelSerial } = await import("../domain/dates");
    const r1 = [...c0.values()].find((c) => c.col === "B" && c.v === String(isoToExcelSerial("2026-12-01")))!.row;
    expect(cellText(c0, "J", r1)).toBe("350A");
    // 아전 12/1 을 조우현·이연행 19:30~05:00 로 고쳐 다시 보냄
    for (const r of aj) r.steps = { list: { status: "done" }, statement: { status: "done" } };
    const m2 = meta({
      dayStaff: { "2026-12-01": me },
      siteStaff: { "2026-12-01|아전 군포 PA": { ...me, insp2: "이연행", timeStart: "19:30", timeEnd: "05:00" } },
    });
    d.log.length = 0;
    await syncGraph({ client, jobs: aj, all, config: graphConfig(), meta: m2, sleep: async () => undefined });
    expect(d.log.some((e) => e.method === "POST" && e.path.includes("/insert"))).toBe(true);
    const { cells } = readSheet(files, findIljiSheet(files));
    expect(cellText(cells, "J", r1)).toBe("350A");
    expect(cellText(cells, "L", r1)).toBe("");
    expect(cellText(cells, "P", r1)).toBe("조우현");
    expect(cellText(cells, "L", r1 + 1)).toBe("750A");
    expect(cellText(cells, "M", r1 + 1)).toBe("2");
    expect(cellText(cells, "P", r1 + 1)).toBe("조우현");
    expect(cellText(cells, "Q", r1 + 1)).toBe("이연행");
    expect(readIljiDay(files, "2026-12-02", "지성 마전")).toEqual([{ diameter: "200A", count: 1 }]);
  });
});

describe("저장을 따로 하면 다른 줄(사람이 같아도)", () => {
  it("합정·마전을 따로 저장 → 두 줄(둘 다 날짜·구분 있음), 같이 저장 → 한 줄", () => {
    const files = unzipXlsx(fixture("real-worklog.xlsx"));
    const me = { insp1: "조우현", insp2: "", timeStart: "09:00", timeEnd: "12:00" };
    const r1 = applyIljiDay(files, { date: "2026-12-03", column: "드림 합정주공", groups: [{ diameter: "350A", count: 4 }], ...me, together: [] });
    applyIljiDay(files, { date: "2026-12-03", column: "지성 마전", groups: [{ diameter: "200A", count: 2 }], ...me, timeStart: "13:00", timeEnd: "18:00", together: [] });
    expect(row(files, r1)).toMatchObject({ J: "350A", F: "", S: expect.anything() });
    expect(row(files, r1 + 1)).toMatchObject({ B: row(files, r1).B, F: "200A", J: "", P: "조우현" });
    // 합정을 다시 저장(같은 저장 묶음) → 그 줄 그대로
    applyIljiDay(files, { date: "2026-12-03", column: "드림 합정주공", groups: [{ diameter: "350A", count: 5 }], ...me, together: [] });
    expect(row(files, r1)).toMatchObject({ J: "350A", K: "5", F: "" });
    expect(row(files, r1 + 2).F + row(files, r1 + 2).J).toBe("");

    const f2 = unzipXlsx(fixture("real-worklog.xlsx"));
    const q = applyIljiDay(f2, { date: "2026-12-03", column: "드림 합정주공", groups: [{ diameter: "350A", count: 4 }], ...me, together: ["지성 마전"] });
    applyIljiDay(f2, { date: "2026-12-03", column: "지성 마전", groups: [{ diameter: "200A", count: 2 }], ...me, together: ["드림 합정주공"] });
    expect(row(f2, q)).toMatchObject({ J: "350A", F: "200A" });
  });
});
