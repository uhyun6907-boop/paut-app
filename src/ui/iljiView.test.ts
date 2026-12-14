/**
 * 두 번째 탭 「일지」: OneDrive 작업일지(PAUT FIELD)를 달별로 엑셀처럼 보고, 「수정」 중 칸 하나만 고친다.
 * 가짜 OneDrive(Graph)와 실제 작업일지 사본만 쓴다.
 */
import { beforeEach, describe, expect, it, vi } from "vitest";

const mem = new Map<string, unknown>();
vi.mock("../store/db", () => ({
  kvGet: async (key: string) => (mem.has(key) ? structuredClone(mem.get(key)) : undefined),
  kvSet: async (key: string, value: unknown) => void mem.set(key, structuredClone(value)),
  kvDel: async (key: string) => void mem.delete(key),
}));
vi.stubGlobal("localStorage", { getItem: () => null, setItem: () => undefined, removeItem: () => undefined });

import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { GraphClient, graphRetry } from "../sync/graph";
import type { FakeDrive } from "../test/fakeGraph";
import { graphConfig, meta, realDrive } from "../test/realBooks";
import { loadIlji, type IljiCell, type IljiTable } from "../excel/liveIlji";
import { getState } from "../store/session";
import { IljiGrid, IljiScreen, defaultMonth } from "./IljiScreen";
import { TabBar } from "./App";
import { RefScreen } from "./RefScreen";

let drive: FakeDrive;
const client = () => new GraphClient({ getToken: async () => drive.validToken, fetchImpl: drive.fetch, sleep: async () => undefined });
const writes = () => drive.log.filter((e) => e.method === "PATCH");

async function load(): Promise<IljiTable> {
  const res = await loadIlji(client(), getState().config);
  if (!res.ok) throw new Error(res.message);
  return res.table;
}

const cellAt = (table: IljiTable, address: string): IljiCell => table.rows.flatMap((r) => r.cells).find((c) => c.address === address)!;

function render(table: IljiTable, month: string): string {
  return renderToStaticMarkup(createElement(IljiGrid, { table, month }));
}

beforeEach(() => {
  mem.clear();
  graphRetry.baseMs = 0;
  drive = realDrive();
  Object.assign(getState(), { config: graphConfig(), meta: meta({ workDate: "2026-11-12", dayStaff: {} }) });
});

describe("일지 탭 · 작업일지 보기", () => {
  it("시트 행 순서 그대로, 4·5행 머리글(병합 그대로)과 엑셀 행 번호. 쓰기 없음", async () => {
    const table = await load();
    expect(table.cols.join("")).toBe("ABCDEFGHIJKLMNOPQRSTU");
    expect(table.months.at(-1)).toBe("2026-11");
    const html = render(table, "2026-11");
    for (const title of ["순번", "일자", "구분", "지성 마전", "드림 합정주공", "그 외", "관경", "개소", "검사자", "근무시간", "비고"]) expect(html).toContain(`>${title}</th>`);
    expect(html).toMatch(/<th scope="col" class="xg-h c-P" rowSpan="2" colSpan="3">검사자<\/th>/);
    const rowNumbers = [...html.matchAll(/<th scope="row" class="xg-rn">(\d+)<\/th>/g)].map((m) => Number(m[1]));
    expect(rowNumbers).toEqual([519, 520, 521]);
    expect(html).toContain(">26.11.03</td>");
    expect(html).toContain(">13:00</td>");
    expect(writes()).toEqual([]);
  });

  it("달 고르기: 작업 날짜의 달이 처음, 고른 달의 행만(시트 순서), 병합된 날은 한 칸으로", async () => {
    const table = await load();
    expect(defaultMonth(table, "2026-11-12")).toBe("2026-11");
    expect(defaultMonth(table, "2026-06-17")).toBe("2026-06");
    expect(defaultMonth(table, "2030-01-01")).toBe("2026-11");
    const html = render(table, "2026-09");
    const rowNumbers = [...html.matchAll(/<th scope="row" class="xg-rn">(\d+)<\/th>/g)].map((m) => Number(m[1]));
    expect(rowNumbers).toEqual(Array.from({ length: 12 }, (_, i) => 497 + i));
    expect(html).toMatch(/<td class="c-B k-date" rowSpan="2" colSpan="1">26.09.05<\/td>/);
    expect(html).toMatch(/<tr class="cont"><th scope="row" class="xg-rn">500<\/th><td class="c-D/);
    expect(html).not.toContain(">26.11.03</td>");
  });
});

describe("일지 탭 · 읽기 전용(엑셀은 봇이 입력)", () => {
  it("고칠 버튼이 없다. 제외 현장(지성 브레인연계·'그 외'의 드림화양) 칸은 회색, 제외 현장만 있는 행은 행 전체가 회색", async () => {
    const table = await load();
    const html = render(table, "2026-11");
    expect(html).not.toContain("<button");
    expect(["D519", "E519", "N509", "O509"].map((a) => cellAt(table, a).lock)).toEqual(["excluded", "excluded", "excluded", "excluded"]);
    expect(cellAt(table, "P519").lock).toBe(null);
    expect(table.rows.find((r) => r.row === 521)!.cells.filter((c) => c.col !== "A").every((c) => c.lock === "excluded")).toBe(true);
    expect(html).toMatch(/<td class="c-D [^"]*\bex\b/);
    expect(writes()).toEqual([]);
  });
});

describe("5번 탭 · 참고", () => {
  it("참고(관경·스캔·스케줄표)는 5번째 탭이고 일지 탭에는 없다", () => {
    const bar = renderToStaticMarkup(createElement(TabBar, { tab: "ref", onTab: () => undefined }));
    expect([...bar.matchAll(/<button/g)]).toHaveLength(6);
    expect(bar).toMatch(/<button[^>]*class="on"[^>]*><span>⌗<\/span>참고<\/button><button/);
    const ref = renderToStaticMarkup(createElement(RefScreen));
    expect(ref).toContain("외경/스캔");
    expect(ref).toContain("이중보온관");
    const ilji = renderToStaticMarkup(createElement(IljiScreen));
    expect(ilji).toContain("OneDrive 에서 작업일지를 읽는 중…");
    expect(ilji).not.toContain("외경/스캔");
    expect(ilji).not.toContain(">참고</button>");
  });
});

describe("입력 탭 날짜별 기록 · 일지·리스트 탭 수정 연동", () => {
  it("일지 탭·리스트 탭에서 맞춘 그날 검사자·시간(dayStaff)이 기기의 작업일지 사본보다 먼저 보인다", async () => {
    const { mergeDayStaff } = await import("./DayHistory");
    const copy = { "2026-11-24": { dayType: "평일", workers: ["조우현", "심명보"], timeStart: "09:00", timeEnd: "18:00" } };
    const merged = mergeDayStaff(copy, {
      "2026-11-24": { dayType: "평일", insp1: "조우현", insp2: "", timeStart: "14:00", timeEnd: "18:30" },
      "2026-11-25": { dayType: "평일", insp1: "김정환", insp2: "", timeStart: "08:00", timeEnd: "12:00" },
    });
    expect(merged["2026-11-24"]).toEqual({ dayType: "평일", workers: ["조우현"], timeStart: "14:00", timeEnd: "18:30" });
    expect(merged["2026-11-25"].workers).toEqual(["김정환"]);
    expect(copy["2026-11-24"].workers).toEqual(["조우현", "심명보"]);
  });
});

describe("일지 탭을 열면 날짜별 기록의 근무자·시간이 엑셀 값으로 맞춰진다", () => {
  it("엑셀(PC 에서 고친 것 포함) 날짜 행의 검사자·시간을 그날 값으로. 보내는 중인 기록이 있는 날은 앱 값을 둔다", async () => {
    const { adoptIljiDays } = await import("../store/session");
    const { rowStaff } = await import("../excel/liveIlji");
    const table = await load();
    Object.assign(getState(), {
      meta: meta({ workDate: "2026-11-12", dayStaff: { "2026-11-03": { dayType: "평일", insp1: "옛값", insp2: "", timeStart: "09:00", timeEnd: "18:00" } } }),
      records: [],
    });
    const rows = table.rows.filter((r) => r.date).map((r) => ({ date: r.date, ...rowStaff(table, r) }));
    expect(await adoptIljiDays(rows)).toBeGreaterThan(0);
    expect(getState().meta.dayStaff?.["2026-11-03"]).toEqual({ dayType: "평일", insp1: "조우현", insp2: "김정환", timeStart: "13:00", timeEnd: "17:30" });
    // 다시 해도 바뀌는 것 없음
    expect(await adoptIljiDays(rows)).toBe(0);
  });
});
