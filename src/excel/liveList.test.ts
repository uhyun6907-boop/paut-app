/**
 * 세 번째 탭(리스트): 현장 시트를 가짜 OneDrive(Graph)에서 바로 읽고, 칸 하나만 PATCH(If-Match)로 쓴다.
 * 시트를 만들지 않고, 행을 넣지 않고, '앱'을 붙이지 않는다. 실제 OneDrive 는 부르지 않는다.
 */
import { readFileSync } from "node:fs";
import { beforeEach, describe, expect, it, vi } from "vitest";

const mem = new Map<string, unknown>();
const bag = new Map<string, string>();
vi.mock("../store/db", () => ({
  kvGet: async (key: string) => (mem.has(key) ? structuredClone(mem.get(key)) : undefined),
  kvSet: async (key: string, value: unknown) => void mem.set(key, structuredClone(value)),
  kvDel: async (key: string) => void mem.delete(key),
}));
vi.stubGlobal("localStorage", {
  getItem: (k: string) => bag.get(k) ?? null,
  setItem: (k: string, v: string) => void bag.set(k, String(v)),
  removeItem: (k: string) => void bag.delete(k),
});

import { GraphClient, graphRetry } from "../sync/graph";
import type { FakeDrive } from "../test/fakeGraph";
import { LIST_GM_ID, LIST_ID, graphConfig, realDrive, realGmRecords, realListRecords } from "../test/realBooks";
import { cellText, normalizeResult, liveTarget, loadLiveList, recordPatch, type LiveTable } from "./liveList";
import { workbookSheets } from "./ooxml";
import { getState, liveListClient } from "../store/session";
import { LIST_LOGIN_TEXT, LIST_TIMEOUT_TEXT, listErrorText, readLiveList } from "../ui/ListScreen";
import { AuthExpiredError, getAuthState, inflightCount, markExpired, resetAuthForTests } from "../sync/authState";
import { LoginRequiredError } from "../sync/msal";
import { FAIL, PASS } from "../domain/types";

let drive: FakeDrive;
const client = () => new GraphClient({ getToken: async () => drive.validToken, fetchImpl: drive.fetch, sleep: async () => undefined });
const writes = () => drive.log.filter((e) => e.method !== "GET");

beforeEach(() => {
  mem.clear();
  bag.clear();
  graphRetry.baseMs = 0;
  drive = realDrive();
});

async function loadOk(site: string, records = realListRecords()): Promise<LiveTable> {
  const res = await loadLiveList(client(), graphConfig(), site, records);
  if (!res.ok) throw new Error(res.message);
  return res.table;
}

describe("리스트 탭 · OneDrive 검사리스트 바로 보기·고치기", () => {
  it("현장 시트를 가짜 Graph 에서 읽어 표로 만든다(평택 리스트·군포·마전 리스트)", async () => {
    const recs = realListRecords();
    const app = recs.find((r) => r.src === "user")!;
    const table = await loadOk(app.site, recs);
    expect(table.itemId).toBe(LIST_ID);
    expect(table.sheetName.trim()).toBe(app.sheetName.trim());
    const row = table.rows.find((r) => r.row === app.excelRow)!;
    expect(cellText(row.cells.find((c) => c.col === "F")!)).toBe(app.line);
    expect(cellText(row.cells.find((c) => c.col === "E")!)).toBe(app.date);
    expect(table.header.find((h) => h.col === "F")?.title).toMatch(/line/i);
    expect(writes()).toEqual([]); // 읽기만

    const gm = realGmRecords();
    const gmTable = await loadOk(gm[0].site, gm);
    expect(gmTable.itemId).toBe(LIST_GM_ID);
    expect(liveTarget(gm[0].site, gm).book).toBe("listGm");
    expect(gmTable.rows.length).toBeGreaterThan(0);
  });

  it("시트가 없으면 안내만 하고 시트를 만들지 않는다. 파일을 못 찾아도 만들지 않는다", async () => {
    const before = workbookSheets(drive.files(LIST_ID)).length;
    const res = await loadLiveList(client(), graphConfig(), "없는 현장 XYZ", []);
    expect(res.ok).toBe(false);
    if (!res.ok) expect(res.message).toContain("시트가 없습니다");
    expect(workbookSheets(drive.files(LIST_ID)).length).toBe(before);
    expect(writes()).toEqual([]);

    drive.items.delete(LIST_ID);
    const gone = await loadLiveList(client(), graphConfig(), "드림 합정주공", realListRecords());
    expect(gone.ok).toBe(false);
    if (!gone.ok) expect(gone.message).toContain("「평택에너지(택지,브레인,합정주공) NDT 리스트.xlsx」 파일을 찾지 못했어요");
    expect(writes()).toEqual([]);
  });

  it("평택 리스트가 다시 올라가 ID 가 404 면 하위 폴더까지 정확한 이름으로 찾아 새 ID 로 읽는다", async () => {
    drive.reupload(LIST_ID, "LIST-REUPLOADED", "검사리스트");
    const recs = realListRecords();
    const table = await loadOk(recs.find((r) => r.src === "user")!.site, recs);
    expect(table.itemId).toBe("LIST-REUPLOADED");
    expect(table.fileName).toBe("평택에너지(택지,브레인,합정주공) NDT 리스트.xlsx");
    expect(table.rows.length).toBeGreaterThan(0);
  });

  it("OneDrive 로그인 전이면 Graph 를 부르지 않고 한국어 안내", () => {
    const { client: c, reason } = liveListClient();
    expect(c).toBeNull();
    expect(reason).toMatch(/로그인|OneDrive/);
  });

  it("탭은 입력·일지·리스트·명세서·참고(5번, 스케줄표), 작업일지 미리보기는 설정에서 그대로 열 수 있다", () => {
    const app = readFileSync(new URL("../ui/App.tsx", import.meta.url), "utf8");
    const tabbar = app.slice(app.indexOf('<nav className="tabbar">'), app.indexOf("</nav>"));
    const labels = [...tabbar.matchAll(/<\/span>([^<]+)<\/button>/g)].map((m) => m[1]);
    expect(labels).toEqual(["입력", "일지", "리스트", "명세서", "참고", "저장"]);
    expect(app).toContain('{tab === "log" && <ExcelScreen part="log" />}');
    expect(app).toMatch(/onClick=\{\(\) => setTab\("log"\)\}>작업일지 미리보기<\/button>/);
  });
});

describe("리스트 탭 · 엑셀 시트 행 순서 · 1번 탭 카드 즉시 반영", () => {
  it("OneDrive 시트에서 순번(A)을 3,1,2 로 바꿔 두어도 표는 시트 행 순서 그대로. 읽기만 하고 순번은 다시 쓰지 않는다", async () => {
    const recs = realListRecords();
    const app = recs.find((r) => r.src === "user")!;
    const first = await loadOk(app.site, recs);
    const phys = first.rows.map((r) => r.row).slice(0, 3);
    for (const [i, n] of [3, 1, 2].entries()) await drive.humanEdit(LIST_ID, first.sheetId, `A${phys[i]}`, [[n]]);
    drive.log.length = 0;
    const table = await loadOk(app.site, recs);
    expect(writes()).toEqual([]);
    expect(table.rows.slice(0, 3).map((r) => r.cells[0].value)).toEqual([3, 1, 2]);
    const rows = table.rows.map((r) => r.row);
    expect(rows).toEqual([...rows].sort((a, b) => a - b));
  });

  it("P 글자를 합격/불합격으로 맞춘다", () => {
    expect(normalizeResult(" 합 ")).toBe(PASS);
    expect(normalizeResult("pass")).toBe(PASS);
    expect(normalizeResult("불합격")).toBe(FAIL);
    expect(normalizeResult("X")).toBe(FAIL);
    expect(recordPatch("P", "불")).toEqual({ result: FAIL });
    expect(recordPatch("E", "")).toBeNull();
  });
});

describe("리스트 탭 · 실제 크기 시트(서식 65536행)와 실패 안내", () => {
  const SITE = "드림 합정주공";
  const useGraphState = () => {
    Object.assign(getState(), { config: graphConfig(), records: realListRecords(), loginNeeded: false });
  };

  it("실제 합정주공 시트는 서식이 A1:AE65536 이라 usedRange 전체(값+수식)는 실패한다 — 값 범위만 확인하고 A–Y 를 나눠 읽어 시트 행 순서로 보인다", async () => {
    // 예전 방식(usedRange 전체)은 가짜 Graph 에서도 실제처럼 실패한다(실제: 시간 초과/504 → 화면이 비거나 '읽는 중…').
    const recs = realListRecords();
    const c = client();
    const sheets = await c.worksheetsOf(LIST_ID);
    const sheet = sheets.find((x) => x.name.trim() === SITE)!;
    await expect(c.usedRange(LIST_ID, sheet.id)).rejects.toMatchObject({ status: 504 });
    drive.log.length = 0;

    useGraphState();
    const res = await readLiveList(SITE, { client: client() });
    expect(res.ok).toBe(true);
    if (!res.ok) return;
    const table = res.table;
    expect(table.sheetName.trim()).toBe(SITE);
    // 실제 기록(E–G 날짜·라인·포인트)이 끝나는 행까지만 읽는다. A열 순번만 미리 채워 둔 아래쪽 빈 행(…1298)은 읽지 않는다.
    expect(table.rows.length).toBeGreaterThan(400);
    const siteRecs = recs.filter((r) => r.sheetName.trim() === SITE && r.excelRow);
    expect(siteRecs.length).toBeGreaterThan(400);
    for (const r of siteRecs) expect(table.rows.some((row) => row.row === r.excelRow)).toBe(true);
    const last = Math.max(...table.rows.map((r) => r.row));
    expect(last).toBe(Math.max(...siteRecs.map((r) => r.excelRow!)));
    expect(drive.log.some((e) => /A\d+:Y1[0-9]{3}'/.test(e.path))).toBe(false); // 1000행 아래 묶음은 묻지 않음
    const app = recs.find((r) => r.src === "user" && r.site === SITE)!;
    expect(table.rows.some((r) => r.row === app.excelRow)).toBe(true);
    const rowNos = table.rows.map((r) => r.row);
    expect(rowNos).toEqual([...rowNos].sort((a, b) => a - b));
    expect(table.header.find((h) => h.col === "F")?.title).toMatch(/line/i);
    // 수식 칸(L)은 수식으로 알아본다.
    expect(table.rows.some((r) => r.cells.find((x) => x.col === "L")?.formula)).toBe(true);
    // 큰 범위 요청 없음, 쓰기 없음, 65536 행까지 읽지 않음.
    expect(drive.log.every((e) => e.status !== 504)).toBe(true);
    expect(drive.log.some((e) => /usedRange\(valuesOnly=true\)/.test(e.path))).toBe(true);
    expect(drive.log.some((e) => /65536/.test(e.path))).toBe(false);
    expect(writes()).toEqual([]);
  });

  it("읽기 실패는 빈 화면이 아니라 한국어 이유: Graph 오류(실제 이유)·시간 초과·로그인 필요·시트 없음", async () => {
    useGraphState();
    drive.fail((m, p) => m === "GET" && p.includes("/range("), 423, Infinity);
    const locked = await readLiveList(SITE, { client: client() });
    expect(locked.ok).toBe(false);
    if (!locked.ok) expect(locked.message).toMatch(/^검사리스트를 읽지 못했습니다 — .*잠겨/);
    drive.clearFaults();

    drive.hangs.push((m, p) => m === "GET" && p.includes("/range("));
    const slow = await readLiveList(SITE, { client: client(), timeoutMs: 30 });
    expect(slow).toEqual({ ok: false, message: LIST_TIMEOUT_TEXT });
    drive.clearFaults();

    expect(listErrorText(new LoginRequiredError())).toMatch(/로그인 필요/);
    const gone = await readLiveList("없는 현장 XYZ", { client: client() });
    expect(gone.ok).toBe(false);
    if (!gone.ok) expect(gone.message).toMatch(/시트가 없습니다/);
    expect(writes()).toEqual([]);
  });

  it("동기화가 '로그인 필요'를 켜 둔 채여도(401·시간 초과 뒤) 리스트 탭은 막지 않고 읽어 본다", () => {
    Object.assign(getState(), { config: graphConfig(), loginNeeded: true, account: null });
    const { client: c, reason } = liveListClient();
    expect(c).not.toBeNull();
    expect(reason).toBe("");
    Object.assign(getState(), { config: { ...graphConfig(), syncMode: "demo" } });
    expect(liveListClient().client).toBeNull();
  });

  it("로그인 만료: 새 토큰으로도 401 이면 '읽는 중…'에 남지 않고 한국어 '로그인 필요'(다시 로그인 버튼 문구), 전역 만료", async () => {
    resetAuthForTests();
    useGraphState();
    drive.fail((m) => m === "GET", 401, Infinity);
    const res = await readLiveList(SITE, { client: client(), timeoutMs: 5_000 });
    expect(res).toEqual({ ok: false, message: LIST_LOGIN_TEXT });
    expect(getAuthState()).toBe("expired");
    expect(inflightCount()).toBe(0);
    expect(listErrorText(new AuthExpiredError())).toBe(LIST_LOGIN_TEXT);
    resetAuthForTests();
  });

  it("읽는 도중 다른 곳에서 만료(markExpired)되면 멈춘 요청이 실제로 끊기고 바로 로그인 안내", async () => {
    resetAuthForTests();
    useGraphState();
    drive.hangs.push((m, p) => m === "GET" && p.includes("/range("));
    const pending = readLiveList(SITE, { client: client(), timeoutMs: 60_000 });
    for (let i = 0; i < 50 && inflightCount() === 0; i++) await new Promise((r) => setTimeout(r, 5));
    expect(inflightCount()).toBeGreaterThan(0);
    const t0 = Date.now();
    markExpired();
    const res = await pending;
    expect(Date.now() - t0).toBeLessThan(1000);
    expect(res).toEqual({ ok: false, message: LIST_LOGIN_TEXT });
    expect(inflightCount()).toBe(0);
    resetAuthForTests();
  });
});
