/**
 * 세션(앱 상태) 수준 동기화: 파일별 실패 표시, '다시 시도', IndexedDB 에 남은 대기열로 재시작 후 이어 보내기, 오프라인.
 * Graph 는 가짜 드라이브(src/test/fakeGraph.ts)이고 실제 OneDrive 는 부르지 않는다.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { InspectionRecord, SyncReport } from "../domain/types";
import { FAIL, PASS } from "../domain/types";
import { parseListWorkbook } from "../excel/listBook";
import { readSheet } from "../excel/ooxml";
import type { FakeDrive } from "../test/fakeGraph";
import { LIST_GM_ID, LIST_GM_NAME, LIST_ID, fixture, graphConfig, meta, realDrive, realGmRecords, realListRecords, rec } from "../test/realBooks";
import { workbookSheets } from "../excel/ooxml";
import { headerStatus, loginBannerModel, settingsAuthModel, syncPanelModel } from "./syncStatus";

const mem = new Map<string, unknown>();
const bag = new Map<string, string>();
let drive: FakeDrive;

vi.mock("./db", () => ({
  kvGet: async (key: string) => (mem.has(key) ? structuredClone(mem.get(key)) : undefined),
  kvSet: async (key: string, value: unknown) => {
    mem.set(key, structuredClone(value));
  },
  kvDel: async (key: string) => {
    mem.delete(key);
  },
}));

const tokenCalls: { forceRefresh?: boolean; interactive?: boolean }[] = [];
/** 가짜 로그인 상태: "ok" 면 토큰을 주고, "lost" 면 LoginRequiredError. */
const auth = vi.hoisted(() => ({
  mode: "ok" as "ok" | "lost" | "lostAfter" | "timeout" | "timeoutAfter" | "expired" | "network",
  /** true 면 캐시(force 아님)는 옛 토큰을 준다(드라이브는 이미 새 토큰만 받음). */
  stale: false,
  /** true 면 force 로 받아도 옛 토큰(실제로 로그인이 끊겨 Graph 가 계속 401). */
  forceBroken: false,
  /** lostAfter: 이 횟수만큼 토큰을 준 뒤 로그인이 끊긴다. */
  okCalls: 0,
  account: "tester" as string | null,
  fromRedirect: false,
  logins: [] as { switchAccount?: boolean }[],
}));
vi.mock("../sync/msal", () => {
  const LOGIN_NEEDED_TEXT = "Microsoft 로그인 필요 — 화면 위 '로그인'을 누르면 대기 중인 기록을 바로 보냅니다.";
  class LoginRequiredError extends Error {
    constructor(message = LOGIN_NEEDED_TEXT) {
      super(message);
      this.name = "LoginRequiredError";
    }
  }
  return {
    LOGIN_NEEDED_TEXT,
    LoginRequiredError,
    accessToken: async (_clientId: string, options: { forceRefresh?: boolean; interactive?: boolean } = {}) => {
      tokenCalls.push(options);
      // 실제 msal.ts 처럼 전역 인증 상태를 바꾼다(같은 모듈 레지스트리의 authState).
      const st = await import("../sync/authState");
      if (auth.mode === "expired") {
        // 계정은 캐시에 있으나 acquireTokenSilent → InteractionRequiredAuthError
        st.markExpired();
        throw new st.AuthExpiredError();
      }
      if (auth.mode === "network") throw Object.assign(new Error("network_error: Network request failed"), { name: "BrowserAuthError", errorCode: "network_error" });
      if (auth.mode === "lost") throw new LoginRequiredError();
      if (auth.mode === "lostAfter") {
        if (auth.okCalls <= 0) throw new LoginRequiredError();
        auth.okCalls -= 1;
      }
      if (auth.mode === "timeout" || (auth.mode === "timeoutAfter" && auth.okCalls-- <= 0)) {
        const { TimeoutError, TOKEN_TIMEOUT_TEXT } = await import("../sync/timeout");
        throw new TimeoutError(TOKEN_TIMEOUT_TEXT);
      }
      if (auth.forceBroken || (auth.stale && !options.forceRefresh)) return "stale-token";
      st.markAuthOk();
      return drive.validToken;
    },
    completeRedirect: async () => ({ account: auth.account ? { username: auth.account } : null, fromRedirect: auth.fromRedirect }),
    currentAccount: () => auth.account,
    resolveClientId: (id: string) => id || "test-client",
    loginRedirect: async (_clientId: string, options: { switchAccount?: boolean } = {}) => {
      auth.logins.push(options);
    },
    logoutRedirect: async () => undefined,
  };
});

vi.stubGlobal("localStorage", {
  getItem: (key: string) => bag.get(key) ?? null,
  setItem: (key: string, value: string) => void bag.set(key, String(value)),
  removeItem: (key: string) => void bag.delete(key),
});
const BOT_URL = "https://paut-api.test";
const botPosts: { auth: string | null; entries: ({ id: string; point: string; deleted: boolean } & Record<string, unknown>)[] }[] = [];
vi.stubGlobal("fetch", (input: RequestInfo | URL, init?: RequestInit) => {
  if (String(input).startsWith(BOT_URL)) {
    expect(String(input)).toBe(`${BOT_URL}/api/entries`);
    expect(init?.method).toBe("POST");
    botPosts.push({ auth: new Headers(init?.headers).get("authorization"), entries: JSON.parse(String(init?.body)).entries });
    return Promise.resolve(new Response(JSON.stringify({ ok: true })));
  }
  return drive.fetch(input, init);
});

let online = true;
vi.stubGlobal("navigator", {
  get onLine() {
    return online;
  },
  vibrate: () => true,
});
vi.stubGlobal("window", { setTimeout, clearTimeout });

type Session = typeof import("./session");

/** 앱을 새로 켠다: 모듈을 다시 읽고(메모리 상태 초기화), IndexedDB(mem)는 그대로. */
async function startApp(tune?: (s: Session, graph: typeof import("../sync/graph")) => void): Promise<Session> {
  vi.resetModules();
  const graph = await import("../sync/graph");
  graph.graphRetry.baseMs = 0;
  graph.graphRetry.maxWaitMs = 0;
  const s = await import("./session");
  tune?.(s, graph);
  await s.initSession();
  await s.syncIdle();
  return s;
}

function seed(records: InspectionRecord[], partialMeta = {}): void {
  mem.set("config", graphConfig());
  mem.set("meta", meta(partialMeta));
  mem.set("records", records);
  mem.set("book:list", fixture("real-list.xlsx"));
  mem.set("book:ilji", fixture("real-worklog.xlsx"));
  mem.set("book:statement", fixture("real-statement.xlsx"));
}

function listIds(): string[] {
  return parseListWorkbook(drive.files(LIST_ID)).flatMap((s) => s.records).filter((r) => r.src === "user").map((r) => r.id);
}

/** 화면 위 상태 줄(App.tsx 와 같은 계산). */
function head(s: Session) {
  const st = s.getState();
  return headerStatus({ mode: st.config.syncMode, online: st.online, syncing: st.syncing, loginNeeded: st.loginNeeded, account: st.account, queue: s.syncQueue(st.records), auth: st.auth });
}

function model(s: Session) {
  const st = s.getState();
  return syncPanelModel(st.records, st.syncReport, { online: st.online, syncing: st.syncing, mode: st.config.syncMode, loginNeeded: st.loginNeeded });
}

beforeEach(() => {
  mem.clear();
  bag.clear();
  tokenCalls.length = 0;
  botPosts.length = 0;
  online = true;
  auth.mode = "ok";
  auth.stale = false;
  auth.forceBroken = false;
  auth.okCalls = 0;
  auth.account = "tester";
  auth.fromRedirect = false;
  auth.logins.length = 0;
  drive = realDrive();
});

afterEach(() => {
  drive.clearFaults();
  vi.useRealTimers();
});

function onDay(y: number, m: number, d: number): void {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date(y, m - 1, d, 10));
}

describe("앱 동기화 흐름", () => {

  it("오프라인이면 봇에 넘기지 않고 대기로 둔다(실패 아님, 요청 없음). 연결되면 넘겨 저장됨이 된다", async () => {
    online = false;
    const s28 = rec("S28", PASS);
    seed([...realListRecords(), s28]);
    const s = await startApp();
    expect(s.getState().records.find((r) => r.id === s28.id)?.sync).toBe("pending");
    const view = model(s);
    expect(view.title).toMatch(/^오프라인 · 1건 대기/);
    expect(view.tone).toBe("wait");
    expect(drive.log).toHaveLength(0);

    online = true;
    const back = await startApp();
    expect(back.getState().records.find((r) => r.id === s28.id)?.sync).toBe("saved");
    expect(model(back).visible).toBe(false);
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });
});

describe("Microsoft 로그인이 끊겼을 때", () => {
  const banner = (s: Session) => {
    const st = s.getState();
    return loginBannerModel({ mode: st.config.syncMode, loginNeeded: st.loginNeeded, waiting: s.pendingCount(st.records), online: st.online });
  };

  it("로그인이 없어도 저장한 기록은 저장됨(봇 몫)이고 실패·대기 배너가 아니다. 로그인하고 돌아와도 엑셀에 쓰지 않는다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    auth.mode = "lost";
    const s = await startApp();
    const st = s.getState();
    expect(st.records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["saved", "saved"]);
    expect(st.records.some((r) => r.sync === "error")).toBe(false);
    expect(drive.requests(() => true)).toHaveLength(0);
    expect(s.pendingCount(st.records)).toBe(0);
    expect(model(s).visible).toBe(false);

    // 배너를 누르면 계정 선택 화면 없이 redirect 로그인
    await s.signIn();
    expect(auth.logins).toEqual([{}]);

    // Microsoft 에서 돌아옴(redirect) → 계정 복원 + 대기열 자동 전송
    auth.mode = "ok";
    auth.fromRedirect = true;
    const back = await startApp();
    const after = back.getState();
    expect(after.loginNeeded).toBe(false);
    expect(after.account).toBe("tester");
    expect(after.records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["saved", "saved"]);
    expect(listIds()).not.toEqual(expect.arrayContaining(today.map((r) => r.id)));
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
    expect(banner(back).visible).toBe(false);
    expect(head(back)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
  });

  it("'다른 계정'만 계정 선택 화면을 띄운다", async () => {
    seed(realListRecords());
    const s = await startApp();
    await s.signIn({ switchAccount: true });
    await s.signIn();
    expect(auth.logins).toEqual([{ switchAccount: true }, {}]);
  });

  it("데모 모드에서는 배너가 뜨지 않는다", () => {
    expect(loginBannerModel({ mode: "demo", loginNeeded: true, waiting: 3, online: true }).visible).toBe(false);
    expect(loginBannerModel({ mode: "graph", loginNeeded: false, waiting: 3, online: true }).visible).toBe(false);
    expect(loginBannerModel({ mode: "graph", loginNeeded: true, waiting: 0, online: false }).detail).toContain("오프라인");
  });
});

describe("11/11 HJ-M-005-350A S28 이 리스트에 안 들어간 문제", () => {

  it("지난 날 '미저장'으로 남은 기록은 다시 켜도 넘기지 않고 미저장으로 남는다. 저장을 누르면 그때 저장됨(엑셀은 봇)", async () => {
    const s28 = rec("S28", PASS, { date: "2026-11-11", sync: "local" });
    seed([...realListRecords(), s28], { workDate: "2026-11-12" });
    const s = await startApp();
    expect(listIds()).not.toContain(s28.id);
    expect(s.getState().records.find((r) => r.id === s28.id)?.sync).toBe("local");
    expect(s.unsavedCount()).toBe(1);
    await s.commitDay();
    await s.syncIdle();
    expect(s.getState().records.find((r) => r.id === s28.id)?.sync).toBe("saved");
    expect(s.unsavedCount()).toBe(0);
    expect(listIds()).not.toContain(s28.id);
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("검사자·근무시간만 바꿔도 미저장 1: 저장 때 남긴 그날 값(dayStaff)과 비교하고, 다시 켜도 그대로이며 저장하면 0", async () => {
    onDay(2026, 11, 12);
    seed([...realListRecords(), rec("S28", PASS, { sync: "local" })]);
    let s = await startApp();
    await s.commitDay();
    await s.syncIdle();
    expect(s.unsavedCount()).toBe(0);
    await s.updateMeta({ insp2: "김정환" });
    expect(s.unsavedCount()).toBe(1);
    s = await startApp();
    expect(s.unsavedCount()).toBe(1);
    expect([...bag.keys()].filter((k) => k.startsWith("paut-unsaved"))).toEqual([]);
    await s.commitDay();
    await s.syncIdle();
    expect(s.unsavedCount()).toBe(0);
    expect(s.savedStaff(s.getState().meta, "2026-11-12")).toMatchObject({ insp2: "김정환" });
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("마지막 카드를 누르자마자 저장해도 그 카드가 저장(대기열)에 들어간다", async () => {
    onDay(2026, 11, 11);
    seed(realListRecords(), { workDate: "2026-11-11" });
    const s = await startApp();
    const tap = s.savePoint(PASS, "S28");
    const save = s.commitDay();
    await Promise.all([tap, save]);
    await s.syncIdle();
    const s28 = s.getState().records.find((r) => r.point === "S28" && r.date === "2026-11-11" && !r.deleted);
    expect(s28?.sync).toBe("saved");
    expect(listIds()).not.toContain(s28!.id);
  });
});


describe("네 번째 파일: PAUT NDT 리스트(군포, 마전).xlsx", () => {
  it("OneDrive 모드로 켜면 드라이브 루트의 군포·마전 리스트를 받아 현장을 넣고 항목 ID 를 기억한다. 대기 중인 군포 기록은 저장됨(봇 몫), 어느 리스트에도 쓰지 않는다", async () => {
    // 설정에 아직 listGm 칸이 없는 예전 설정. 군포 기록은 listBook 없이 시트 이름만 있다.
    const gp = rec("S07", PASS, { site: "지성 군포 PA", sheetName: "지성 군포 PA", line: "군포산본 이원화 750A-5", diameter: "750A" });
    seed([...realListRecords(), gp]);
    const pyXml = () => workbookSheets(drive.files(LIST_ID)).map((x) => readSheet(drive.files(LIST_ID), x.name).xml).join("\n");
    const pyBefore = pyXml();
    const s = await startApp();
    const st = s.getState();
    expect(st.config.files.listGm).toEqual({ id: LIST_GM_ID, name: LIST_GM_NAME });
    expect(mem.get("book:listGm")).toBeTruthy();
    const sites = new Set(st.records.map((r) => r.site));
    for (const site of ["지성 군포 PA", "아전 군포 PA", "지성 마전 PA", "드림 합정주공"]) expect(sites.has(site)).toBe(true);
    expect(st.config.mappings.find((m) => m.site === "지성 군포 PA")).toMatchObject({ iljiColumn: "지성 군포", statementPrefix: "지성군포", unitPrice: 75000 });
    expect(st.config.mappings.find((m) => m.site === "아전 군포 PA")).toMatchObject({ iljiColumn: "아전 군포", statementPrefix: "" });

    const mine = st.records.find((r) => r.id === gp.id)!;
    expect(mine.sync).toBe("saved");
    const gmIds = parseListWorkbook(drive.files(LIST_GM_ID), "listGm").flatMap((x) => x.records).filter((r) => r.src === "user").map((r) => r.id);
    expect(gmIds).not.toContain(gp.id);
    expect(listIds()).not.toContain(gp.id);
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
    expect(pyXml() === pyBefore).toBe(true);

    // 다시 켜도 또 받지 않는다(이미 사본·기록이 있음).
    const downloads = drive.requests((e) => e.item === LIST_GM_ID && e.path.endsWith("/content")).length;
    const again = await startApp();
    expect(drive.requests((e) => e.item === LIST_GM_ID && e.path.endsWith("/content")).length).toBe(downloads);
    expect(again.getState().records.filter((r) => r.site === "지성 군포 PA").length).toBeGreaterThan(100);
  });

  it("군포·마전 리스트를 받지 못해도(파일 없음) 저장은 그대로 저장됨, 받지 못한 이유는 그 파일 줄에만", async () => {
    drive.items.delete(LIST_GM_ID);
    const today = [rec("S28", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    const st = s.getState();
    expect(st.records.find((r) => r.id === today[0].id)?.sync).toBe("saved");
    expect(st.syncReport?.lists?.listGm?.status).toBe("error");
    expect(st.syncReport?.lists?.listGm?.message).toContain("검사리스트(군포·마전)");
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });
});

describe("로그인 만료(전역 인증 상태): 계정 이름이 보여도 토큰이 죽으면 '로그인 필요'", () => {
  const today = () => [rec("S28", PASS), rec("R28", PASS)];

  it("상태 줄 색: 보내는 중(노랑)·대기(주황)·로그인 필요(파랑, auth 만료면 계정이 있어도)·실패(빨강)·동기화됨(초록)", () => {
    const q = today().map((r) => ({ ...r, sync: "pending" as const }));
    const base = { mode: "graph" as const, online: true, syncing: false, loginNeeded: false, account: "tester" };
    expect(headerStatus({ ...base, syncing: true, queue: q }).tone).toBe("send");
    expect(headerStatus({ ...base, queue: q }).tone).toBe("wait");
    expect(headerStatus({ ...base, queue: q, auth: "expired" })).toEqual({ tone: "login", text: "로그인 필요 · 대기 2건" });
    expect(headerStatus({ ...base, queue: q, auth: "signedOut" }).tone).toBe("login");
    expect(headerStatus({ ...base, queue: [{ ...q[0], sync: "error", syncError: "작업일지: 잠겨 있습니다" }] }).tone).toBe("bad");
    expect(headerStatus({ ...base, queue: [], auth: "ok" })).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    expect(settingsAuthModel({ account: "a@b.c", auth: "unknown", loginNeeded: false }).showRelogin).toBe(true);
    expect(settingsAuthModel({ account: "a@b.c", auth: "ok", loginNeeded: false }).showRelogin).toBe(false);
    expect(settingsAuthModel({ account: null, auth: "signedOut", loginNeeded: true })).toMatchObject({ showLogin: true });
  });
});

describe("지성 마전 PA 003 S06·R06(엑셀 118·125행, 앱 ID 없음) — 저장된 기록 보호", () => {
  const SITE = "지성 마전 PA";
  const LINE = "MJDH-D-D-P-58-003-200A";
  const S06 = `xlsx:${SITE}:118`;
  const R06 = `xlsx:${SITE}:125`;

  function seedMajeon(): void {
    seed([...realListRecords(), ...realGmRecords()], { lastSite: SITE, activeLine: LINE, workDate: "2026-11-20" });
    mem.set("book:listGm", fixture("real-list-gunpo-majeon.xlsx"));
  }

  function gmRow(row: number): { E: string; F: string; G: string; P: string } {
    const { cells } = readSheet(drive.files(LIST_GM_ID), SITE);
    const v = (col: string) => cells.get(col + row)?.v ?? "";
    return { E: v("E"), F: v("F"), G: v("G"), P: v("P") };
  }

  const gmWrites = () => drive.requests((e) => e.item === LIST_GM_ID && e.method !== "GET");
  const visible = (s: Session, id: string) => s.getState().records.some((r) => r.id === id && !r.deleted);

  /** 저장 안 한 지움(예: 짝 S 를 회색으로 만들어 따라 지워진 R). 입력 탭 카드 탭으로는 더 생기지 않는다. */
  async function deleteUnsavedS06(s: Session): Promise<void> {
    await s.removeRecord(S06);
    await s.settled();
    expect(visible(s, S06)).toBe(false);
    expect(visible(s, R06)).toBe(false);
  }

  it("입력 탭에서 S06·R06 카드를 한 번·여러 번 누르거나 칠해도 바뀌지도 지워지지도 않는다(미저장 0, 엑셀 요청 없음)", async () => {
    seedMajeon();
    const before = [gmRow(118), gmRow(125)];
    const s = await startApp();
    const ui = await import("../ui/EntryView");
    const snap = () => [S06, R06].map((id) => JSON.stringify(s.getState().records.find((r) => r.id === id)));
    const saved = snap();
    for (const id of [S06, R06]) {
      await ui.applyTap(`rec:${id}`, 1);
      await ui.applyTap(`rec:${id}`, 3);
      await ui.applyPaint(`rec:${id}`, true);
      await ui.applyPaint(`rec:${id}`, false);
    }
    await s.settled();
    await s.syncIdle();
    expect(snap()).toEqual(saved);
    expect(s.unsavedCount()).toBe(0);
    expect(s.resettableCount(s.getState().records, s.getState().meta)).toBe(0);
    expect(gmWrites()).toHaveLength(0);
    expect([gmRow(118), gmRow(125)]).toEqual(before);
  });

  it("다른 현장으로 옮긴 뒤 초기화해도 S06·R06 이 엑셀 모습으로 돌아오고 엑셀에는 아무것도 보내지 않는다", async () => {
    seedMajeon();
    const before = [gmRow(118), gmRow(125)];
    const s = await startApp();
    await deleteUnsavedS06(s);
    await s.selectSite("드림 합정주공");

    await s.resetUnsaved();
    await s.settled();
    await s.syncIdle();

    for (const id of [S06, R06]) {
      expect(visible(s, id)).toBe(true);
      expect(s.getState().records.find((r) => r.id === id)).toMatchObject({ sync: "synced", result: PASS, date: "2026-06-10" });
    }
    expect(s.unsavedCount()).toBe(0);
    expect(gmWrites()).toHaveLength(0);
    expect([gmRow(118), gmRow(125)]).toEqual(before);

    const again = await startApp();
    expect(visible(again, S06) && visible(again, R06)).toBe(true);
    expect(gmWrites()).toHaveLength(0);
  });

  it("저장을 누르지 않았으면 앱을 다시 켜도 지움 표시를 엑셀로 보내지 않는다(118·125행 그대로, 미저장으로 남음)", async () => {
    seedMajeon();
    const before = [gmRow(118), gmRow(125)];
    const s = await startApp();
    await deleteUnsavedS06(s);

    const again = await startApp();
    expect(gmWrites()).toHaveLength(0);
    expect([gmRow(118), gmRow(125)]).toEqual(before);
    expect(again.unsavedCount()).toBe(2);
    expect(again.syncQueue(again.getState().records)).toHaveLength(0);
  });

  it("이미 배포된 판이 남긴 지움 표시(초기화용 원본 기억 없음)도 초기화하면 엑셀 사본에서 되살린다", async () => {
    seedMajeon();
    const records = mem.get("records") as InspectionRecord[];
    for (const r of records) if (r.id === S06 || r.id === R06) Object.assign(r, { deleted: true, sync: "local" });
    mem.set("records", records);
    bag.set("paut-unsaved-v1", JSON.stringify({ records: records.filter((r) => r.sync === "local"), draftCards: {}, stamps: {} }));
    const s = await startApp();
    expect(visible(s, S06) || visible(s, R06)).toBe(false);
    expect(gmWrites()).toHaveLength(0);
    expect(bag.has("paut-unsaved-v1")).toBe(false);
    expect((mem.get("records") as InspectionRecord[]).find((r) => r.id === S06)).toMatchObject({ deleted: true, sync: "local" });

    await s.resetUnsaved();
    await s.settled();
    await s.syncIdle();
    expect(visible(s, S06) && visible(s, R06)).toBe(true);
    expect(s.getState().records.find((r) => r.id === S06)).toMatchObject({ sync: "synced", excelRow: 118, point: "S06" });
    expect(gmWrites()).toHaveLength(0);
    const again = await startApp();
    expect(visible(again, S06) && visible(again, R06)).toBe(true);
    expect(gmWrites()).toHaveLength(0);
  });

  it("저장을 누르면 그때 지움을 봇에 넘긴다(저장됨). 엑셀 118·125행은 앱이 건드리지 않고, 리스트에서 그 줄이 빠질 때까지 카드는 숨긴 채 남는다", async () => {
    seedMajeon();
    const s = await startApp();
    await deleteUnsavedS06(s);
    await s.commitDay();
    await s.syncIdle();
    expect(gmRow(118).P).not.toBe("");
    expect(gmRow(125).P).not.toBe("");
    expect(gmWrites()).toHaveLength(0);
    expect(s.getState().records.find((r) => r.id === S06)).toMatchObject({ deleted: true, sync: "saved" });
    expect(visible(s, S06)).toBe(false);
  });
});

describe("앱은 엑셀에 쓰지 않는다: 저장은 이 기기 + 봇(paut-api)", () => {
  it("대기·실패·보내는 중·지움 대기 기록이 있는 채로 켜고 새로 저장해도 GET 이 아닌 Graph 요청은 0건, 실패·대기 상태가 남지 않고 봇에 넘긴다", async () => {
    bag.set("paut-api-url", BOT_URL);
    bag.set("paut-device-token", "device-1");
    const pending = rec("S28", PASS);
    const failed = rec("S29", FAIL, { sync: "error", syncError: "작업일지: 잠김", steps: { list: { status: "error", message: "잠김" } } });
    const sending = rec("S30", PASS, { sync: "syncing" });
    const listed = realListRecords();
    const gone = { ...listed.find((r) => r.src === "user")!, deleted: true, sync: "pending" as const, steps: undefined };
    const oldReport: SyncReport = { at: 1, files: { list: { status: "error", message: "검사리스트: 잠김" }, ilji: { status: "error", message: "작업일지: 잠김" }, statement: { status: "idle" } } };
    seed([...listed.filter((r) => r.id !== gone.id), gone, pending, failed, sending]);
    mem.set("syncReport", oldReport);
    onDay(2026, 11, 12);

    const s = await startApp();
    const mine = (id: string) => s.getState().records.find((r) => r.id === id);
    expect([pending, failed, sending, gone].map((r) => mine(r.id)?.sync)).toEqual(["saved", "saved", "saved", "saved"]);
    expect(mine(gone.id)?.deleted).toBe(true);
    expect(s.getState().records.filter((r) => ["pending", "error", "syncing"].includes(r.sync))).toEqual([]);
    expect(botPosts).toHaveLength(1);
    expect(botPosts[0].auth).toBe("Bearer device-1");
    expect(botPosts[0].entries.map((e) => [e.id, e.deleted]).sort()).toEqual([pending, failed, sending, gone].map((r) => [r.id, !!r.deleted]).sort());

    const s31Id = await s.savePoint(PASS, "S31");
    await s.commitDay();
    await s.syncIdle();
    const s31 = s.getState().records.find((r) => r.id === s31Id)!;
    expect(s31.sync).toBe("saved");
    expect(s.syncLabel(s31)).toBe("저장됨 · 엑셀은 봇이 입력");
    expect(s.getState().toast?.text).toContain("엑셀은 봇이 입력");
    expect(botPosts.at(-1)!.entries.map((e) => e.id)).toContain(s31.id);

    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
    expect(s.syncQueue(s.getState().records)).toEqual([]);
    expect(model(s).visible).toBe(false);
    expect(s.getState().syncReport?.files).toEqual({ list: { status: "idle" }, ilji: { status: "idle" }, statement: { status: "idle" } });
    expect(head(s)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    expect(s.getState().syncing).toBe(false);

    const again = await startApp();
    expect(again.getState().records.find((r) => r.id === s31.id)?.sync).toBe("saved");
    expect(botPosts).toHaveLength(2);
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("봇에 보내는 기록에 그날 그 현장의 검사자·근무시간이 실린다(현장 값 먼저, 없으면 그날 값, 없으면 빈 칸)", async () => {
    bag.set("paut-api-url", BOT_URL);
    bag.set("paut-device-token", "device-1");
    const here = rec("S28", PASS);
    const otherSite = rec("S29", PASS, { site: "다른 현장" });
    const noStaff = rec("S30", PASS, { date: "2026-11-10" });
    const dayValue = { dayType: "평일" as const, insp1: "조우현", insp2: "심명보", timeStart: "09:00", timeEnd: "15:30" };
    const siteValue = { dayType: "공휴일" as const, insp1: "이연행", insp2: "", timeStart: "07:30", timeEnd: "16:00", group: 7 };
    seed([...realListRecords(), here, otherSite, noStaff], { dayStaff: { "2026-11-12": dayValue }, siteStaff: { "2026-11-12|드림 합정주공": siteValue } });
    onDay(2026, 11, 12);

    await startApp();
    const sent = new Map(botPosts.flatMap((p) => p.entries).map((e) => [e.id, e]));
    expect(sent.get(here.id)).toMatchObject({ point: "S28", ...siteValue });
    expect(sent.get(otherSite.id)).toMatchObject({ point: "S29", ...dayValue });
    expect(sent.get(noStaff.id)).toMatchObject({ point: "S30", dayType: "", insp1: "", insp2: "", timeStart: "", timeEnd: "" });
  });

  it("리스트 탭에서 검사자·시간만 고쳐도 그날 기록을 새 값으로 봇에 다시 보내고, 기록 상태·리스트는 그대로", async () => {
    bag.set("paut-api-url", BOT_URL);
    bag.set("paut-device-token", "device-1");
    seed(realListRecords(), { workDate: "2026-11-12" });
    onDay(2026, 11, 12);
    const s = await startApp();
    const before = structuredClone(s.getState().records);
    const day = before.filter((r) => r.date === "2026-11-11" && r.site === "드림 합정주공" && !r.deleted && r.result !== "없음");
    expect(day.length).toBeGreaterThan(0);
    botPosts.length = 0;

    const staff = { insp1: "김정환", insp2: "", timeStart: "08:00", timeEnd: "17:00" };
    expect(await s.setDayStaff("2026-11-11", staff, day.map((r) => r.id))).toBe(day.length);
    await s.syncIdle();

    expect(botPosts).toHaveLength(1);
    expect(botPosts[0].entries.map((e) => e.id).sort()).toEqual(day.map((r) => r.id).sort());
    for (const e of botPosts[0].entries) expect(e).toMatchObject({ ...staff, deleted: false });
    const after = s.getState().records;
    expect(after.map((r) => [r.id, r.sync, r.date, r.point, r.result])).toEqual(before.map((r) => [r.id, r.sync, r.date, r.point, r.result]));
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("저장 버튼: 검사자·시간만 바꾼 저장도 리스트에 들어간 그날 기록을 새 값으로 다시 보낸다(상태는 synced 그대로)", async () => {
    bag.set("paut-api-url", BOT_URL);
    bag.set("paut-device-token", "device-1");
    const done = { status: "done" as const, at: 1 };
    const listed = realListRecords().map((r) => (r.src === "user" ? { ...r, steps: { list: done, ilji: done, statement: done } } : r));
    const oldStaff = { dayType: "평일" as const, insp1: "조우현", insp2: "심명보", timeStart: "09:00", timeEnd: "15:30" };
    seed(listed, { workDate: "2026-11-11", ...oldStaff, dayStaff: { "2026-11-11": oldStaff }, siteStaff: { "2026-11-11|드림 합정주공": { ...oldStaff, group: 1 } } });
    onDay(2026, 11, 11);
    const s = await startApp();
    const appRows = s.getState().records.filter((r) => r.src === "user" && r.date === "2026-11-11" && !r.deleted && r.result !== "없음");
    expect(appRows.length).toBeGreaterThan(0);
    botPosts.length = 0;

    await s.updateMeta({ insp1: "이연행", timeEnd: "18:00" });
    await s.commitDay();
    await s.syncIdle();

    const sent = new Map(botPosts.flatMap((p) => p.entries).map((e) => [e.id, e]));
    for (const r of appRows) {
      expect(sent.get(r.id)).toMatchObject({ insp1: "이연행", insp2: "심명보", timeStart: "09:00", timeEnd: "18:00", dayType: "평일", group: 1 });
      expect(s.getState().records.find((x) => x.id === r.id)?.sync).toBe("synced");
    }
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("봇 주소·기기 열쇠가 없으면 봇에 보내지 않고 조용히 저장됨", async () => {
    seed([...realListRecords(), rec("S28", PASS)]);
    const s = await startApp();
    expect(s.getState().records.find((r) => r.point === "S28" && r.src === "user" && r.date === "2026-11-12")?.sync).toBe("saved");
    expect(botPosts).toEqual([]);
    expect(model(s).visible).toBe(false);
  });
});

describe("엑셀이 기준: 리스트 탭이 엑셀을 새로 읽으면 Y(앱 ID)가 같은 저장된 카드를 엑셀 값으로 맞춘다", () => {
  const SITE = "드림 합정주공";
  const S22 = "62980e41-3f0b-436e-9a5d-0be156928211";
  const S23 = "6007fb64-0d7b-4cd8-833f-99e63acfee9f";
  const S24 = "dd03d681-4ee7-4f9b-adc5-dbbe2b599554";
  const S25 = "55788c21-188f-4c59-9b65-e3216659d9ee";

  async function openTab3(s: Session, site = SITE): Promise<import("../excel/liveList").LiveTable> {
    const ui = await import("../ui/ListScreen");
    const res = await ui.readLiveList(site);
    if (!res.ok) throw new Error(res.message);
    await s.settled();
    await s.syncIdle();
    return res.table;
  }

  async function pcEdit(sheet: string, cells: Record<string, string | number>): Promise<void> {
    const graph = await import("../sync/graph");
    const c = new graph.GraphClient({ getToken: async () => drive.validToken, fetchImpl: drive.fetch, sleep: async () => undefined });
    const sheetId = (await c.worksheetsOf(LIST_ID)).find((w) => w.name.trim() === sheet.trim())!.id;
    for (const [address, value] of Object.entries(cells)) await drive.humanEdit(LIST_ID, sheetId, address, [[value]]);
  }

  const card = (s: Session, id: string) => s.getState().records.find((r) => r.id === id)!;
  const writesSince = (n: number) => drive.log.slice(n).filter((e) => e.method !== "GET" && !/\/(create|close)Session$/.test(e.path));

  it("PC 엑셀에서 합부·날짜·비고를 고치면 리스트 탭을 연 뒤 카드도 그 값. 엑셀로 다시 보내지 않고 미저장 0, 초기화해도 그대로", async () => {
    seed(realListRecords());
    const s = await startApp();
    expect(card(s, S22)).toMatchObject({ result: PASS, date: "2026-11-11", note: "" });
    await pcEdit(SITE, { P433: "불합격", E433: "2026-11-09", S433: "PC 메모" });
    const logAt = drive.log.length;

    await openTab3(s);

    await s.settled();
    await s.syncIdle();
    expect(card(s, S22)).toMatchObject({ result: FAIL, date: "2026-11-09", note: "PC 메모", sync: "synced" });
    expect(card(s, S22).lastSaved).toBeUndefined();
    // 리스트가 정답: 앱은 엑셀에 다시 쓰지 않는다.
    expect(writesSince(logAt)).toEqual([]);
    expect(s.unsavedCount()).toBe(0);
    expect(s.syncQueue(s.getState().records)).toEqual([]);
    expect(s.resettableCount(s.getState().records, s.getState().meta)).toBe(0);

    await s.resetUnsaved();
    expect(card(s, S22)).toMatchObject({ result: FAIL, date: "2026-11-09", note: "PC 메모" });

    const again = await startApp();
    expect(card(again, S22)).toMatchObject({ result: FAIL, date: "2026-11-09", note: "PC 메모", sync: "synced" });
    expect(writesSince(logAt).filter((e) => e.item === LIST_ID)).toEqual([]);
  });

  it("저장 안 한 카드는 Y 가 같아도 그대로. 저장됨(봇 몫) 카드는 리스트 줄의 날짜·라인·포인트·합부가 같으면 리스트 값이 이긴다", async () => {
    const records = realListRecords();
    const local = records.find((r) => r.id === S22)!;
    const { lastSaved: _, ...saved } = structuredClone(local);
    Object.assign(local, { sync: "local", result: FAIL, lastSaved: saved });
    Object.assign(records.find((r) => r.id === S23)!, { sync: "pending", note: "앱에서 고침" });
    seed(records);
    await pcEdit(SITE, { P433: "합격", S433: "PC 메모", S434: "PC 메모" });
    const s = await startApp();
    expect(card(s, S23).sync).toBe("saved");
    const before = JSON.stringify(card(s, S22));

    await openTab3(s);

    expect(JSON.stringify(card(s, S22))).toEqual(before);
    expect(card(s, S22)).toMatchObject({ sync: "local", result: FAIL, note: "" });
    expect(card(s, S23)).toMatchObject({ sync: "synced", note: "PC 메모" });
    expect(card(s, S23).movedFrom).toBeUndefined();
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("리스트가 정답: Y 를 지운 줄은 엑셀 줄로 앱에 들어오고 원래 카드는 지움. 같은 Y 가 두 줄이면 그 카드는 그대로", async () => {
    seed(realListRecords());
    const s = await startApp();
    const s24 = JSON.stringify(card(s, S24));
    await pcEdit(SITE, { Y433: "", P433: "불합격", Y434: S24, P434: "불합격", P435: "불합격" });

    await openTab3(s);

    // 지운 카드는 엑셀에 다 반영되면 이 기기에서도 치운다.
    const gone = (id: string) => card(s, id)?.deleted ?? true;
    expect(gone(S22)).toBe(true);
    expect(gone(S23)).toBe(true);
    expect(JSON.stringify(card(s, S24))).toBe(s24);
    const row433 = s.getState().records.find((r) => r.excelRow === 433 && !r.deleted && r.sheetName.trim() === SITE.trim())!;
    expect(row433).toMatchObject({ src: "xlsx", result: FAIL });
  });

  it("앱을 켤 때 모든 현장 리스트를 읽어 앱 기록을 엑셀과 똑같이 맞춘다(엑셀에는 쓰지 않음)", async () => {
    seed(realListRecords());
    const s = await startApp();
    await pcEdit(SITE, { P433: "불합격", F434: "", G434: "" });
    const logAt = drive.log.length;
    const c = await s.mirrorAllLists();
    await s.settled();
    expect(c.changed).toBeGreaterThanOrEqual(1);
    expect(c.removed).toBeGreaterThanOrEqual(1);
    expect(card(s, S22)).toMatchObject({ result: FAIL });
    expect(card(s, S23)?.deleted ?? true).toBe(true);
    expect(writesSince(logAt)).toEqual([]);
    // 다시 해도 바뀌지 않는다
    expect(await s.mirrorAllLists()).toEqual({ added: 0, changed: 0, removed: 0 });
  });

  it("리스트에 맞춘 뒤 그 시트의 예전 경고(라인 없는 옛 판 경고 포함)는 다시 세어 맞으면 지우고, 엑셀 안의 중복만 남긴다", async () => {
    seed(realListRecords());
    const s = await startApp();
    const date = card(s, S22).date;
    const sheet = SITE.trim();
    const report = s.getState().syncReport ?? { at: 1, files: { list: { status: "idle" }, ilji: { status: "idle" }, statement: { status: "idle" } } };
    s.getState().syncReport = { ...report, listChecks: [{ key: `${sheet}|${date}`, text: "옛 경고" }, { key: `다른 시트|${date}`, text: "다른 시트 경고" }] } as never;
    await s.mirrorAllLists();
    await s.settled();
    const texts = (s.getState().syncReport?.listChecks ?? []).map((c) => c.text);
    expect(texts).not.toContain("옛 경고");
    expect(texts).toContain("다른 시트 경고");
  });

  it("기록 다 지우고 리스트에서 새로 받기: 앱 기록은 두 리스트 그대로, 저장 안 한 입력은 남기고, 엑셀에는 쓰지 않는다", async () => {
    const junk = rec("S99", PASS, { date: "2026-11-11", sync: "synced", steps: { list: { status: "done", at: 1 } } });
    const unsaved = rec("S98", PASS, { date: "2026-11-12", sync: "local" });
    seed([...realListRecords(), junk, unsaved]);
    const s = await startApp();
    const logAt = drive.log.length;
    const n = await s.resetFromLists();
    expect(n).toBeGreaterThan(100);
    const recs = s.getState().records;
    expect(recs.find((r) => r.id === junk.id)).toBeUndefined();
    expect(recs.find((r) => r.id === unsaved.id)?.sync).toBe("local");
    expect(recs.filter((r) => r.sheetName.trim() === SITE.trim()).length).toBeGreaterThan(10);
    expect(new Set(recs.map((r) => r.id)).size).toBe(recs.length);
    expect(writesSince(logAt)).toEqual([]);
    await s.syncIdle();
    expect(writesSince(logAt)).toEqual([]);
  });

  it("앱에서 뺀 현장(지성 브레인)은 Y 가 같아도 건드리지 않는다", async () => {
    seed(realListRecords());
    const s = await startApp();
    const id = "xlsx: 지성 브레인:6";
    const before = JSON.stringify(card(s, id));
    await pcEdit(" 지성 브레인", { Y6: id, P6: "불합격" });

    await openTab3(s, "지성 브레인");

    expect(JSON.stringify(card(s, id))).toBe(before);
  });

  it("순번·Y 만 남기고 지운 행은 앱에서도 지운다(리스트가 정답). 빈 칸은 카드 값을 지우지 않는다", async () => {
    seed(realListRecords());
    const s = await startApp();
    const cleared = Object.fromEntries("BCDEFGHIJKLMNOPQRSTUVWX".split("").map((col) => [`${col}436`, ""]));
    const before = JSON.stringify(card(s, S25));
    await pcEdit(SITE, { ...cleared, Q433: "", P433: "불합격" });
    const s22Before = card(s, S22);

    await openTab3(s);

    void before;
    expect(card(s, S25)?.deleted ?? true).toBe(true);
    expect(card(s, S22)).toMatchObject({ date: s22Before.date, line: s22Before.line, point: s22Before.point, result: FAIL });
  });

  it("저장됨(봇 몫) 카드는 리스트에 아직 없어도 리스트 맞추기가 지우지 않는다. 봇이 그 줄을 넣으면 리스트 줄이 카드가 되고 겹치지 않는다. 지운 카드는 그 줄이 빠질 때까지 되살아나지 않는다", async () => {
    const records = realListRecords();
    const sheetRecs = records.filter((r) => r.sheetName.trim() === SITE);
    const removedRow = sheetRecs.find((r) => r.src === "xlsx" && r.result === PASS)!;
    seed(records);
    let s = await startApp();
    const s41Id = await s.savePoint(PASS, "S41");
    await s.removeRecord(removedRow.id, true);
    await s.commitDay();
    await s.syncIdle();
    const s41 = s.getState().records.find((r) => r.id === s41Id)!;
    expect(s41.sync).toBe("saved");
    expect(s.getState().records.find((r) => r.id === removedRow.id)).toMatchObject({ deleted: true, sync: "saved" });

    s = await startApp();
    await openTab3(s);
    await s.mirrorAllLists();
    expect(card(s, s41.id)).toMatchObject({ sync: "saved", point: "S41" });
    expect(card(s, removedRow.id)).toMatchObject({ deleted: true, sync: "saved" });
    const visibleS41 = () => s.getState().records.filter((r) => !r.deleted && r.sheetName.trim() === SITE && r.date === s41.date && r.line === s41.line && r.point === "S41");
    expect(visibleS41()).toHaveLength(1);

    const last = Math.max(...sheetRecs.map((r) => r.excelRow ?? 0)) + 1;
    const serial = Math.round((Date.parse(s41.date) - Date.UTC(1899, 11, 30)) / 86400000);
    await pcEdit(SITE, { [`E${last}`]: serial, [`F${last}`]: s41.line, [`G${last}`]: "S41", [`P${last}`]: "합격", [`F${removedRow.excelRow}`]: "", [`G${removedRow.excelRow}`]: "" });
    await openTab3(s);
    expect(s.getState().records.find((r) => r.id === s41.id)).toBeUndefined();
    expect(visibleS41()).toHaveLength(1);
    expect(visibleS41()[0]).toMatchObject({ sync: "synced", excelRow: last, result: PASS });
    expect(s.getState().records.find((r) => r.id === removedRow.id)).toBeUndefined();
    expect(drive.requests((e) => e.method !== "GET")).toEqual([]);
  });

  it("엑셀과 카드가 같으면 상태도 IndexedDB 도 바꾸지 않는다", async () => {
    seed(realListRecords());
    const s = await startApp();
    const records = s.getState().records;
    const stored = mem.get("records");

    await openTab3(s);

    expect(s.getState().records).toBe(records);
    expect(mem.get("records")).toBe(stored);
  });
});
