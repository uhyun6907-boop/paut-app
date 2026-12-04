/**
 * 세션(앱 상태) 수준 동기화: 파일별 실패 표시, '다시 시도', IndexedDB 에 남은 대기열로 재시작 후 이어 보내기, 오프라인.
 * Graph 는 가짜 드라이브(src/test/fakeGraph.ts)이고 실제 OneDrive 는 부르지 않는다.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { InspectionRecord, SyncReport } from "../domain/types";
import { FAIL, PASS } from "../domain/types";
import { parseListWorkbook } from "../excel/listBook";
import { readPautRows, readStatement } from "../excel/statementBook";
import { readSheet, setCell, setXml } from "../excel/ooxml";
import type { FakeDrive } from "../test/fakeGraph";
import { ILJI_ID, LIST_GM_ID, LIST_GM_NAME, LIST_ID, STMT_ID, fixture, graphConfig, meta, realDrive, realGmRecords, realListRecords, rec } from "../test/realBooks";
import { userCreatesMonthSheet } from "../test/userSheet";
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
vi.stubGlobal("fetch", (input: RequestInfo | URL, init?: RequestInit) => drive.fetch(input, init));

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

function iljiDayRow(iso: string): { J: string; K: string; P: string; Q: string } | null {
  const { cells } = readSheet(drive.files(ILJI_ID), " PAUT FIELD");
  const serial = String(Math.round((Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000));
  const rows = [...cells.values()].filter((c) => c.col === "B" && c.v === serial).map((c) => c.row);
  if (rows.length !== 1) return rows.length ? ({ J: "dup", K: String(rows.length), P: "", Q: "" }) : null;
  const v = (col: string) => cells.get(col + rows[0])?.v ?? "";
  return { J: v("J"), K: v("K"), P: v("P"), Q: v("Q") };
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
  it("리스트만 성공하고 작업일지가 잠겨 실패하면 화면에 '작업일지 · 실패'와 이유가 보이고, 다시 시도하면 중복 없이 끝난다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today], {
      dayStaff: { "2026-11-12": { dayType: "평일", insp1: "조우현", insp2: "심명보", timeStart: "09:00", timeEnd: "15:30" } },
    });
    drive.fail((m, p) => m === "PATCH" && p.includes(ILJI_ID), 423, Infinity);

    const s = await startApp();
    const st = s.getState();
    const mine = st.records.filter((r) => today.some((t) => t.id === r.id));
    expect(mine.map((r) => r.sync)).toEqual(["error", "error", "error"]);
    for (const r of mine) {
      expect(r.steps?.list?.status).toBe("done");
      expect(r.steps?.ilji?.status).toBe("error");
      expect(r.steps?.statement?.status).toBe("done");
      expect(r.syncError).toMatch(/^작업일지: PC 엑셀/);
    }
    // 11/11 앱 기록(이미 리스트에만 있음)도 작업일지 실패로 대기열에 남는다.
    const nov11 = st.records.filter((r) => r.src === "user" && r.date === "2026-11-11");
    expect(nov11).toHaveLength(7);
    expect(nov11.every((r) => r.sync === "error" && r.steps?.ilji?.status === "error")).toBe(true);
    expect(st.syncReport?.files.ilji.status).toBe("error");
    expect(st.syncReport?.files.list.status).toBe("ok");
    expect(st.toast?.text).toContain("작업일지");

    const view = model(s);
    expect(view.visible).toBe(true);
    expect(view.tone).toBe("bad");
    expect(view.title).toContain("엑셀 반영 실패");
    expect(view.lines.find((l) => l.file === "ilji")?.text).toMatch(/^작업일지 · 실패 — PC 엑셀 등에서 파일을 쓰는 중이라 잠겨 있습니다.*\(10건\)$/);
    expect(view.lines.find((l) => l.file === "list")?.state).toBe("ok");
    expect(view.canRetry).toBe(true);
    expect(s.syncLabel(mine[0])).toBe("작업일지 실패");

    // IndexedDB 에 파일별 상태가 남는다.
    const saved = mem.get("records") as InspectionRecord[];
    expect(saved.find((r) => r.id === today[0].id)?.steps?.ilji?.status).toBe("error");
    expect((mem.get("syncReport") as SyncReport).files.ilji.status).toBe("error");

    // 다시 시도
    drive.clearFaults();
    const listPatches = drive.requests((e) => e.item === LIST_ID && e.method === "PATCH").length;
    s.retrySync();
    await s.syncIdle();
    const after = s.getState();
    expect(after.records.filter((r) => r.sync === "error")).toHaveLength(0);
    expect(after.records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["synced", "synced", "synced"]);
    expect(drive.requests((e) => e.item === LIST_ID && e.method === "PATCH").length).toBe(listPatches);
    expect(listIds()).toHaveLength(10);
    expect(new Set(listIds()).size).toBe(10);
    expect(iljiDayRow("2026-11-12")).toEqual({ J: "350A", K: "3", P: "조우현", Q: "심명보" });
    expect(iljiDayRow("2026-11-11")).toMatchObject({ J: "350A", K: "7", P: "조우현" });
    expect(model(s).visible).toBe(false);
    // 동기화는 화면을 넘기는 로그인(interactive)을 쓰지 않는다.
    expect(tokenCalls.length).toBeGreaterThan(3);
    expect(tokenCalls.every((c) => c.interactive === false)).toBe(true);
  });

  it("실패한 채로 앱을 껐다 켜도(보내는 중 꺼짐 포함) 대기열이 남아 이어 보내고 11/11 7개소를 채운다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    drive.fail((_m, p) => p.includes(STMT_ID), 503, Infinity);
    drive.fail((_m, p) => p.includes(ILJI_ID), 503, Infinity);
    const first = await startApp();
    expect(first.getState().records.filter((r) => r.sync === "error")).toHaveLength(9);
    expect(listIds()).toHaveLength(9);

    // 보내는 중 꺼진 기록 하나
    const saved = mem.get("records") as InspectionRecord[];
    saved.find((r) => r.id === today[1].id)!.sync = "syncing";
    mem.set("records", saved);

    drive.clearFaults();
    const s = await startApp();
    const st = s.getState();
    expect(st.records.filter((r) => r.sync !== "synced" && r.result !== "없음")).toHaveLength(0);
    expect(listIds()).toHaveLength(9);
    expect(iljiDayRow("2026-11-11")).toMatchObject({ J: "350A", K: "7" });
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    const nov = readStatement(drive.files(STMT_ID), "드림합정26.11").paut;
    expect(nov.map((p) => [p.date, p.count])).toEqual([
      ["2026-11-11", 7],
      ["2026-11-12", 2],
    ]);
    expect(st.syncReport?.files.ilji.status).toBe("ok");

    // 한 번 더 켜도 아무것도 늘지 않는다.
    const again = await startApp();
    expect(again.getState().records.filter((r) => r.sync === "error")).toHaveLength(0);
    expect(iljiDayRow("2026-11-11")).toMatchObject({ K: "7" });
    expect(readStatement(drive.files(STMT_ID), "드림합정26.11").paut).toHaveLength(2);
    expect(listIds()).toHaveLength(9);
  });

  it("오프라인이면 조용히 넘기지 않는다: 대기 건수와 '연결되면 자동으로' 안내, 요청은 보내지 않는다", async () => {
    online = false;
    seed([...realListRecords(), rec("S28", PASS)]);
    const s = await startApp();
    const st = s.getState();
    expect(st.records.find((r) => r.point === "S28" && r.date === "2026-11-12")?.sync).toBe("pending");
    expect(st.syncReport?.offline).toBe(true);
    expect(st.toast?.text).toContain("오프라인");
    const view = model(s);
    expect(view.visible).toBe(true);
    expect(view.title).toMatch(/^오프라인 · 1건 대기/);
    expect(view.canRetry).toBe(false);
    expect(drive.log).toHaveLength(0);
  });
});

describe("Microsoft 로그인이 끊겼을 때", () => {
  const banner = (s: Session) => {
    const st = s.getState();
    return loginBannerModel({ mode: st.config.syncMode, loginNeeded: st.loginNeeded, waiting: s.pendingCount(st.records), online: st.online });
  };

  it("시작할 때 로그인이 없으면 '로그인 필요' 배너만 뜨고 대기 기록은 실패로 바뀌지 않는다. 로그인하고 돌아오면 대기열을 자동으로 보낸다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    auth.mode = "lost";
    const s = await startApp();
    const st = s.getState();
    expect(st.loginNeeded).toBe(true);
    expect(st.records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(st.records.some((r) => r.sync === "error")).toBe(false);
    expect(drive.requests(() => true)).toHaveLength(0);
    expect(banner(s)).toMatchObject({ visible: true, title: "Microsoft 로그인 필요", button: "로그인" });
    expect(banner(s).detail).toContain("대기 2건");
    expect(model(s).visible).toBe(false); // 실패 패널(빨간색)이 아니라 로그인 배너
    // 위 상태 줄: 노란 '동기화 중'이 아니라 '로그인 필요 · 대기 2건'
    expect(head(s)).toEqual({ tone: "login", text: "로그인 필요 · 대기 2건" });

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
    expect(after.records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(listIds()).toEqual(expect.arrayContaining(today.map((r) => r.id)));
    expect(banner(back).visible).toBe(false);
    expect(head(back)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
  });

  it("보내는 도중 로그인이 끊기면 끝난 파일은 그대로, 남은 파일은 실패가 아니라 대기로 남고 로그인 뒤 그 파일만 보낸다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    auth.mode = "lostAfter";
    auth.okCalls = 2; // 사전 확인 + 검사리스트 단계까지만
    const s = await startApp();
    const st = s.getState();
    const mine = st.records.filter((r) => today.some((t) => t.id === r.id));
    expect(mine.map((r) => r.steps?.list?.status)).toEqual(["done", "done"]);
    expect(mine.map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(mine.every((r) => r.steps?.ilji?.status !== "error" && r.steps?.statement?.status !== "error")).toBe(true);
    expect(st.loginNeeded).toBe(true);
    expect(model(s).visible).toBe(false);
    const listPatches = drive.requests((e) => e.item === LIST_ID && e.method === "PATCH").length;

    auth.mode = "ok";
    auth.fromRedirect = true;
    const back = await startApp();
    expect(back.getState().records.filter((r) => today.some((t) => t.id === r.id)).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(back.getState().loginNeeded).toBe(false);
    // 리스트는 다시 쓰지 않는다(이미 done)
    expect(drive.requests((e) => e.item === LIST_ID && e.method === "PATCH").length).toBe(listPatches);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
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
  it("리스트가 정답: 보낸 것으로 표시됐지만 리스트 Y열에 앱 ID 가 없는 기록은 다시 켤 때 리스트에 다시 쓰지 않고 이 기기에서 지운다", async () => {
    const all = realListRecords();
    const s28 = rec("S28", PASS, {
      date: "2026-11-11",
      sync: "synced",
      steps: { list: { status: "done", at: 1 }, ilji: { status: "done", at: 1 }, statement: { status: "done", at: 1 } },
    });
    seed([...all, s28]);
    const s = await startApp();
    expect(listIds()).not.toContain(s28.id);
    expect(s.getState().records.find((r) => r.id === s28.id && !r.deleted)).toBeUndefined();
    // 다시 켜도 다시 쓰지 않는다.
    await startApp();
    expect(listIds()).not.toContain(s28.id);
  });

  it("지난 날 '미저장'으로 남은 기록은 다시 켜도 보내지 않고 미저장으로 남는다. 저장을 누르면 그때 보낸다", async () => {
    const s28 = rec("S28", PASS, { date: "2026-11-11", sync: "local" });
    seed([...realListRecords(), s28], { workDate: "2026-11-12" });
    const s = await startApp();
    expect(listIds()).not.toContain(s28.id);
    expect(s.getState().records.find((r) => r.id === s28.id)?.sync).toBe("local");
    expect(s.unsavedCount()).toBe(1);
    await s.commitDay();
    await s.syncIdle();
    expect(listIds()).toContain(s28.id);
    expect(s.getState().records.find((r) => r.id === s28.id)?.sync).toBe("synced");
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
    expect(iljiDayRow("2026-11-12")).toMatchObject({ Q: "김정환" });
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
    expect(s28?.sync).toBe("synced");
    expect(listIds()).toContain(s28!.id);
  });
});

describe("엑셀에서 앱 행을 Y(앱 ID) 째로 복사해 같은 기록이 두 줄", () => {
  it("그 기록은 어느 줄에도 쓰지 않고 '대기' + 두 행 번호를 알려 준다. 한 줄을 지우면 다음 동기화 때 남은 줄을 고친다", async () => {
    onDay(2026, 11, 12);
    const s28 = rec("S28", PASS);
    seed([...realListRecords(), s28], { workDate: "2026-11-12" });
    const s = await startApp();
    const sheet = workbookSheets(drive.files(LIST_ID)).find((x) => x.name.trim() === "드림 합정주공")!;
    const original = s.getState().records.find((r) => r.id === s28.id)!.excelRow!;
    // 사용자가 엑셀에서 그 행을 아래 빈 줄로 복사(Y 앱 ID 포함)
    const copyRow = original + 40;
    let xml = readSheet(drive.files(LIST_ID), sheet.name).xml;
    xml = setCell(xml, `F${copyRow}`, { kind: "inline", text: "HJ-M-005-350A" });
    xml = setCell(xml, `G${copyRow}`, { kind: "inline", text: "S28" });
    xml = setCell(xml, `Y${copyRow}`, { kind: "inline", text: s28.id });
    setXml(drive.files(LIST_ID), sheet.path, xml);

    // 앱에서 S28 을 불합격으로 고쳐 다시 보낸다
    await s.editSavedRecords([{ id: s28.id, result: FAIL }]);
    await s.settled();
    await s.syncIdle();
    const st = s.getState().records.find((r) => r.id === s28.id)!;
    expect(st.steps?.list?.status).toBe("wait");
    expect(st.steps?.list?.message).toContain(`${original}행=${copyRow}행`);
    const resultAt = (row: number) => [...readSheet(drive.files(LIST_ID), sheet.name).cells.values()].find((c) => c.col === "P" && c.row === row)?.v ?? "";
    expect(resultAt(original)).toBe(PASS);

    // 사용자가 복사한 줄을 지움 → 다음 동기화 때 원래 줄을 고친다
    xml = readSheet(drive.files(LIST_ID), sheet.name).xml;
    for (const col of ["F", "G", "Y"]) xml = setCell(xml, `${col}${copyRow}`, { kind: "empty" });
    setXml(drive.files(LIST_ID), sheet.path, xml);
    s.retrySync();
    await s.settled();
    await s.syncIdle();
    expect(s.getState().records.find((r) => r.id === s28.id)?.steps?.list?.status).toBe("done");
    expect(resultAt(original)).toBe(FAIL);
  });
});

describe("덮어쓰기 방지(실제 사고: 지성 군포 PA 6~18행을 앱 기록 13줄이 덮어씀)", () => {
  async function setup() {
    onDay(2026, 11, 12);
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today], { workDate: "2026-11-12" });
    const s = await startApp();
    expect(s.getState().records.filter((r) => today.some((t) => t.id === r.id)).every((r) => r.sync === "synced")).toBe(true);
    const sheet = workbookSheets(drive.files(LIST_ID)).find((x) => x.name.trim() === "드림 합정주공")!;
    const snapshot = () => readSheet(drive.files(LIST_ID), sheet.name).xml;
    return { s, today, snapshot };
  }

  it("F·Y 열이 통째로 빈 값으로 읽히면(엑셀을 빈 시트로 착각) 아무 행도 쓰지 않고 멈춘다", async () => {
    const { today, snapshot } = await setup();
    const before = snapshot();
    drive.blankReads = (address) => (/^[FY]6:/.test(address) ? "empty" : null);
    drive.log = [];
    // 다시 켜면 백필이 보낸 기록을 확인한다 — 예전 판은 여기서 '없어졌다'고 보고 6행부터 다시 썼다.
    const s = await startApp();
    expect(drive.requests((e) => e.method === "PATCH" && e.item === LIST_ID)).toHaveLength(0);
    expect(snapshot()).toBe(before);
    expect(s.getState().syncReport?.files.list.message ?? "").toContain("덮어쓰기 방지");
    expect(s.getState().records.filter((r) => today.some((t) => t.id === r.id)).every((r) => !r.deleted)).toBe(true);
  });

  it("values 가 없는 응답은 빈 칸이 아니라 읽기 실패로 본다", async () => {
    const { snapshot } = await setup();
    const before = snapshot();
    drive.blankReads = (address) => (/^Y6:/.test(address) ? "none" : null);
    drive.log = [];
    const s = await startApp();
    expect(drive.requests((e) => e.method === "PATCH" && e.item === LIST_ID)).toHaveLength(0);
    expect(snapshot()).toBe(before);
    expect(s.getState().syncReport?.files.list.status).toBe("error");
  });

  it("붙일 자리(마지막 행 아래)가 비어 있지 않으면 새 줄을 쓰지 않는다", async () => {
    const { s, snapshot } = await setup();
    // F 열만 빈 값으로 읽혀 마지막 행을 5로 착각해도, 6행부터 실제로 차 있으면 쓰지 않는다.
    const before = snapshot();
    drive.blankReads = (address) => (/^F6:/.test(address) ? "empty" : null);
    await s.savePoint(PASS, "S30");
    await s.commitDay();
    await s.syncIdle();
    expect(snapshot()).toBe(before);
    expect(drive.requests((e) => e.method === "PATCH" && e.item === LIST_ID && /A6:Y6|A7:Y7/.test(e.path))).toHaveLength(0);
  });
});

describe("방금 저장 되돌리기", () => {
  it("새로 저장한 카드는 지우고(리스트 내용 비움·작업일지 개소 원래대로), 원래 있던 카드는 그대로, 다시 하면 아무것도 안 한다", async () => {
    onDay(2026, 11, 12);
    const s28 = rec("S28", PASS);
    seed([...realListRecords(), s28], { workDate: "2026-11-12", lastSite: "드림 합정주공", activeLine: "HJ-M-005-350A", prefix: "S" });
    const s = await startApp();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
    expect(s.canUndoCommit(s.getState().records, s.getState().meta)).toBe(false);

    // 새 카드 S29·S30 합격 저장
    await s.savePoint(PASS, "S29");
    await s.savePoint(PASS, "S30");
    await s.settled();
    await s.commitDay();
    await s.syncIdle();
    const s29 = s.getState().records.find((r) => r.point === "S29" && r.date === "2026-11-12" && !r.deleted)!;
    expect(listIds()).toContain(s29.id);
    // S→R 자동이 켜져 있으면 R29·R30 도 같이 저장된다: 개소가 늘었다.
    const added = s.getState().records.filter((r) => r.date === "2026-11-12" && !r.deleted && r.result === PASS && r.id !== s28.id && r.src === "user").length;
    expect(added).toBeGreaterThanOrEqual(2);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ K: String(1 + added) });
    expect(s.canUndoCommit(s.getState().records, s.getState().meta)).toBe(true);
    expect(s.undoCommitText(s.getState().meta)).toContain("새로 넣은");

    expect(await s.undoLastCommit()).toBeGreaterThanOrEqual(2);
    await s.settled();
    await s.syncIdle();
    const st = s.getState();
    expect(st.records.find((r) => r.id === s29.id && !r.deleted)).toBeUndefined();
    expect(listIds()).not.toContain(s29.id);
    expect(st.records.find((r) => r.id === s28.id)).toMatchObject({ result: PASS, sync: "synced" });
    const listed = parseListWorkbook(drive.files(LIST_ID)).flatMap((x) => x.records);
    expect(listed.find((r) => r.id === s28.id)?.result).toBe(PASS);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
    expect(s.canUndoCommit(st.records, st.meta)).toBe(false);
    expect(await s.undoLastCommit()).toBe(0);
  });

  it("저장 기록 탭: 지난 저장(덩어리)을 골라 취소하면 그 저장에서 넣은 것만 지우고, 그 뒤 저장은 그대로", async () => {
    onDay(2026, 11, 12);
    seed([...realListRecords()], { workDate: "2026-11-12", lastSite: "드림 합정주공", activeLine: "HJ-M-005-350A", prefix: "S" });
    const s = await startApp();
    await s.savePoint(PASS, "S29");
    await s.settled();
    await s.commitDay();
    await s.syncIdle();
    await s.savePoint(PASS, "S31");
    await s.settled();
    await s.commitDay();
    await s.syncIdle();
    const hist = s.commitHistory(s.getState().meta);
    expect(hist).toHaveLength(2);
    expect(hist[1].sites).toEqual(["드림 합정주공"]);
    const live = (p: string) => s.getState().records.find((r) => r.point === p && r.date === "2026-11-12" && !r.deleted && r.src === "user");
    const s29 = live("S29")!;
    const s31 = live("S31")!;
    expect(await s.undoCommit(hist[1].at)).toBeGreaterThanOrEqual(1);
    await s.settled();
    await s.syncIdle();
    expect(live("S29")).toBeUndefined();
    expect(live("S31")).toBeDefined();
    expect(listIds()).not.toContain(s29.id);
    expect(listIds()).toContain(s31.id);
    const after = s.commitHistory(s.getState().meta);
    expect(after.find((c) => c.at === hist[1].at)?.undoneAt).toBeTruthy();
    // 같은 덩어리를 두 번 취소하지 않는다
    expect(await s.undoCommit(hist[1].at)).toBe(0);
  });

  it("검사자·시간만 바꾼 저장도 되돌리면 작업일지 그날 검사자가 원래대로", async () => {
    onDay(2026, 11, 12);
    seed([...realListRecords(), rec("S28", PASS, { sync: "local" })], { workDate: "2026-11-12" });
    const s = await startApp();
    await s.commitDay();
    await s.syncIdle();
    const before = iljiDayRow("2026-11-12")!;
    await s.updateMeta({ insp2: "김정환" });
    await s.commitDay();
    await s.syncIdle();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ Q: "김정환" });
    expect(s.undoCommitText(s.getState().meta)).toContain("검사자·시간 원래대로");
    await s.undoLastCommit();
    await s.settled();
    await s.syncIdle();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ Q: before.Q });
    expect(s.getState().meta.insp2).toBe(before.Q);
  });
});

describe("거래명세서 그 달 시트가 없을 때(앱은 시트를 만들지 않음)", () => {
  it("리스트·작업일지는 반영, 명세서는 시트를 만들어 달라는 요청과 함께 대기. 사용자가 시트를 만든 뒤 다시 켜면 채운다", async () => {
    drive = realDrive({ novSheet: false });
    const sheets = workbookSheets(drive.files(STMT_ID)).map((x) => x.name);
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    const st = s.getState();
    const mine = st.records.filter((r) => today.some((t) => t.id === r.id));
    expect(mine.map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(mine.every((r) => r.steps?.list?.status === "done" && r.steps?.ilji?.status === "done")).toBe(true);
    expect(mine[0].steps?.statement).toMatchObject({ status: "wait", message: "11월 거래명세서 시트를 만들어주세요 (드림합정26.11)" });
    // 11/11 백필 기록도 실패가 아니라 대기열
    const nov11 = st.records.filter((r) => r.src === "user" && r.date === "2026-11-11");
    expect(nov11.every((r) => r.sync === "pending")).toBe(true);
    expect(st.records.filter((r) => r.sync === "error")).toHaveLength(0);
    expect(st.toast?.text ?? "").not.toContain("실패");
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    expect(workbookSheets(drive.files(STMT_ID)).map((x) => x.name)).toEqual(sheets);
    const view = model(s);
    expect(view.visible).toBe(true);
    expect(view.tone).toBe("ask");
    expect(view.title).toBe("11월 거래명세서 시트를 만들어주세요 (드림합정26.11)");

    // 사용자가 시트를 만들고 앱을 다시 켠다 → 대기 기록을 채운다.
    userCreatesMonthSheet(drive.files(STMT_ID), "드림합정", 2026, 11);
    const again = await startApp();
    expect(again.getState().records.filter((r) => r.sync === "pending" || r.sync === "error")).toHaveLength(0);
    expect(readStatement(drive.files(STMT_ID), "드림합정26.11").paut.map((p) => [p.date, p.count])).toEqual([
      ["2026-11-11", 7],
      ["2026-11-12", 2],
    ]);
    expect(model(again).visible).toBe(false);
    // 앱이 쓴 줄 기억은 엑셀이 아니라 이 기기(IndexedDB)에 남는다.
    expect(JSON.stringify(mem.get("statementOwned"))).toContain("2026-11-12|350A");
    expect(readSheet(drive.files(STMT_ID), "드림합정26.11").cells.get("I12")?.v ?? "").toBe("");
  });
});


describe("네 번째 파일: PAUT NDT 리스트(군포, 마전).xlsx", () => {
  it("OneDrive 모드로 켜면 드라이브 루트의 군포·마전 리스트를 받아 현장을 넣고 항목 ID 를 기억한다. 대기 중인 군포 기록은 그 파일에만 쓴다", async () => {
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
    expect(mine.sync).toBe("synced");
    expect(mine.steps?.list?.status).toBe("done");
    const gmIds = parseListWorkbook(drive.files(LIST_GM_ID), "listGm").flatMap((x) => x.records).filter((r) => r.src === "user").map((r) => r.id);
    expect(gmIds).toEqual([gp.id]);
    expect(listIds()).not.toContain(gp.id);
    // 평택 리스트에는 군포 행이 없다(11/11 백필 확인용 읽기만, 쓰기 없음).
    expect(drive.requests((e) => e.item === LIST_ID && e.method === "PATCH")).toHaveLength(0);
    expect(pyXml() === pyBefore).toBe(true);
    expect(st.syncReport?.lists?.listGm).toMatchObject({ status: "ok", count: 1 });

    // 다시 켜도 또 받지 않는다(이미 사본·기록이 있음).
    const downloads = drive.requests((e) => e.item === LIST_GM_ID && e.path.endsWith("/content")).length;
    const again = await startApp();
    expect(drive.requests((e) => e.item === LIST_GM_ID && e.path.endsWith("/content")).length).toBe(downloads);
    expect(again.getState().records.filter((r) => r.site === "지성 군포 PA").length).toBeGreaterThan(100);
  });

  it("군포·마전 리스트를 받지 못해도(파일 없음) 평택·작업일지·명세서 동기화는 그대로 끝난다", async () => {
    drive.items.delete(LIST_GM_ID);
    const today = [rec("S28", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    const st = s.getState();
    expect(st.records.find((r) => r.id === today[0].id)?.sync).toBe("synced");
    expect(st.syncReport?.lists?.listGm?.status).toBe("error");
    expect(st.syncReport?.lists?.listGm?.message).toContain("검사리스트(군포·마전)");
    expect(st.syncReport?.files.list.status).toBe("ok");
  });
});

describe("리스트 E(날짜)가 카드 날짜보다 우선", () => {
  it("IndexedDB 카드는 11/13, 리스트 E 는 11/12: 앱을 켜면 카드·저장된 기록을 11/12 로 맞추고 작업일지·명세서·리스트에 아무것도 쓰지 않는다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today], {
      dayStaff: { "2026-11-12": { dayType: "평일", insp1: "조우현", insp2: "심명보", timeStart: "09:00", timeEnd: "15:30" } },
    });
    await startApp();
    const ids = new Set(today.map((r) => r.id));
    const stored = mem.get("records") as InspectionRecord[];
    for (const r of stored.filter((x) => ids.has(x.id))) Object.assign(r, { date: "2026-11-13", sync: "synced", steps: { list: { status: "done", at: 1 } } });
    mem.set("records", stored);
    expect(iljiDayRow("2026-11-13")).toBeNull();
    const logAt = drive.log.length;

    const s = await startApp();

    const writes = drive.log.slice(logAt).filter((e) => e.method !== "GET" && !/\/(create|close)Session$/.test(e.path));
    expect(writes).toEqual([]);
    expect(iljiDayRow("2026-11-13")).toBeNull();
    const dates = (recs: InspectionRecord[]) => recs.filter((r) => ids.has(r.id)).map((r) => [r.date, r.movedFrom]);
    expect(dates(s.getState().records)).toEqual(today.map(() => ["2026-11-12", undefined]));
    expect(dates(mem.get("records") as InspectionRecord[])).toEqual(today.map(() => ["2026-11-12", undefined]));
  });
});

describe("카드 길게 눌러 날짜 고치기", () => {
  const LINE = "HJ-M-005-350A";
  /** 리스트에서 그 라인의 앱 행(Y 앱 ID)을 행 순서대로: 날짜|포인트 */
  function lineRows(): { id: string; key: string; row: number }[] {
    return parseListWorkbook(drive.files(LIST_ID))
      .flatMap((s) => s.records)
      .filter((r) => r.src === "user" && r.line === LINE)
      .sort((a, b) => (a.excelRow ?? 0) - (b.excelRow ?? 0))
      .map((r) => ({ id: r.id, key: `${r.date}|${r.point}`, row: r.excelRow ?? 0 }));
  }
  function stmtRows(sheet: string) {
    return readPautRows(drive.files(STMT_ID), sheet).map((r) => `${r.date}|${r.diameter}|${r.count}`);
  }
  function sortedKeys(rows: { key: string }[]): string[] {
    return [...rows.map((r) => r.key)].sort((a, b) => {
      const [da, pa] = a.split("|");
      const [db, pb] = b.split("|");
      if (da !== db) return da < db ? -1 : 1;
      const ka = (p: string) => `${p[0] === "S" ? 0 : 1}${p.slice(1).padStart(4, "0")}`;
      return ka(pa).localeCompare(ka(pb));
    });
  }
  function noAppMark(sheet: string): boolean {
    return ![...readSheet(drive.files(STMT_ID), sheet).cells.values()].some((c) => c.col === "I" && c.v === "앱");
  }

  it("같은 달 안에서 날짜를 바꾸면 리스트는 같은 행(Y)을 고쳐 날짜 → 포인트 순으로 다시 놓고, 작업일지·명세서는 옛 날짜에서 빼고 새 날짜에 쓴다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS), rec("S30", FAIL)];
    seed([...realListRecords(), ...today], {
      dayStaff: { "2026-11-12": { dayType: "평일", insp1: "조우현", insp2: "심명보", timeStart: "09:00", timeEnd: "15:30" } },
    });
    const s = await startApp();
    expect(s.getState().records.filter((r) => today.some((t) => t.id === r.id)).every((r) => r.sync === "synced")).toBe(true);
    const before = lineRows();
    expect(before).toHaveLength(11);
    const sheetsBefore = workbookSheets(drive.files(STMT_ID)).map((x) => x.name);
    expect(stmtRows("드림합정26.11")).toContain("2026-11-12|350A|3");

    // S29(11/12) → 11/10
    await s.changeRecordDate(today[2].id, "2026-11-10");
    await s.settled();
    await s.syncIdle();
    const moved = s.getState().records.find((r) => r.id === today[2].id)!;
    expect(moved.date).toBe("2026-11-10");
    expect(moved.sync).toBe("synced");
    expect(moved.movedFrom).toBeUndefined();

    const after = lineRows();
    // 행이 늘지 않고, 같은 행 번호들 안에서 날짜 → 포인트 순.
    expect(after).toHaveLength(11);
    expect(new Set(after.map((r) => r.id)).size).toBe(11);
    expect(after.map((r) => r.row)).toEqual(before.map((r) => r.row));
    expect(after.map((r) => r.key)).toEqual(sortedKeys(after));
    expect(after[0]).toMatchObject({ id: today[2].id, key: "2026-11-10|S29" });
    // 불합격(S30)은 리스트에는 그대로 있다.
    expect(after.some((r) => r.key === "2026-11-12|S30")).toBe(true);

    // 작업일지: 11/12 는 합격 2개소(S28·R28), 11/10 은 1개소.
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    expect(iljiDayRow("2026-11-10")).toMatchObject({ J: "350A", K: "1" });
    // 명세서: 같은 11월 시트에서 옮겨진다(중복 없음).
    const nov = stmtRows("드림합정26.11");
    expect(nov).toContain("2026-11-12|350A|2");
    expect(nov).toContain("2026-11-10|350A|1");
    expect(nov.filter((r) => r.startsWith("2026-11-12|"))).toHaveLength(1);
    expect(workbookSheets(drive.files(STMT_ID)).map((x) => x.name)).toEqual(sheetsBefore);
    expect(noAppMark("드림합정26.11")).toBe(true);
  });

  it("입력 탭 날짜별 기록 수정: 라인·날짜·판정을 바꾸면 같은 행을 고치고, 현장을 바꾸면 옛 행은 비우고 새 현장 리스트에 새 행을 쓴다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS), rec("S30", FAIL)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "3" });

    // S29: 라인·날짜 바꾸기, S30: 불합격 → 합격
    const n = await s.editSavedRecords([
      { id: today[2].id, line: "HJ-M-006-250A", date: "2026-11-10" },
      { id: today[3].id, result: PASS },
    ], { date: "2026-11-10", staff: { insp1: "홍길동", insp2: "", timeStart: "08:00", timeEnd: "12:00" } });
    expect(n).toBe(2);
    await s.settled();
    await s.syncIdle();
    const st = s.getState();
    const s29 = st.records.find((r) => r.id === today[2].id)!;
    expect(s29).toMatchObject({ line: "HJ-M-006-250A", diameter: "250A", date: "2026-11-10", sync: "synced" });
    const listed = parseListWorkbook(drive.files(LIST_ID)).flatMap((x) => x.records);
    expect(listed.find((r) => r.id === today[2].id)).toMatchObject({ line: "HJ-M-006-250A", date: "2026-11-10" });
    expect(listed.find((r) => r.id === today[3].id)?.result).toBe(PASS);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "3" });
    expect(iljiDayRow("2026-11-10")).toMatchObject({ J: "250A", K: "1", P: "홍길동" });

    // S28: 현장 바꾸기(드림 합정주공 → 지성 군포 PA)
    const rowsBefore = listed.length;
    await s.editSavedRecords([{ id: today[0].id, site: "지성 군포 PA" }]);
    await s.settled();
    await s.syncIdle();
    const after = s.getState();
    expect(after.records.find((r) => r.id === today[0].id)).toBeUndefined();
    const moved = after.records.find((r) => r.site === "지성 군포 PA" && r.point === "S28" && r.date === "2026-11-12")!;
    expect(moved).toMatchObject({ line: "HJ-M-005-350A", result: PASS, sync: "synced" });
    const pyeongtaek = parseListWorkbook(drive.files(LIST_ID)).flatMap((x) => x.records);
    expect(pyeongtaek.some((r) => r.id === today[0].id && r.point)).toBe(false);
    expect(pyeongtaek.length).toBeLessThanOrEqual(rowsBefore);
    const gm = parseListWorkbook(drive.files(LIST_GM_ID)).flatMap((x) => x.records);
    expect(gm.find((r) => r.id === moved.id)).toMatchObject({ point: "S28", line: "HJ-M-005-350A", date: "2026-11-12" });
  });

  it("날짜별 기록 덩어리 삭제: 여러 개를 한 번에 지우면 리스트 줄이 비고 작업일지·명세서 개소도 줄어든다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "3" });
    const n = await s.editSavedRecords(today.slice(1).map((r) => ({ id: r.id, delete: true })));
    expect(n).toBe(2);
    await s.settled();
    await s.syncIdle();
    const listed = parseListWorkbook(drive.files(LIST_ID)).flatMap((x) => x.records);
    expect(listed.filter((r) => r.date === "2026-11-12" && r.point).map((r) => r.point)).toEqual(["S28"]);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
    expect(stmtRows("드림합정26.11")).toContain("2026-11-12|350A|1");
    expect(s.getState().records.filter((r) => today.slice(1).some((t) => t.id === r.id) && !r.deleted)).toHaveLength(0);
  });

  it("날짜별 기록 수정에서 빠뜨린 불합격을 더하면 리스트에 새 행(불합격)으로 쓰고, 작업일지·명세서 개소는 그대로", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    const n = await s.editSavedRecords([{ id: "new-1", add: { site: "드림 합정주공", line: "HJ-M-005-350A", date: "2026-11-12", point: "s29", result: FAIL } }]);
    expect(n).toBe(1);
    await s.settled();
    await s.syncIdle();
    const added = s.getState().records.find((r) => r.point === "S29" && r.date === "2026-11-12" && r.src === "user")!;
    expect(added).toMatchObject({ result: FAIL, diameter: "350A", sync: "synced" });
    const listed = parseListWorkbook(drive.files(LIST_ID)).flatMap((x) => x.records);
    expect(listed.find((r) => r.id === added.id)).toMatchObject({ point: "S29", result: FAIL, date: "2026-11-12" });
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    expect(stmtRows("드림합정26.11")).toContain("2026-11-12|350A|2");
  });

  it("다른 달로 옮기면 그 달 기존 시트에 쓰고 옛 달에서는 지운다. 시트가 없으면 만들지 않고 주황 안내로 대기, 시트를 만들면 채운다", async () => {
    const today = [rec("S28", PASS), rec("R28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    expect(stmtRows("드림합정26.11")).toContain("2026-11-12|350A|3");
    const sheetsBefore = workbookSheets(drive.files(STMT_ID)).map((x) => x.name);

    // S29 → 10/30: 기존 '드림합정26.10' 시트로 옮긴다.
    await s.changeRecordDate(today[2].id, "2026-10-30");
    await s.settled();
    await s.syncIdle();
    expect(s.getState().records.find((r) => r.id === today[2].id)?.sync).toBe("synced");
    expect(stmtRows("드림합정26.11")).toContain("2026-11-12|350A|2");
    expect(stmtRows("드림합정26.10")).toContain("2026-10-30|350A|1");
    expect(iljiDayRow("2026-10-30")).toMatchObject({ J: "350A", K: "1" });

    // S28 → 12/01: 12월 시트가 없다. S→R 자동으로 같은 번호 R28 도 함께 옮긴다.
    await s.changeRecordDate(today[0].id, "2026-12-01");
    await s.settled();
    await s.syncIdle();
    const st = s.getState();
    const s28 = st.records.find((r) => r.id === today[0].id)!;
    const r28 = st.records.find((r) => r.id === today[1].id)!;
    expect([s28.date, r28.date]).toEqual(["2026-12-01", "2026-12-01"]);
    expect([s28.sync, r28.sync]).toEqual(["pending", "pending"]);
    expect(s28.syncError).toBeUndefined();
    expect(s28.steps?.statement?.status).toBe("wait");
    expect(s28.steps?.statement?.message).toBe("12월 거래명세서 시트를 만들어주세요 (드림합정26.12)");
    expect(st.syncReport?.files.statement.status).not.toBe("error");
    expect(st.syncReport?.files.statement.message).toContain("12월 거래명세서 시트를 만들어주세요 (드림합정26.12)");
    // 옛 달(11월)에서는 이미 빠졌고, 시트는 새로 만들지 않았다.
    expect(stmtRows("드림합정26.11").some((r) => r.startsWith("2026-11-12|"))).toBe(false);
    expect(workbookSheets(drive.files(STMT_ID)).map((x) => x.name)).toEqual(sheetsBefore);
    // 그날 줄(검사자)은 두고 개수만 비운다.
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "", K: "" });
    // 리스트: 행 수 그대로, 정렬 유지.
    const rows = lineRows();
    expect(rows).toHaveLength(10);
    expect(rows.map((r) => r.key)).toEqual(sortedKeys(rows));
    expect(rows.slice(-2).map((r) => r.key)).toEqual(["2026-12-01|S28", "2026-12-01|R28"]);

    // 사용자가 12월 시트를 만들고 다시 켜면 채운다(중복 없음).
    userCreatesMonthSheet(drive.files(STMT_ID), "드림합정", 2026, 12);
    const again = await startApp();
    const done = again.getState().records.filter((r) => r.id === today[0].id || r.id === today[1].id);
    expect(done.map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(done.every((r) => !r.movedFrom)).toBe(true);
    expect(stmtRows("드림합정26.12")).toEqual(["2026-12-01|350A|2"]);
    expect(noAppMark("드림합정26.12")).toBe(true);
    expect(lineRows()).toHaveLength(10);
  });
});

describe("아이폰: '로그인이 만료되었습니다(1건)' + '보내는 중…'에서 멈춤", () => {
  const LOGIN_EXPIRED = "Microsoft 로그인이 만료되었습니다";
  const today = () => [rec("S28", PASS), rec("R28", PASS)];
  const mineOf = (s: Session, ids: string[]) => s.getState().records.filter((r) => ids.includes(r.id));
  const noDupList = () => {
    const ids = listIds();
    expect(new Set(ids).size).toBe(ids.length);
  };

  it("로그인과 상관없는 Graph 실패(412·409·423·400)는 '만료' 문구가 아니라 실제 이유를 보여 주고 로그인 배너를 띄우지 않는다", async () => {
    const recs = today();
    seed([...realListRecords(), ...recs]);
    drive.fail((m, p) => m === "PATCH" && p.includes(LIST_ID), 400, Infinity);
    const s = await startApp();
    const lines = model(s).lines.map((l) => l.text).join("\n");
    expect(lines).toContain("검사리스트 · 실패 — OneDrive 오류(400)");
    expect(lines).not.toContain(LOGIN_EXPIRED);
    expect(head(s)).toMatchObject({ tone: "bad" });
    expect(head(s).text).toMatch(/실패/);
    expect(s.getState().loginNeeded).toBe(false);
    expect(s.getState().syncing).toBe(false);
    expect(model(s).canRetry).toBe(true);

    const { explainGraphStatus } = await import("../sync/graph");
    for (const status of [0, 400, 403, 404, 409, 412, 423, 429, 500, 503]) expect(explainGraphStatus(status, "x")).not.toContain("만료");
    expect(explainGraphStatus(401)).toContain("만료");
  });

  it("캐시된 옛 토큰으로 401 → 새 토큰(force)으로 다시 보내 성공한다", async () => {
    const recs = today();
    seed([...realListRecords(), ...recs]);
    auth.stale = true;
    const s = await startApp();
    expect(mineOf(s, recs.map((r) => r.id)).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(tokenCalls.some((c) => c.forceRefresh)).toBe(true);
    expect(s.getState().loginNeeded).toBe(false);
    noDupList();
  });

  it("새 토큰으로도 401 이면 실패가 아니라 대기 + 로그인 배너. 로그인하고 돌아오면 첫 토큰부터 새로 받아(force) 그대로 보낸다", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.forceBroken = true;
    const s = await startApp();
    const st = s.getState();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(mineOf(s, ids).some((r) => SYNC_ERR(r))).toBe(false);
    expect(st.loginNeeded).toBe(true);
    expect(st.syncing).toBe(false);
    expect(model(s).lines.map((l) => l.text).join("\n")).not.toContain(LOGIN_EXPIRED);
    expect(head(s)).toEqual({ tone: "login", text: "로그인 필요 · 대기 2건" });

    // 로그인하고 돌아옴(redirect). 캐시에는 여전히 옛 토큰이 있어도 첫 동기화는 force 로 새 토큰.
    auth.forceBroken = false;
    auth.stale = true;
    auth.fromRedirect = true;
    tokenCalls.length = 0;
    const back = await startApp();
    expect(mineOf(back, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(back.getState().loginNeeded).toBe(false);
    // 사전 확인 다음, 동기화의 첫 토큰이 force
    expect(tokenCalls[1]?.forceRefresh).toBe(true);
    expect(head(back)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    noDupList();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
  });

  it("옛 판이 남긴 '검사리스트 · 실패 — 로그인이 만료' 기록(작업일지·명세서 대기)도 새로 켜면 대기로 바꿔 새 토큰으로 보낸다", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    const at = Date.now();
    const old = "Microsoft 로그인이 만료되었습니다. 설정에서 다시 로그인하세요.";
    recs[0] = { ...recs[0], sync: "error", syncError: `검사리스트: ${old}`, steps: { list: { status: "error", message: old, at } } };
    recs[1] = { ...recs[1], sync: "syncing", steps: { list: { status: "done", at } } };
    seed([...realListRecords(), ...recs]);
    mem.set("syncReport", { at, files: { list: { status: "error", message: `검사리스트: ${old}` }, ilji: { status: "idle" }, statement: { status: "idle" } } } satisfies SyncReport);
    auth.stale = true;
    const s = await startApp();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(tokenCalls.some((c) => c.forceRefresh)).toBe(true);
    expect(model(s).visible).toBe(false);
    noDupList();
  });

  it("토큰 요청이 시간 초과로 끝나면 '보내는 중'이 풀리고 기록은 대기, 다시 시도 버튼을 누를 수 있다", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.mode = "timeout";
    const s = await startApp();
    await s.syncIdle();
    expect(s.getState().syncing).toBe(false);
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(model(s).canRetry).toBe(true);
    expect(drive.requests(() => true)).toHaveLength(0);
    // 멈춘 대기열은 '동기화 중'이 아니라 '대기'(주황)
    expect(head(s)).toEqual({ tone: "wait", text: "대기 2건" });

    auth.mode = "ok";
    s.retrySync();
    await s.syncIdle();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(head(s)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    noDupList();
  });

  it("동기화 도중 토큰이 멈추면(사전 확인은 통과) 토큰 시간 제한으로 끝나 기록은 대기(실패 아님), 다시 시도로 보낸다", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.mode = "timeoutAfter";
    auth.okCalls = 1;
    const s = await startApp();
    await s.syncIdle();
    expect(s.getState().syncing).toBe(false);
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(model(s).lines.map((l) => l.text).join("\n")).not.toContain("실패");
    expect(model(s).canRetry).toBe(true);

    auth.mode = "ok";
    s.retrySync();
    await s.syncIdle();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    noDupList();
  });

  it("Graph 요청(리스트 칸 PATCH)이 응답 없이 멈추면 요청 시간 제한으로 끊고 대기로 남긴다. 다시 시도하면 중복 없이 채운다", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    drive.hangs.push((m, p) => m === "PATCH" && p.includes(LIST_ID));
    const s = await startApp((_sess, graph) => {
      graph.graphTimeouts.requestMs = 30;
    });
    await s.syncIdle();
    expect(s.getState().syncing).toBe(false);
    expect(mineOf(s, ids).every((r) => r.sync === "pending")).toBe(true);
    expect(model(s).canRetry).toBe(true);
    expect(model(s).lines.map((l) => l.text).join("\n")).not.toContain(LOGIN_EXPIRED);

    drive.hangs = [];
    s.retrySync();
    await s.syncIdle();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    noDupList();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
  });

  it("상태 줄: 실제로 보내는 동안만 '동기화 중'. 지운 현장(보내지 않는 기록)·미저장·없음은 대기로 세지 않아 초록이 된다", async () => {
    const recs = today();
    const removed = { ...rec("S05", PASS), site: "지성 브레인", sheetName: " 지성 브레인", sync: "pending" as const };
    const unsaved = { ...rec("S06", PASS), sync: "local" as const };
    seed([...realListRecords(), ...recs, removed, unsaved]);
    const seen: string[] = [];
    const s = await startApp((sess) => {
      sess.subscribe(() => {
        const st = sess.getState();
        if (st.syncing) seen.push(headerStatus({ mode: "graph", online: true, syncing: true, loginNeeded: st.loginNeeded, account: st.account, queue: sess.syncQueue(st.records) }).text);
      });
    });
    expect(seen.length).toBeGreaterThan(0);
    expect(new Set(seen)).toEqual(new Set(["동기화 중…"]));
    expect(s.getState().syncing).toBe(false);
    expect(s.getState().records.find((r) => r.id === removed.id)?.sync).toBe("pending"); // 보내지 않음(그대로)
    expect(head(s)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    expect(headerStatus({ mode: "graph", online: false, syncing: false, loginNeeded: false, account: "tester", queue: recs }).tone).toBe("off");
    expect(headerStatus({ mode: "demo", online: true, syncing: false, loginNeeded: true, account: null, queue: recs })).toEqual({ tone: "on", text: "이 기기에 저장됨" });
    expect(headerStatus({ mode: "graph", online: true, syncing: false, loginNeeded: false, account: null, queue: [] }).tone).toBe("login");
  });
});

describe("로그인 만료(전역 인증 상태): 계정 이름이 보여도 토큰이 죽으면 '로그인 필요'", () => {
  const today = () => [rec("S28", PASS), rec("R28", PASS)];
  const mineOf = (s: Session, ids: string[]) => s.getState().records.filter((r) => ids.includes(r.id));
  const settings = (s: Session) => {
    const st = s.getState();
    return settingsAuthModel({ account: st.account, auth: st.auth, loginNeeded: st.loginNeeded });
  };
  const noDupList = () => {
    const ids = listIds();
    expect(new Set(ids).size).toBe(ids.length);
  };

  it("캐시 계정 + InteractionRequired → expired·로그인 필요·보내는 중 해제, 패널은 대기(실패 아님), 설정은 다시 로그인, 리스트 탭은 로그인 안내. 로그인 뒤 대기열 자동 전송", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.mode = "expired";
    const s = await startApp();
    const st = s.getState();
    expect(st.auth).toBe("expired");
    expect(st.account).toBe("tester"); // 이메일은 보인다
    expect(st.loginNeeded).toBe(true);
    expect(st.syncing).toBe(false);
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["pending", "pending"]);
    expect(drive.requests(() => true)).toHaveLength(0);
    const m = model(s);
    expect(m.visible).toBe(false); // 빨간 실패 패널 없음 — 화면 위 로그인 배너가 안내
    expect(m.tone).toBe("wait");
    expect(m.title).toContain("로그인 필요");
    expect(m.title).not.toContain("실패");
    expect(m.login).toBe(true);
    expect(m.lines.map((l) => l.text).join("\n")).not.toContain("실패");
    expect(m.lines.every((l) => l.state !== "error")).toBe(true);
    expect(head(s)).toEqual({ tone: "login", text: "로그인 필요 · 대기 2건" });
    expect(settings(s)).toMatchObject({ email: "tester", showRelogin: true });

    // 만료 상태에서 다시 시도해도 '보내는 중'으로 바뀌지 않는다
    const seen: boolean[] = [];
    const off = s.subscribe(() => seen.push(s.getState().syncing));
    s.retrySync();
    await s.syncIdle();
    off();
    expect(seen.every((v) => v === false)).toBe(true);
    expect(drive.requests(() => true)).toHaveLength(0);

    // 리스트 탭: '읽는 중…'에 남지 않고 로그인 안내
    const { readLiveList, LIST_LOGIN_TEXT } = await import("../ui/ListScreen");
    const list = await readLiveList("드림 합정주공", { timeoutMs: 2_000 });
    expect(list).toEqual({ ok: false, message: LIST_LOGIN_TEXT });

    // 다시 로그인(redirect) → 돌아오면 새 토큰으로 대기열 자동 전송, 중복 없음
    await s.signIn();
    expect(auth.logins).toEqual([{}]);
    auth.mode = "ok";
    auth.fromRedirect = true;
    tokenCalls.length = 0;
    const back = await startApp();
    expect(back.getState().auth).toBe("ok");
    expect(back.getState().loginNeeded).toBe(false);
    expect(mineOf(back, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    expect(tokenCalls.some((c) => c.forceRefresh)).toBe(true);
    expect(head(back)).toEqual({ tone: "on", text: "OneDrive 동기화됨" });
    expect(settings(back).showRelogin).toBe(false);
    noDupList();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
  });

  it("캐시 계정 + 새 토큰으로도 Graph 401 → 묶음이 끝나기 전에 즉시 expired: 그 순간 '보내는 중' 해제·로그인 필요, 실패 아님", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.forceBroken = true;
    const atExpiry: { syncing: boolean; loginNeeded: boolean; runActive: boolean }[] = [];
    let runActive = false;
    const s = await startApp((sess) => {
      void import("../sync/authState").then((a) =>
        a.onAuthChange((next) => {
          if (next !== "expired") return;
          queueMicrotask(() => {
            const st = sess.getState();
            atExpiry.push({ syncing: st.syncing, loginNeeded: st.loginNeeded, runActive });
          });
        }),
      );
      sess.subscribe(() => {
        if (sess.getState().syncing) runActive = true;
      });
    });
    expect(atExpiry).toHaveLength(1);
    expect(atExpiry[0]).toMatchObject({ syncing: false, loginNeeded: true, runActive: true });
    const st = s.getState();
    expect(st.auth).toBe("expired");
    expect(st.syncing).toBe(false);
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["pending", "pending"]);
    const m = model(s);
    expect(m.title).not.toContain("실패");
    expect(m.tone).toBe("wait");
    expect(m.lines.every((l) => l.state !== "error")).toBe(true);
    expect(head(s).tone).toBe("login");
    expect(settings(s).showRelogin).toBe(true);
    noDupList();
  });

  it("네트워크 오류(BrowserAuthError network_error)는 만료가 아니다: '로그인 만료'·로그인 필요 없음, 기록은 대기", async () => {
    const recs = today();
    const ids = recs.map((r) => r.id);
    seed([...realListRecords(), ...recs]);
    auth.mode = "network";
    const s = await startApp();
    const st = s.getState();
    expect(st.auth).not.toBe("expired");
    expect(st.loginNeeded).toBe(false);
    expect(st.syncing).toBe(false);
    expect(mineOf(s, ids).every((r) => r.sync === "pending" || r.sync === "error")).toBe(true);
    const text = [model(s).title, ...model(s).lines.map((l) => l.text), head(s).text].join("\n");
    expect(text).not.toContain("만료");
    expect(head(s).tone).not.toBe("login");
    auth.mode = "ok";
    s.retrySync();
    await s.syncIdle();
    expect(mineOf(s, ids).map((r) => r.sync)).toEqual(["synced", "synced"]);
    noDupList();
  });

  it("저장된 '로그인 만료' 실패 단계는 켤 때 대기로 바뀌고, 패널·상태 줄은 빨간 실패가 아니다", async () => {
    const recs = today();
    const at = Date.now();
    const old = "Microsoft 로그인이 만료되었습니다 — 화면 위 '로그인'을 누르면 대기 중인 기록을 바로 보냅니다.";
    recs[0] = { ...recs[0], sync: "error", syncError: `검사리스트: ${old}`, steps: { list: { status: "error", message: old, at } } };
    seed([...realListRecords(), ...recs]);
    auth.mode = "lost";
    const s = await startApp();
    expect(s.getState().records.find((r) => r.id === recs[0].id)?.sync).toBe("pending");
    expect(model(s).tone).not.toBe("bad");
    expect(head(s).tone).toBe("login");
    // 패널 자체도(정리 전 상태라도) 로그인 문구 단계를 실패로 세지 않는다
    const raw = syncPanelModel([{ ...recs[0], result: PASS }], null, { online: true, syncing: false, mode: "graph", loginNeeded: true });
    expect(raw.tone).toBe("wait");
    expect(raw.title).not.toContain("실패");
    expect(headerStatus({ mode: "graph", online: true, syncing: false, loginNeeded: true, account: "tester", queue: [recs[0]] }).tone).toBe("login");
  });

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

function SYNC_ERR(r: InspectionRecord): boolean {
  return r.sync === "error" || Object.values(r.steps ?? {}).some((st) => st?.status === "error");
}

describe("카드를 지우면 엑셀 세 파일에서 모두 빠진다", () => {
  const STMT_SHEET = "드림합정26.11";
  function stmtCount(date: string): number {
    return readPautRows(drive.files(STMT_ID), STMT_SHEET).filter((r) => r.date === date).reduce((sum, r) => sum + r.count, 0);
  }

  it("1번 탭에 같이 보이는 지난 날(11/11) 카드를 지우면 미저장으로 세고, 저장하면 리스트 행·작업일지 개소·명세서 줄이 모두 빠진다", async () => {
    const today = [rec("S28", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    expect(iljiDayRow("2026-11-11")).toMatchObject({ J: "350A", K: "7" });
    expect(stmtCount("2026-11-11")).toBe(7);
    const old = s.getState().records.find((r) => r.src === "user" && r.date === "2026-11-11" && r.point.startsWith("S"))!;
    expect(listIds()).toContain(old.id);

    await s.removeRecord(old.id);
    expect(s.unsavedCount()).toBeGreaterThan(0);
    await s.commitDay();
    await s.syncIdle();

    expect(listIds()).not.toContain(old.id);
    const twinR = `R${old.point.slice(1)}`;
    const left = s.getState().records.filter((r) => r.date === "2026-11-11" && r.src === "user" && !r.deleted && r.result === PASS).length;
    expect(left).toBeLessThan(7);
    expect(iljiDayRow("2026-11-11")).toMatchObject({ J: "350A", K: String(left) });
    expect(stmtCount("2026-11-11")).toBe(left);
    expect(s.getState().records.filter((r) => r.deleted)).toHaveLength(0);
    expect(s.getState().records.some((r) => r.point === twinR && r.date === "2026-11-11" && r.sync !== "synced")).toBe(false);
  });

  it("날짜를 지난 날로 옮긴 카드를 지우고 저장하면 옮겨 간 날짜의 리스트 행·작업일지·명세서에서 빠진다", async () => {
    const today = [rec("S28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today]);
    const s = await startApp();
    await s.changeRecordDate(today[1].id, "2026-11-10");
    await s.settled();
    await s.syncIdle();
    expect(iljiDayRow("2026-11-10")).toMatchObject({ J: "350A", K: "1" });
    expect(stmtCount("2026-11-10")).toBe(1);

    await s.removeRecord(today[1].id);
    await s.commitDay();
    await s.syncIdle();

    expect(listIds()).not.toContain(today[1].id);
    expect(iljiDayRow("2026-11-10")?.K ?? "").toBe("");
    expect(stmtCount("2026-11-10")).toBe(0);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
  });

  it("리스트만 실패하고 작업일지·명세서에 들어간 카드를 눌러 바꾼 뒤 지워도, 저장하면 작업일지·명세서에서 빠진다", async () => {
    const today = [rec("S28", PASS), rec("S29", PASS)];
    seed([...realListRecords(), ...today]);
    drive.fail((m, p) => m === "PATCH" && p.includes(LIST_ID), 400, Infinity);
    const s = await startApp();
    drive.clearFaults();
    const s29 = s.getState().records.find((r) => r.id === today[1].id)!;
    expect(s29.steps?.list?.status).toBe("error");
    expect(s29.steps?.ilji?.status).toBe("done");
    expect(s29.excelRow).toBeUndefined();
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "2" });
    expect(stmtCount("2026-11-12")).toBe(2);

    await s.setResult(s29.id, FAIL);
    await s.removeRecord(s29.id, true);
    await s.commitDay();
    await s.syncIdle();

    expect(listIds()).not.toContain(s29.id);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
    expect(stmtCount("2026-11-12")).toBe(1);
  });

  it("저장하자마자(보내는 중) 지우고 다시 저장해도 리스트·작업일지·명세서에 남지 않는다", async () => {
    seed([...realListRecords(), rec("S28", PASS)]);
    const s = await startApp();
    const id = await s.savePoint(PASS, "S29");
    const first = s.commitDay();
    await first;
    await s.removeRecord(id!);
    await s.commitDay();
    await s.syncIdle();
    await s.settled();
    await s.syncIdle();

    expect(listIds()).not.toContain(id);
    expect(iljiDayRow("2026-11-12")).toMatchObject({ J: "350A", K: "1" });
    expect(stmtCount("2026-11-12")).toBe(1);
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

  function liveRow(row: number, cells: Record<string, string | number>): import("../excel/liveList").LiveRow {
    return { row, cells: Object.entries(cells).map(([col, value]) => ({ address: `${col}${row}`, col, row, value, formula: false })) };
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

  it("리스트 탭 「삭제」: 확인을 취소하면 그대로, 확인하면 S06 기록만 지우고 엑셀 118행은 순번(A)만 남기고 비운다(R06 125행 그대로)", async () => {
    seedMajeon();
    const before125 = gmRow(125);
    const seq118 = readSheet(drive.files(LIST_GM_ID), SITE).cells.get("A118")?.v;
    const s = await startApp();
    const list = await import("../ui/ListScreen");
    const table = { book: "listGm" as const, sheetName: SITE };
    const row = liveRow(118, { E: "2026-06-10", F: LINE, G: "S06", P: PASS });
    const asked: string[] = [];

    const cancelled = await list.applyRowAction("delete", table, row, (text) => (asked.push(text), false));
    expect(cancelled.done).toBe(false);
    expect(asked).toEqual(["S06 (26.06.10) 기록을 지울까요? 엑셀 행 내용이 지워집니다."]);
    await s.settled();
    await s.syncIdle();
    expect(visible(s, S06)).toBe(true);
    expect(gmWrites()).toHaveLength(0);

    const done = await list.applyRowAction("delete", table, row, () => true);
    expect(done.done).toBe(true);
    await s.settled();
    await s.syncIdle();
    expect(visible(s, S06)).toBe(false);
    expect(visible(s, R06)).toBe(true);
    expect(s.unsavedCount()).toBe(0);
    expect(s.resettableCount(s.getState().records, s.getState().meta)).toBe(0);
    expect(gmRow(118)).toEqual({ E: "", F: "", G: "", P: "" });
    expect(readSheet(drive.files(LIST_GM_ID), SITE).cells.get("A118")?.v).toBe(seq118);
    expect(gmRow(125)).toEqual(before125);
  });

  it("리스트 탭 「리페어 처리」: 입력 탭과 같이 S06 불합격 + 짝 R06 도 불합격 + 재검사 카드, 저장 없이 엑셀까지", async () => {
    seedMajeon();
    const s = await startApp();
    const list = await import("../ui/ListScreen");
    const row = liveRow(118, { E: "2026-06-10", F: LINE, G: "S06", P: PASS });
    const res = await list.applyRowAction("repair", { book: "listGm", sheetName: SITE }, row, () => true);
    expect(res.done).toBe(true);
    await s.settled();
    await s.syncIdle();
    expect(gmRow(118).P).toBe(FAIL);
    expect(gmRow(125).P).toBe(FAIL);
    const drafts = Object.values(s.getState().meta.draftCards ?? {}).flat();
    expect(drafts.filter((card) => card.reinspectOf === S06).map((card) => card.point)).toEqual(["S06"]);
    expect(s.unsavedCount()).toBe(0);
    expect(s.resettableCount(s.getState().records, s.getState().meta)).toBe(0);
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

  it("저장을 누르면 그때만 지움을 보낸다", async () => {
    seedMajeon();
    const s = await startApp();
    await deleteUnsavedS06(s);
    await s.commitDay();
    await s.syncIdle();
    expect(gmRow(118).P).toBe("");
    expect(gmRow(125).P).toBe("");
  });
});

describe("OneDrive 가 파일을 다시 올려 저장된 항목 ID 가 404 일 때(2026-11-17)", () => {
  const ILJI_NEW = "73DF94A06E5230E0!s45a9148c78c74228a9cebdacffa3c7f6";
  const LIST_NEW = "73DF94A06E5230E0!s8c0daf5d27204cd58f4a82f61b4cd27e";
  const STMT_NEW = "STMT-REUPLOADED";
  const STMT_FOLDER = "00_PAUT 거래명세서";
  const STMT_SHEET = "드림합정26.11";
  const OLD_IDS = [LIST_ID, ILJI_ID, STMT_ID];

  function rowsOn(date: string, itemId: string) {
    return readPautRows(drive.files(itemId), STMT_SHEET).filter((r) => r.date === date);
  }

  function addPending(...recs: InspectionRecord[]): void {
    mem.set("records", [...(mem.get("records") as InspectionRecord[]), ...recs]);
  }

  it("작업일지·평택 리스트·하위 폴더로 간 거래명세서를 이름으로 찾아 보내고 새 ID 를 설정에 남긴다. 다음에는 새 ID 만 부른다", async () => {
    seed([...realListRecords(), rec("S28", PASS)]);
    await startApp();
    expect(rowsOn("2026-11-12", STMT_ID).map((r) => r.count)).toEqual([1]);

    drive.reupload(ILJI_ID, ILJI_NEW);
    drive.reupload(LIST_ID, LIST_NEW);
    drive.reupload(STMT_ID, STMT_NEW, STMT_FOLDER);
    drive.put("ILJI-OLD-BACKUP", "PAUT 근무일지.xlsx", fixture("real-worklog.xlsx"), { folder: "백업", modified: "2025-01-01T00:00:00Z" });
    drive.put("ILJI-COPY", "PAUT 근무일지 사본.xlsx", fixture("real-worklog.xlsx"), { modified: "2026-11-19T00:00:00Z" });
    const s29 = rec("S29", PASS);
    addPending(s29);
    drive.log = [];

    const s = await startApp();
    const st = s.getState();
    expect(st.records.find((r) => r.id === s29.id)).toMatchObject({ sync: "synced" });
    expect(st.syncReport?.files).toMatchObject({ list: { status: "ok" }, ilji: { status: "ok" }, statement: { status: "ok" } });
    expect(st.config.files.ilji).toEqual({ id: ILJI_NEW, name: "PAUT 근무일지.xlsx" });
    expect(st.config.files.list).toEqual({ id: LIST_NEW, name: "평택에너지(택지,브레인,합정주공) NDT 리스트.xlsx" });
    expect(st.config.files.statement).toEqual({ id: STMT_NEW, name: "02_PAUT 거래명세서 (지성, 드림).xlsx" });
    expect((mem.get("config") as typeof st.config).files.ilji?.id).toBe(ILJI_NEW);
    expect(drive.requests((e) => e.item === "ILJI-OLD-BACKUP" || e.item === "ILJI-COPY")).toHaveLength(0);
    expect(drive.requests((e) => e.method === "PATCH" && e.item === ILJI_NEW).length).toBeGreaterThan(0);
    expect(parseListWorkbook(drive.files(LIST_NEW)).flatMap((x) => x.records).some((r) => r.id === s29.id)).toBe(true);
    expect(rowsOn("2026-11-12", STMT_NEW).map((r) => r.count)).toEqual([2]);

    const r29 = rec("R29", PASS);
    addPending(r29);
    drive.log = [];
    const again = await startApp();
    expect(again.getState().records.find((r) => r.id === r29.id)).toMatchObject({ sync: "synced" });
    expect(drive.requests((e) => OLD_IDS.includes(e.item))).toHaveLength(0);
    expect(drive.requests((e) => e.path.includes("/search("))).toHaveLength(0);
    expect(drive.requests((e) => e.status === 404)).toHaveLength(0);
    expect(rowsOn("2026-11-12", STMT_NEW).map((r) => r.count)).toEqual([3]);
  });

  it("OneDrive 검색이 괄호·쉼표가 든 전체 이름에 빈 결과를 줘도, 다시 올라간 거래명세서를 루트 경로나 낱말 검색으로 찾는다", async () => {
    seed([...realListRecords(), rec("S28", PASS)]);
    await startApp();
    drive.searchMisses = (q) => /[(),]/.test(q);

    // 하위 폴더로 다시 올라감: 루트 경로로는 없고, 「거래명세서」 낱말 검색으로 찾는다.
    drive.reupload(STMT_ID, STMT_NEW, STMT_FOLDER);
    const s29 = rec("S29", PASS);
    addPending(s29);
    let st = (await startApp()).getState();
    expect(st.syncReport?.files.statement).toMatchObject({ status: "ok" });
    expect(st.config.files.statement).toEqual({ id: STMT_NEW, name: "02_PAUT 거래명세서 (지성, 드림).xlsx" });
    expect(rowsOn("2026-11-12", STMT_NEW).map((r) => r.count)).toEqual([2]);

    // 루트에 다시 올라감: 검색 없이 경로로 바로 찾는다.
    drive.reupload(STMT_NEW, "STMT-ROOT", "");
    const items = drive.items.get("STMT-ROOT")!;
    items.folder = undefined;
    drive.log = [];
    addPending(rec("S30", PASS));
    st = (await startApp()).getState();
    expect(st.syncReport?.files.statement).toMatchObject({ status: "ok" });
    expect(st.config.files.statement?.id).toBe("STMT-ROOT");
    expect(drive.requests((e) => e.path.includes("/search("))).toHaveLength(0);
    expect(rowsOn("2026-11-12", "STMT-ROOT").map((r) => r.count)).toEqual([3]);
  });

  it("OneDrive 검색이 하위 폴더 파일을 아예 돌려주지 않아도 폴더를 훑어 거래명세서를 찾는다", async () => {
    seed([...realListRecords(), rec("S28", PASS)]);
    await startApp();
    drive.searchMisses = () => true;
    drive.reupload(STMT_ID, STMT_NEW, STMT_FOLDER);
    addPending(rec("S29", PASS));
    const st = (await startApp()).getState();
    expect(st.syncReport?.files.statement).toMatchObject({ status: "ok" });
    expect(st.config.files.statement).toEqual({ id: STMT_NEW, name: "02_PAUT 거래명세서 (지성, 드림).xlsx" });
    expect(rowsOn("2026-11-12", STMT_NEW).map((r) => r.count)).toEqual([2]);
  });

  it("ID 도 정확한 이름도 없으면 그 파일만 실패하고 파일 이름을 말한다. 리스트·거래명세서는 그대로 보낸다", async () => {
    drive.items.delete(ILJI_ID);
    drive.put("ILJI-COPY", "PAUT 근무일지 사본.xlsx", fixture("real-worklog.xlsx"));
    const today = rec("S28", PASS);
    seed([...realListRecords(), today]);

    const st = (await startApp()).getState();
    const mine = st.records.find((r) => r.id === today.id)!;
    expect(mine.steps).toMatchObject({ list: { status: "done" }, ilji: { status: "error" }, statement: { status: "done" } });
    expect(st.syncReport?.files.ilji).toEqual({
      status: "error",
      message: "작업일지: OneDrive 에서 「PAUT 근무일지.xlsx」 파일을 찾지 못했어요. 설정에서 파일을 다시 골라 주세요.",
    });
    expect(st.syncReport?.files).toMatchObject({ list: { status: "ok" }, statement: { status: "ok" } });
    expect(st.config.files.ilji?.id).toBe(ILJI_ID);
    expect(drive.requests((e) => e.item === "ILJI-COPY")).toHaveLength(0);
    expect(rowsOn("2026-11-12", STMT_ID).map((r) => r.count)).toEqual([1]);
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
    for (const [address, value] of Object.entries(cells)) await c.patchValues(LIST_ID, sheetId, address, [[value]]);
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

  it("저장 안 한 카드는 Y 가 같아도 그대로. 엑셀에 다 보내지 못한 카드(실패)는 엑셀 값으로 맞추고 상태·단계는 그대로", async () => {
    const records = realListRecords();
    const local = records.find((r) => r.id === S22)!;
    const { lastSaved: _, ...saved } = structuredClone(local);
    Object.assign(local, { sync: "local", result: FAIL, lastSaved: saved });
    Object.assign(records.find((r) => r.id === S23)!, { sync: "pending", note: "앱에서 고침" });
    seed(records);
    await pcEdit(SITE, { P433: "합격", S433: "PC 메모", S434: "PC 메모" });
    drive.fail((m, p) => m === "PATCH" && p.includes("LIST-ITEM"), 500, Infinity);
    const s = await startApp();
    expect(card(s, S23).sync).toBe("error");
    const before = JSON.stringify(card(s, S22));
    const s23Steps = structuredClone(card(s, S23).steps);

    await openTab3(s);

    expect(JSON.stringify(card(s, S22))).toEqual(before);
    expect(card(s, S22)).toMatchObject({ sync: "local", result: FAIL, note: "" });
    expect(card(s, S23)).toMatchObject({ sync: "error", note: "PC 메모" });
    expect(card(s, S23).steps).toEqual(s23Steps);
    expect(card(s, S23).movedFrom).toBeUndefined();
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

describe("리스트 「수정」 · 그날 검사자·검사시간(작업일지)", () => {
  function iljiRow(iso: string): Record<string, string> {
    const { cells } = readSheet(drive.files(ILJI_ID), " PAUT FIELD");
    const serial = String(Math.round((Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000));
    const rows = [...cells.values()].filter((c) => c.col === "B" && c.v === serial).map((c) => c.row);
    expect(rows).toHaveLength(1);
    const out: Record<string, string> = {};
    for (const c of cells.values()) if (c.row === rows[0]) out[c.col] = c.v ?? "";
    return out;
  }
  const allIlji = () => [...readSheet(drive.files(ILJI_ID), " PAUT FIELD").cells.values()].map((c) => `${c.col}${c.row}=${c.v ?? ""}`).sort();

  for (const { site, date, book } of [
    { site: "지성 마전 PA", date: "2026-06-18", book: LIST_GM_ID },
    { site: "드림 합정주공", date: "2026-06-17", book: LIST_ID },
  ]) {
    it(`${site} ${date}: 확인을 받은 뒤 그날 작업일지 행의 검사자(P·Q)·근무시간(S·T)만 바꾸고 리스트·다른 날은 그대로`, async () => {
      seed([...realListRecords(), ...realGmRecords()]);
      const s = await startApp();
      const ui = await import("../ui/ListScreen");
      const live = await import("../excel/liveList");
      const { summarizeByDate } = await import("../ui/listLayout");
      const { GraphClient } = await import("../sync/graph");
      const client = new GraphClient({ getToken: async () => drive.validToken, fetchImpl: drive.fetch, sleep: async () => undefined });
      const loaded = await live.loadLiveList(client, s.getState().config, site, s.getState().records);
      if (!loaded.ok) throw new Error(loaded.message);
      const table = loaded.table;
      expect(table.itemId).toBe(book);
      const group = summarizeByDate(table.rows).find((g) => g.date === date)!;
      const before = iljiRow(date);
      const beforeAll = allIlji();
      const staff = { insp1: "김정환", insp2: "이연행", timeStart: "08:30", timeEnd: "17:45" };

      const asked: string[] = [];
      const no = await ui.applyDayStaff(table, group, staff, (t) => (asked.push(t), false));
      expect(no).toEqual({ done: false, note: "" });
      expect(asked[0]).toBe(`${date.slice(2).replace(/-/g, ".")} 검사자·검사시간을 김정환 · 이연행 · 08:30–17:45 로 바꿀까요? 작업일지(PAUT FIELD) 그날 행에 보냅니다.`);
      expect(s.getState().meta.dayStaff?.[date]).toBeUndefined();
      expect(s.syncQueue(s.getState().records)).toEqual([]);

      drive.log.length = 0;
      const res = await ui.applyDayStaff(table, group, staff, () => true);
      expect(res.done).toBe(true);
      if (!res.done) return;
      await s.settled();
      await s.syncIdle();

      expect(s.getState().meta.dayStaff?.[date]).toEqual({ dayType: "평일", ...staff });
      expect(s.dayStaffOn(date)).toEqual(staff);
      const recs = s.getState().records.filter((r) => res.ids.includes(r.id));
      expect(recs.length).toBe(group.rows.length);
      expect(recs.every((r) => r.sync === "synced" && r.date === date && r.steps?.ilji?.status === "done")).toBe(true);
      expect(ui.staffSentNote(date, recs)).toMatch(/작업일지에 반영됨$/);

      const after = iljiRow(date);
      expect(after.P).toBe("김정환");
      expect(after.Q).toBe("이연행");
      expect(Number(after.S)).toBeCloseTo(8.5 / 24, 8);
      expect(Number(after.T)).toBeCloseTo(17.75 / 24, 8);
      const rest = (row: Record<string, string>) => Object.entries(row).filter(([col]) => !["P", "Q", "S", "T"].includes(col));
      expect(rest(after)).toEqual(rest(before));
      const changed = allIlji().filter((x) => !beforeAll.includes(x));
      expect(changed.every((x) => /^[PQST]\d+=/.test(x))).toBe(true);
      expect(changed.length).toBeLessThanOrEqual(4);

      const patched = drive.log.filter((e) => e.method !== "GET");
      expect(patched.some((e) => e.path.includes(ILJI_ID))).toBe(true);
      expect(patched.some((e) => e.path.includes(LIST_ID) || e.path.includes(LIST_GM_ID) || e.path.includes(STMT_ID))).toBe(false);
    });
  }
});
