import { describe, expect, it } from "vitest";
import { worksheetRangeUrl } from "./graph";

describe("Graph 엑셀 범위", () => {
  it("워크시트 id와 주소를 경로에 넣는다", () => {
    const url = worksheetRangeUrl("item 1", "{ABC}", "F6:F2500");
    expect(url).toContain("/me/drive/items/item%201/workbook/worksheets/%7BABC%7D/range(address='F6:F2500')");
  });

});

import { ExcelWriteBlockedError, GraphClient, GraphError, graphRetry } from "./graph";

function scripted(statuses: number[], seen: { url: string; method: string; auth: string }[], retryAfter?: string) {
  return async (input: RequestInfo | URL, init: RequestInit = {}) => {
    const status = statuses.shift() ?? 200;
    seen.push({ url: String(input), method: init.method ?? "GET", auth: new Headers(init.headers).get("Authorization") ?? "" });
    const headers: Record<string, string> = retryAfter ? { "Retry-After": retryAfter } : {};
    return new Response(status === 200 ? "{}" : JSON.stringify({ error: { message: `s${status}` } }), { status, headers });
  };
}

describe("Graph 재시도", () => {
  it("429 는 Retry-After 만큼 기다렸다 다시 보낸다", async () => {
    const seen: { url: string; method: string; auth: string }[] = [];
    const waits: number[] = [];
    const c = new GraphClient({ getToken: async () => "t", fetchImpl: scripted([429, 200], seen, "3"), sleep: async (ms) => void waits.push(ms) });
    await c.request("https://graph.microsoft.com/v1.0/x");
    expect(seen).toHaveLength(2);
    expect(waits[0]).toBeGreaterThanOrEqual(Math.min(3000, graphRetry.maxWaitMs));
  });

  it("잠김(423)이 계속되면 한국어 이유로 실패한다", async () => {
    const seen: { url: string; method: string; auth: string }[] = [];
    const c = new GraphClient({ getToken: async () => "t", fetchImpl: scripted([423, 423, 423, 423, 423], seen), sleep: async () => undefined });
    const err = await c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    expect(err).toBeInstanceOf(GraphError);
    expect((err as GraphError).status).toBe(423);
    expect((err as GraphError).message).toContain("잠겨");
    expect(seen).toHaveLength(graphRetry.attempts);
  });

  it("401 이면 토큰을 강제로 새로 받아 새 토큰으로 다시 보낸다", async () => {
    const seen: { url: string; method: string; auth: string }[] = [];
    const calls: boolean[] = [];
    const c = new GraphClient({
      getToken: async (force) => {
        calls.push(force);
        return force ? "new" : "old";
      },
      fetchImpl: scripted([401, 200], seen),
      sleep: async () => undefined,
    });
    await c.request("https://graph.microsoft.com/v1.0/x");
    expect(calls).toEqual([false, true]);
    expect(seen.map((s) => s.auth)).toEqual(["Bearer old", "Bearer new"]);
  });

});

describe("앱은 엑셀에 쓰지 않는다: GET 이 아닌 Graph 요청은 fetch 전에 막는다", () => {
  const item = "https://graph.microsoft.com/v1.0/me/drive/items/ITEM";
  const writes: [string, string, string?][] = [
    ["PUT", `${item}/content`, "xlsx"],
    ["PATCH", `${item}/workbook/worksheets/S/range(address='E6')`, JSON.stringify({ values: [[1]] })],
    ["PATCH", `${item}/workbook/worksheets/S/range(address='A6:Y6')`, JSON.stringify({ formulas: [["=1"]] })],
    ["POST", `${item}/workbook/worksheets/S/range(address='6:6')/insert`, JSON.stringify({ shift: "Down" })],
    ["POST", `${item}/workbook/createSession`, JSON.stringify({ persistChanges: true })],
    ["POST", `${item}/workbook/createSession`, JSON.stringify({ persistChanges: false })],
    ["POST", `${item}/workbook/closeSession`],
    ["POST", `${item}/createUploadSession`, "{}"],
    ["POST", "https://graph.microsoft.com/v1.0/$batch", JSON.stringify({ requests: [{ id: "1", method: "GET", url: "/me" }] })],
    ["DELETE", item],
    ["patch", `${item}/workbook/worksheets/S/range(address='E6')`, "{}"],
  ];

  it.each(writes)("%s %s → ExcelWriteBlockedError, fetch 는 불리지 않는다", async (method, url, body) => {
    const seen: { url: string; method: string; auth: string }[] = [];
    const c = new GraphClient({ getToken: async () => "t", fetchImpl: scripted([], seen), sleep: async () => undefined });
    const err = await c.request(url, { method, body }).catch((e) => e);
    expect(err).toBeInstanceOf(ExcelWriteBlockedError);
    expect(err).toMatchObject({ message: "앱은 엑셀에 쓰지 않음", method: method.toUpperCase(), url });
    expect(seen).toEqual([]);
  });

  it("GET(읽기)은 그대로 보낸다. 막힌 쓰기는 다시 보내지 않는다", async () => {
    const seen: { url: string; method: string; auth: string }[] = [];
    const c = new GraphClient({ getToken: async () => "t", fetchImpl: scripted([200, 200], seen), sleep: async () => undefined });
    await c.request(`${item}/workbook/worksheets/S/range(address='E6')?$select=values`);
    await c.request(`${item}/content`, { method: "GET" });
    expect(seen.map((s) => s.method)).toEqual(["GET", "GET"]);
    await c.request(`${item}/content`, { method: "PUT", body: "x" }).catch(() => undefined);
    expect(seen).toHaveLength(2);
  });
});

describe("Graph 요청 ↔ 전역 인증 상태", () => {
  it("새 토큰으로도 401 → 묶음이 끝나길 기다리지 않고 즉시 markExpired: 다른 진행 중 요청도 abort, GRAPH_LOGIN_TEXT", async () => {
    const auth = await import("./authState");
    auth.resetAuthForTests();
    const { GRAPH_LOGIN_TEXT } = await import("./graph");
    const states: string[] = [];
    auth.onAuthChange((st) => states.push(st));
    // 다른 화면(리스트 탭)의 멈춘 요청
    const other = new AbortController();
    auth.trackRequest(other);
    let tokens = 0;
    const fetchImpl = async () => new Response(JSON.stringify({ error: { message: "InvalidAuthenticationToken" } }), { status: 401 });
    const c = new GraphClient({ getToken: async () => `t${++tokens}`, fetchImpl, sleep: async () => undefined });
    const err = await c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    expect(err).toBeInstanceOf(GraphError);
    expect((err as GraphError).message).toBe(GRAPH_LOGIN_TEXT);
    expect(tokens).toBe(2); // 첫 토큰 + 강제 새 토큰 한 번
    expect(c.authFailed).toBe(true);
    expect(auth.getAuthState()).toBe("expired");
    expect(states).toEqual(["expired"]);
    expect(other.signal.aborted).toBe(true);
    expect(auth.inflightCount()).toBe(0);
    // 이후 요청은 보내지 않고 바로 로그인 오류
    const again = await c.request("https://graph.microsoft.com/v1.0/y").catch((e) => e);
    expect((again as GraphError).status).toBe(401);
    auth.resetAuthForTests();
  });

  it("진행 중 fetch 는 전역에 등록되고 끝나면 해제된다. 만료 abort 는 재시도하지 않는다", async () => {
    const auth = await import("./authState");
    auth.resetAuthForTests();
    let calls = 0;
    const fetchImpl = (_u: RequestInfo | URL, init?: RequestInit) => {
      calls += 1;
      return new Promise<Response>((_resolve, reject) => init!.signal!.addEventListener("abort", () => reject(init!.signal!.reason)));
    };
    const c = new GraphClient({ getToken: async () => "t", fetchImpl, sleep: async () => undefined });
    const p = c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    for (let i = 0; i < 20 && auth.inflightCount() === 0; i++) await new Promise((r) => setTimeout(r, 1));
    expect(auth.inflightCount()).toBe(1);
    auth.markExpired();
    const err = await p;
    expect((err as GraphError).status).toBe(401);
    expect(calls).toBe(1);
    expect(auth.inflightCount()).toBe(0);
    auth.resetAuthForTests();
  });

  it("시간 초과는 그 요청의 AbortController 를 실제로 abort 하고, 로그인 만료로 바꾸지 않는다", async () => {
    const auth = await import("./authState");
    auth.resetAuthForTests();
    const { graphTimeouts } = await import("./graph");
    const signals: AbortSignal[] = [];
    const fetchImpl = (_u: RequestInfo | URL, init?: RequestInit) => {
      signals.push(init!.signal!);
      return new Promise<Response>((_resolve, reject) => init!.signal!.addEventListener("abort", () => reject(init!.signal!.reason)));
    };
    const c = new GraphClient({ getToken: async () => "t", fetchImpl, sleep: async () => undefined });
    const old = graphTimeouts.requestMs;
    graphTimeouts.requestMs = 20;
    const err = await c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    graphTimeouts.requestMs = old;
    expect((err as GraphError).detail).toBe("timeout");
    expect(signals[0].aborted).toBe(true);
    expect(auth.getAuthState()).toBe("unknown");
    expect(auth.inflightCount()).toBe(0);
  });

  it("토큰이 시간 초과면 같은 클라이언트의 다른 요청도 끊는다(로그인 상태는 그대로)", async () => {
    const auth = await import("./authState");
    auth.resetAuthForTests();
    const { TimeoutError, TOKEN_TIMEOUT_TEXT } = await import("./timeout");
    const c = new GraphClient({ getToken: async () => { throw new TimeoutError(TOKEN_TIMEOUT_TEXT); }, fetchImpl: async () => new Response("{}"), sleep: async () => undefined });
    const err = await c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    expect((err as Error).name).toBe("TimeoutError");
    expect(c.stalled).toBe(true);
    expect(c.isAborted).toBe(true);
    expect(auth.getAuthState()).toBe("unknown");
  });

  it("연결 실패(fetch TypeError)는 만료가 아니다: 재시도 후 '인터넷' 이유, 상태 그대로", async () => {
    const auth = await import("./authState");
    auth.resetAuthForTests();
    const fetchImpl = async () => {
      throw new TypeError("Failed to fetch");
    };
    const c = new GraphClient({ getToken: async () => "t", fetchImpl, sleep: async () => undefined });
    const err = await c.request("https://graph.microsoft.com/v1.0/x").catch((e) => e);
    expect((err as GraphError).status).toBe(0);
    expect((err as GraphError).message).not.toContain("만료");
    expect(auth.getAuthState()).toBe("unknown");
    expect(c.authFailed).toBe(false);
  });
});
