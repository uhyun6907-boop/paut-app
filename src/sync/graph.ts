import type { DriveFile } from "../domain/types";
import { ABORTED_TEXT, TimeoutError, TOKEN_TIMEOUT_TEXT } from "./timeout";
import { AUTH_EXPIRED_TEXT, getAuthState, isLoginError, markExpired, trackRequest } from "./authState";

const GRAPH = "https://graph.microsoft.com/v1.0";

export interface DriveItem {
  id: string;
  name: string;
  /** 검색 결과에서 들어 있는 폴더 경로(예: /drive/root:/첨부 파일). */
  parentReference?: { id?: string; path?: string };
  size?: number;
  folder?: object;
  file?: object;
  lastModifiedDateTime?: string;
}

export function worksheetRangeUrl(itemId: string, worksheetId: string, address: string): string {
  return `${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}/workbook/worksheets/${encodeURIComponent(worksheetId)}/range(address='${address}')`;
}

export function itemContentUrl(itemId: string): string {
  return `${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}/content`;
}

/** 앱은 OneDrive·엑셀에 쓰지 않는다(엑셀 입력은 봇). GET 이 아닌 Graph 요청은 보내기 전에 막는다. */
export class ExcelWriteBlockedError extends Error {
  readonly method: string;
  readonly url: string;
  constructor(method: string, url: string) {
    super("앱은 엑셀에 쓰지 않음");
    this.name = "ExcelWriteBlockedError";
    this.method = method;
    this.url = url;
  }
}

async function bufferedFetch(doFetch: typeof fetch, url: string, init: RequestInit, signal: AbortSignal): Promise<Response> {
  const method = (init.method ?? "GET").toUpperCase();
  if (method !== "GET") throw new ExcelWriteBlockedError(method, url);
  const res = await doFetch(url, { ...init, signal });
  const nullBody = res.status === 204 || res.status === 205 || res.status === 304;
  const body = nullBody ? null : await res.arrayBuffer();
  return new Response(body, { status: res.status, statusText: res.statusText, headers: res.headers });
}

/** 설정 화면(파일 고르기)용 단순 요청. 이것도 전역 inflight 에 등록해 만료 때 끊기고, 시간 제한이 실제로 abort 한다. */
async function graphFetch(url: string, token: string, timeoutMs = graphTimeouts.transferMs): Promise<Response> {
  const headers = new Headers({ Authorization: `Bearer ${token}` });
  const controller = new AbortController();
  const untrack = trackRequest(controller);
  const timer = setTimeout(() => controller.abort(new TimeoutError(GRAPH_TIMEOUT_TEXT)), timeoutMs);
  try {
    return await bufferedFetch(fetch, url, { headers }, controller.signal);
  } catch (error) {
    if (controller.signal.aborted && isLoginError(controller.signal.reason)) throw new GraphError(401, GRAPH_LOGIN_TEXT, "expired");
    if (controller.signal.aborted) throw new TimeoutError(GRAPH_TIMEOUT_TEXT);
    throw error;
  } finally {
    clearTimeout(timer);
    untrack();
  }
}

async function readError(res: Response): Promise<string> {
  const text = await res.text();
  try {
    const json = JSON.parse(text) as { error?: { message?: string } };
    return json.error?.message || text || `${res.status}`;
  } catch {
    return text || `${res.status}`;
  }
}

function childrenUrl(parent: string): string {
  const base = parent === "root" ? `${GRAPH}/me/drive/root` : `${GRAPH}/me/drive/items/${encodeURIComponent(parent)}`;
  return `${base}/children?$top=200&$select=id,name,folder,file,size,lastModifiedDateTime`;
}

/** 파일 고르기에서 숨기는 OneDrive 기본 폴더(문서·첨부 파일 등). 그 안의 파일도 목록·검색에 보이지 않는다. */
const HIDDEN_FOLDERS = ["문서", "documents", "첨부파일", "attachments", "사진", "pictures", "바탕화면", "desktop", "개인중요보관소", "personalvault", "음악", "music", "동영상", "videos"];

function hiddenName(name: string): boolean {
  return HIDDEN_FOLDERS.includes(name.normalize("NFC").replace(/\s+/g, "").toLowerCase());
}

/** 파일 고르기에 보이지 않을 항목: 숨김 폴더 자체, 또는 그 안(경로에 숨김 폴더가 있음)의 파일. */
export function hiddenInPicker(item: DriveItem): boolean {
  if (item.folder && hiddenName(item.name)) return true;
  const path = decodeURIComponent(item.parentReference?.path ?? "").replace(/^\/drive(s\/[^/]+)?\/root:?/, "");
  return path.split("/").some((part) => part && hiddenName(part));
}

/** 파일 고르기 화면의 요청 하나 시간 제한(ms). 한 폴더가 멈춰도 목록 전체가 오래 비어 있지 않게. */
export const PICKER_TIMEOUT_MS = 20_000;

/** 이미 고른 파일과 같은 폴더의 항목(그 파일이 어디에 있든 — 검색·숨김 규칙과 상관없이). */
export async function siblingsOf(token: string, itemId: string, timeoutMs = PICKER_TIMEOUT_MS): Promise<DriveItem[]> {
  const res = await graphFetch(`${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}?$select=id,parentReference`, token, timeoutMs);
  if (!res.ok) throw new Error(await readError(res));
  const meta = (await res.json()) as { parentReference?: { id?: string } };
  return listChildren(token, meta.parentReference?.id || "root", timeoutMs);
}

export async function listChildren(token: string, parentId: string | "root", timeoutMs = PICKER_TIMEOUT_MS): Promise<DriveItem[]> {
  const res = await graphFetch(childrenUrl(parentId), token, timeoutMs);
  if (!res.ok) throw new Error(await readError(res));
  const json = (await res.json()) as { value: DriveItem[] };
  return json.value || [];
}

/**
 * 파일 고르기 첫 목록: 루트와 루트 바로 아래 폴더들의 xlsx(검색 색인과 상관없이 보임) + 검색 결과.
 * OneDrive 검색은 하위 폴더의 파일을 늦게(또는 아예) 돌려주지 않을 때가 있다.
 */
export async function listXlsxFiles(token: string): Promise<DriveItem[]> {
  const queries = ["xlsx", "비파괴", "작업일지", "거래명세"];
  const root = await listChildren(token, "root").catch(() => [] as DriveItem[]);
  const folders = root.filter((item) => item.folder).slice(0, 40);
  const batches = await Promise.all([
    ...folders.map((folder) => listChildren(token, folder.id).catch(() => [] as DriveItem[])),
    ...queries.map((query) => searchDrive(token, query).catch(() => [] as DriveItem[])),
  ]);
  const map = new Map<string, DriveItem>();
  for (const item of [root, ...batches].flat()) {
    if (item.folder) continue;
    if (!item.name.toLowerCase().endsWith(".xlsx")) continue;
    map.set(item.id, item);
  }
  return [...map.values()].sort((a, b) => a.name.localeCompare(b.name, "ko"));
}

/**
 * 이름으로 파일을 찾을 때 차례로 쓸 검색어. 전체 이름, 확장자 뺀 이름, 그리고 이름 속 낱말(두 글자 이상, 긴 것부터).
 * 예: 「02_PAUT 거래명세서 (지성, 드림).xlsx」 → 전체, 「02_PAUT 거래명세서 (지성, 드림)」, 「거래명세서」, 「PAUT」, 「지성」, 「드림」 …
 */
export function searchQueriesFor(name: string): string[] {
  const stem = name.replace(/\.[^.]+$/, "");
  const words = stem
    .split(/[\s()[\]{},_.\-·]+/)
    .filter((w) => w.length >= 2 && !/^\d+$/.test(w))
    .sort((a, b) => b.length - a.length);
  return [...new Set([name, stem, ...words])].slice(0, 6);
}

export async function searchDrive(token: string, query: string, timeoutMs = PICKER_TIMEOUT_MS): Promise<DriveItem[]> {
  const q = query.replace(/'/g, "''");
  const url = `${GRAPH}/me/drive/root/search(q='${encodeURIComponent(q)}')?$top=40&$select=id,name,folder,file,size,parentReference`;
  const res = await graphFetch(url, token, timeoutMs);
  if (!res.ok) throw new Error(await readError(res));
  const json = (await res.json()) as { value: DriveItem[] };
  return json.value || [];
}

export async function downloadItem(token: string, itemId: string): Promise<Uint8Array> {
  const res = await graphFetch(itemContentUrl(itemId), token);
  if (!res.ok) throw new Error(`파일을 받지 못했습니다. ${await readError(res)}`);
  return new Uint8Array(await res.arrayBuffer());
}

export interface GraphSheet {
  id: string;
  name: string;
}

/** Graph 실패. message 는 화면에 그대로 보여 줄 한국어. */
export class GraphError extends Error {
  status: number;
  detail: string;
  constructor(status: number, message: string, detail = "") {
    super(message);
    this.name = "GraphError";
    this.status = status;
    this.detail = detail;
  }
}

/** Graph 가 새로 받은 토큰으로도 401 을 돌려줄 때만 쓰는 문구. 다른 상태 코드에는 절대 쓰지 않는다. */
export const GRAPH_LOGIN_TEXT = `${AUTH_EXPIRED_TEXT}. 설정에서 다시 로그인하세요.`;
/** Graph 요청 하나가 시간 안에 끝나지 않음. */
export const GRAPH_TIMEOUT_TEXT = "OneDrive 응답이 없어(시간 초과) 멈췄습니다. 기록은 대기로 남습니다.";
export { TOKEN_TIMEOUT_TEXT };

/** 저장된 ID 도, 같은 이름도 OneDrive 에 없는 파일. */
export class DriveFileMissing extends GraphError {
  constructor(name: string) {
    super(404, `OneDrive 에서 「${name}」 파일을 찾지 못했어요. 설정에서 파일을 다시 골라 주세요.`);
    this.name = "DriveFileMissing";
  }
}

/** 상태 코드 → 사용자에게 보일 이유. */
export function explainGraphStatus(status: number, detail = ""): string {
  if (status === 0) return "인터넷에 연결되지 않았습니다.";
  if (status === 401) return GRAPH_LOGIN_TEXT;
  if (status === 403) return "이 파일에 쓸 권한이 없습니다.";
  if (status === 404) return "OneDrive에서 파일이나 시트를 찾지 못했습니다(이동·삭제·이름 변경?).";
  if (status === 409 || status === 423) return "PC 엑셀 등에서 파일을 쓰는 중이라 잠겨 있습니다. 엑셀에서 저장하고 닫은 뒤 다시 시도하세요.";
  if (status === 412) return "올리는 사이에 다른 곳에서 파일이 바뀌었습니다. 다시 시도하면 새 내용으로 다시 계산합니다.";
  if (status === 429) return "OneDrive 요청이 많아 잠시 막혔습니다. 잠시 뒤 다시 시도하세요.";
  if (status >= 500) return `OneDrive 서버 오류(${status})입니다. 잠시 뒤 다시 시도하세요.`;
  return detail ? `OneDrive 오류(${status}): ${detail}` : `OneDrive 오류(${status})`;
}

/** 다시 보내면 되는 실패. 401 은 토큰을 새로 받아 다시 보낸다. */
export function isTransientStatus(status: number): boolean {
  return status === 0 || status === 409 || status === 423 || status === 429 || status >= 500;
}

/** 요청 하나(본문까지)의 시간 제한(ms). 넘으면 그 fetch 를 abort 한다. */
export const graphTimeouts = {
  requestMs: 60_000,
  /** 파일 전체 받기·올리기 */
  transferMs: 180_000,
};

export const graphRetry = {
  /** 한 요청을 최대 몇 번 보낼지(첫 시도 포함). */
  attempts: 4,
  /** 첫 대기(ms). 두 배씩 늘린다. Retry-After 가 있으면 그 값을 쓴다. */
  baseMs: 600,
  maxWaitMs: 8000,
};

export interface GraphDeps {
  /** force=true 면 캐시를 무시하고 새로 받는다. */
  getToken: (force: boolean) => Promise<string>;
  fetchImpl?: typeof fetch;
  sleep?: (ms: number) => Promise<void>;
  /** true 면 첫 토큰을 캐시 없이 새로 받는다(로그인 직후·401 뒤 첫 동기화). */
  freshToken?: boolean;
}

interface RequestOptions {
  /** 이 요청의 시간 제한. 없으면 graphTimeouts.requestMs */
  timeoutMs?: number;
}

/**
 * 동기화용 Graph 클라이언트.
 * - 단계(파일)마다 refreshToken() 으로 토큰을 새로 받는다.
 * - 401 이면 토큰을 강제로 새로 받아 한 번 더 보낸다.
 * - 409/423(잠김)·429·5xx·연결 끊김은 잠시 기다렸다 다시 보낸다.
 */
export class GraphClient {
  private token = "";
  private readonly deps: GraphDeps;
  private forceNext: boolean;
  private aborted = false;
  private readonly controllers = new Set<AbortController>();
  private readonly abortWaiters = new Set<(error: Error) => void>();
  /** 테스트·진단용: 보낸 요청 수 */
  requests = 0;
  /** 새로 받은 토큰으로도 401 이었다(로그인이 실제로 끊김). */
  authFailed = false;
  /** 토큰·요청이 시간 안에 끝나지 않았다(응답 없음). 이번 묶음에서는 더 보내지 않는 것이 낫다. */
  stalled = false;

  constructor(deps: GraphDeps) {
    this.deps = deps;
    this.forceNext = !!deps.freshToken;
  }

  /** 진행 중인 요청·토큰 기다림을 모두 끊고, 이후 요청은 바로 실패시킨다(멈춘 동기화 정리). */
  abort(): void {
    if (this.aborted) return;
    this.aborted = true;
    for (const c of this.controllers) c.abort();
    this.controllers.clear();
    const error = new GraphError(0, ABORTED_TEXT, "aborted");
    for (const w of this.abortWaiters) w(error);
    this.abortWaiters.clear();
  }

  get isAborted(): boolean {
    return this.aborted;
  }

  private guard<T>(promise: Promise<T>): Promise<T> {
    if (this.aborted) {
      promise.catch(() => undefined); // 버린 약속의 늦은 실패가 처리 안 된 오류로 남지 않게
      return Promise.reject(new GraphError(0, ABORTED_TEXT, "aborted"));
    }
    return new Promise<T>((resolve, reject) => {
      const onAbort = (error: Error) => reject(error);
      this.abortWaiters.add(onAbort);
      promise.then(
        (v) => {
          this.abortWaiters.delete(onAbort);
          resolve(v);
        },
        (e) => {
          this.abortWaiters.delete(onAbort);
          reject(e);
        },
      );
    });
  }

  async refreshToken(force = false): Promise<void> {
    if (this.aborted) throw new GraphError(0, ABORTED_TEXT, "aborted");
    const fresh = force || this.forceNext;
    this.forceNext = false;
    try {
      this.token = await this.guard(this.deps.getToken(fresh));
    } catch (error) {
      if (isLoginError(error)) this.authFailed = true;
      if (error instanceof TimeoutError || this.aborted) {
        this.stalled = true;
        // 토큰이 응답 없음: 같은 묶음의 다른 요청도 끊는다(로그인 상태는 바꾸지 않음).
        this.abort();
      }
      throw error;
    }
  }

  private sleep(ms: number): Promise<void> {
    if (this.deps.sleep) return this.guard(this.deps.sleep(ms));
    return this.guard(new Promise((resolve) => setTimeout(resolve, ms)));
  }

  /** fetch 하나(본문까지): 시간 제한·만료·abort() 가 모두 같은 AbortController 로 끊는다. */
  private async timedFetch(url: string, init: RequestInit, timeoutMs: number): Promise<Response> {
    if (this.aborted) throw new GraphError(0, ABORTED_TEXT, "aborted");
    const doFetch = this.deps.fetchImpl ?? ((input: RequestInfo | URL, i?: RequestInit) => fetch(input, i));
    const controller = new AbortController();
    this.controllers.add(controller);
    const untrack = trackRequest(controller);
    let timedOut = false;
    const timer = setTimeout(() => {
      timedOut = true;
      controller.abort(new TimeoutError(GRAPH_TIMEOUT_TEXT));
    }, timeoutMs);
    try {
      return await bufferedFetch(doFetch, url, init, controller.signal);
    } catch (error) {
      if (isLoginError(error) || (controller.signal.aborted && isLoginError(controller.signal.reason))) {
        this.authFailed = true;
        throw new GraphError(401, GRAPH_LOGIN_TEXT, "expired");
      }
      if (this.aborted) throw new GraphError(0, ABORTED_TEXT, "aborted");
      if (timedOut) throw new TimeoutError(GRAPH_TIMEOUT_TEXT);
      throw error;
    } finally {
      clearTimeout(timer);
      this.controllers.delete(controller);
      untrack();
    }
  }

  /** 지금 토큰으로 /me 가 되는가(새 토큰으로도 401 일 때, 로그인 만료인지 파일 요청 거부인지 가른다). */
  private async tokenWorks(timeoutMs: number): Promise<boolean> {
    try {
      const res = await this.timedFetch(
        `${GRAPH}/me?$select=id`,
        { method: "GET", headers: { Authorization: `Bearer ${this.token}` } },
        Math.min(timeoutMs, 15_000),
      );
      return res.ok;
    } catch {
      return false;
    }
  }

  async request(url: string, init: RequestInit = {}, options: RequestOptions = {}): Promise<Response> {
    if (this.authFailed && getAuthState() === "expired") throw new GraphError(401, GRAPH_LOGIN_TEXT, "expired");
    if (!this.token || this.forceNext) await this.refreshToken(false);
    const timeoutMs = options.timeoutMs ?? graphTimeouts.requestMs;
    let authRetried = false;
    let lastStatus = 0;
    let lastDetail = "";
    for (let attempt = 1; attempt <= graphRetry.attempts; attempt++) {
      const headers = new Headers(init.headers);
      headers.set("Authorization", `Bearer ${this.token}`);
      let res: Response | null = null;
      try {
        this.requests += 1;
        res = await this.timedFetch(url, { ...init, headers }, timeoutMs);
      } catch (error) {
        if (error instanceof ExcelWriteBlockedError) throw error;
        // 로그인 만료로 끊긴 요청: 다시 보내지 않는다.
        if (error instanceof GraphError && error.detail === "expired") throw error;
        // 시간 초과·중단은 다시 보내지 않는다(같은 요청이 또 멈추면 '보내는 중…'이 몇 분씩 붙잡힌다).
        if (error instanceof TimeoutError || this.aborted) {
          this.stalled = true;
          if (error instanceof GraphError) throw error;
          throw new GraphError(0, GRAPH_TIMEOUT_TEXT, "timeout");
        }
        lastStatus = 0;
        lastDetail = error instanceof Error ? error.message : String(error);
        if (attempt === graphRetry.attempts) break;
        await this.sleep(this.backoff(attempt, null));
        continue;
      }
      if (res.ok) return res;
      lastStatus = res.status;
      lastDetail = await readError(res);
      if (res.status === 401 && !authRetried) {
        authRetried = true;
        await this.refreshToken(true);
        attempt -= 1; // 토큰 갱신은 재시도 횟수에 넣지 않는다.
        continue;
      }
      if (res.status === 401 && (await this.tokenWorks(timeoutMs))) {
        // 같은 토큰으로 /me 는 된다 = 로그인은 살아 있다. 이 파일(항목) 요청만 거부된 것이므로
        // '로그인 필요'로 바꾸지 않고 그 파일의 실패로 보여 준다(로그인 → 다시 로그인 화면 반복 방지).
        console.warn("Graph 401 이지만 /me 는 정상 → 파일 요청 거부로 처리", url, lastDetail);
        throw new GraphError(403, `OneDrive가 이 파일 요청을 거부했습니다(401, 로그인은 정상). ${lastDetail}`.trim(), lastDetail);
      }
      if (res.status === 401) {
        this.authFailed = true;
        console.warn("Graph 401(새 토큰으로도)", lastDetail);
        // 로그인이 실제로 끊김: 동기화가 끝나기를 기다리지 않고 바로 전역 만료 → 진행 중 요청 전부 끊김, 화면은 '로그인 필요'.
        markExpired();
        throw new GraphError(401, GRAPH_LOGIN_TEXT, lastDetail);
      }
      if (!isTransientStatus(res.status) || attempt === graphRetry.attempts) break;
      await this.sleep(this.backoff(attempt, res.headers.get("Retry-After")));
    }
    throw new GraphError(lastStatus, explainGraphStatus(lastStatus, lastDetail), lastDetail);
  }

  private backoff(attempt: number, retryAfter: string | null): number {
    const sec = retryAfter && /^\d+$/.test(retryAfter) ? Number(retryAfter) * 1000 : 0;
    const exp = graphRetry.baseMs * 2 ** (attempt - 1);
    return Math.min(graphRetry.maxWaitMs, Math.max(sec, exp));
  }

  async json<T>(url: string, init: RequestInit = {}, options: RequestOptions = {}): Promise<T> {
    const res = await this.request(url, init, options);
    const text = await res.text();
    return (text ? JSON.parse(text) : {}) as T;
  }

  /**
   * itemId 파일과 같은 폴더에서 name 파일을 찾는다(검색 색인과 상관없음). 이름은 띄어쓰기·대소문자를 무시하고 비교한다.
   * 그래도 없으면 같은 폴더에서 like(이름) 가 참인 xlsx 가 하나뿐일 때 그것. 못 찾으면 null.
   */
  async findSibling(itemId: string, name: string, like?: (name: string) => boolean, anyExtension = false): Promise<DriveItem | null> {
    const meta = await this.json<{ parentReference?: { id?: string } }>(`${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}?$select=id,name,parentReference`);
    const kids = (await this.children(meta.parentReference?.id || "root")).filter((item) => !item.folder);
    const key = (n: string) => n.normalize("NFC").replace(/\s+/g, "").toLowerCase();
    const exact = kids.find((item) => key(item.name) === key(name));
    if (exact) return exact;
    const loose = like ? kids.filter((item) => (anyExtension || item.name.toLowerCase().endsWith(".xlsx")) && like(item.name.normalize("NFC"))) : [];
    return loose.length === 1 ? loose[0] : null;
  }

  async itemMeta(itemId: string): Promise<{ id: string; name: string; eTag?: string }> {
    return this.json(`${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}?$select=id,name,eTag`);
  }

  /**
   * 저장된 항목 ID 로 use 를 부른다. 404 면(OneDrive 가 파일을 다시 올려 ID 가 바뀜) 드라이브 전체에서
   * 이름이 정확히 같은 파일을 찾아 그 ID 로 한 번 더 부른다. 돌려주는 file 의 id 가 바뀌었으면 설정에 남겨야 한다.
   * 찾지 못하면 DriveFileMissing.
   */
  async withFile<T>(file: DriveFile, use: (itemId: string) => Promise<T>): Promise<{ value: T; file: DriveFile }> {
    if (!file.id) {
      // 아직 ID 를 모르는 파일(이름만 아는 기본 파일): 이름으로 바로 찾는다.
      const found = file.name ? await this.findFileByName(file.name) : null;
      if (!found) throw new DriveFileMissing(file.name || "(이름 없음)");
      return { value: await use(found.id), file: { id: found.id, name: found.name } };
    }
    try {
      return { value: await use(file.id), file };
    } catch (error) {
      if (!(error instanceof GraphError) || error.status !== 404) throw error;
      const found = file.name ? await this.findFileByName(file.name) : null;
      if (!found) throw new DriveFileMissing(file.name || file.id);
      return { value: await use(found.id), file: { id: found.id, name: found.name } };
    }
  }

  /**
   * 이름이 정확히 같은 파일(하위 폴더 포함). 여럿이면 가장 최근에 고친 것. 부분 일치는 고르지 않는다.
   * 1) 드라이브 루트에서 경로로 직접 연다(검색 색인과 상관없음).
   * 2) 검색: 전체 이름 → 확장자 뺀 이름 → 이름 속 낱말(예: 「거래명세서」) 순서로, 결과에서 정확히 같은 이름만 고른다.
   *    OneDrive 검색은 괄호·쉼표가 든 전체 이름으로는 아무것도 돌려주지 않을 때가 있어, 낱말 검색까지 해 본다.
   */
  private async findFileByName(name: string): Promise<DriveItem | null> {
    const wanted = name.normalize("NFC");
    const atRoot = await this.itemAtRoot(name);
    if (atRoot && !atRoot.folder && atRoot.name.normalize("NFC") === wanted) return atRoot;
    // 검색 색인과 상관없이 폴더를 직접 훑는다(루트와 그 아래 두 단계).
    const walked = await this.walkFolders(wanted);
    if (walked) return walked;
    for (const query of searchQueriesFor(name)) {
      const hits = (await this.searchAll(query)).filter((item) => !item.folder && item.name.normalize("NFC") === wanted);
      if (hits.length) {
        hits.sort((a, b) => (b.lastModifiedDateTime ?? "").localeCompare(a.lastModifiedDateTime ?? ""));
        return hits[0];
      }
    }
    return null;
  }

  /** 루트부터 폴더를 차례로 열어(최대 두 단계 아래, 폴더 60개까지) 이름이 정확히 같은 파일을 찾는다. */
  private async walkFolders(wanted: string): Promise<DriveItem | null> {
    let level: string[] = ["root"];
    let opened = 0;
    for (let depth = 0; depth < 3 && level.length; depth++) {
      const next: string[] = [];
      for (const parent of level) {
        if (opened >= 60) return null;
        opened += 1;
        const children = await this.children(parent);
        const hit = children.find((item) => !item.folder && item.name.normalize("NFC") === wanted);
        if (hit) return hit;
        next.push(...children.filter((item) => item.folder).map((item) => item.id));
      }
      level = next;
    }
    return null;
  }

  /** 폴더 안 항목(다음 쪽까지). */
  private async children(parent: string): Promise<DriveItem[]> {
    let url: string | undefined = childrenUrl(parent);
    const out: DriveItem[] = [];
    for (let page = 0; url && page < 10; page++) {
      const json: { value?: DriveItem[]; "@odata.nextLink"?: string } = await this.json(url);
      out.push(...(json.value ?? []));
      url = json["@odata.nextLink"];
    }
    return out;
  }

  /** 드라이브 루트의 이 이름 항목. 없으면 null. */
  private async itemAtRoot(name: string): Promise<DriveItem | null> {
    try {
      return await this.json<DriveItem>(`${GRAPH}/me/drive/root:/${encodeURIComponent(name)}?$select=id,name,file,folder,lastModifiedDateTime`);
    } catch (error) {
      if (error instanceof GraphError && (error.status === 404 || error.status === 400)) return null;
      throw error;
    }
  }

  private async searchAll(query: string): Promise<DriveItem[]> {
    const q = encodeURIComponent(query.replace(/'/g, "''"));
    let url: string | undefined = `${GRAPH}/me/drive/root/search(q='${q}')?$top=200&$select=id,name,file,folder,lastModifiedDateTime`;
    const hits: DriveItem[] = [];
    for (let page = 0; url && page < 10; page++) {
      const json: { value?: DriveItem[]; "@odata.nextLink"?: string } = await this.json(url);
      hits.push(...(json.value ?? []));
      url = json["@odata.nextLink"];
    }
    return hits;
  }

  async download(itemId: string): Promise<Uint8Array> {
    const res = await this.request(itemContentUrl(itemId), {}, { timeoutMs: graphTimeouts.transferMs });
    return new Uint8Array(await res.arrayBuffer());
  }

  /** 통합 문서의 시트 목록(세션 없이 읽기). */
  async worksheetsOf(itemId: string): Promise<GraphSheet[]> {
    const json = await this.json<{ value?: GraphSheet[] }>(`${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}/workbook/worksheets?$select=id,name`);
    return json.value ?? [];
  }

  /** 시트에서 쓰인 범위(주소·값·수식). 시트를 만들거나 바꾸지 않는다. */
  async usedRange(itemId: string, sheetId: string): Promise<{ address: string; values: GraphCell[][]; formulas: GraphCell[][] }> {
    const url = `${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}/workbook/worksheets/${encodeURIComponent(sheetId)}/usedRange?$select=address,values,formulas`;
    const json = await this.json<{ address?: string; values?: GraphCell[][]; formulas?: GraphCell[][] }>(url);
    return { address: json.address ?? "", values: json.values ?? [], formulas: json.formulas ?? json.values ?? [] };
  }

  /**
   * 값이 있는 칸의 범위 주소만(값·수식은 받지 않음). 서식만 있는 칸은 넣지 않는다(valuesOnly).
   * 실제 리스트 시트는 서식이 65536행까지 있어 usedRange 전체(값+수식)는 수백만 칸이라 아이폰에서 끝나지 않는다.
   */
  async valuesExtent(itemId: string, sheetId: string): Promise<string> {
    const url = `${GRAPH}/me/drive/items/${encodeURIComponent(itemId)}/workbook/worksheets/${encodeURIComponent(sheetId)}/usedRange(valuesOnly=true)?$select=address`;
    const json = await this.json<{ address?: string }>(url);
    return json.address ?? "";
  }

  /**
   * 주어진 범위 안에서 값이 있는 칸의 범위 주소만(값은 받지 않음). 예: E1:G20000 → 'Sheet'!E4:G439.
   * 시트 전체 usedRange 와 달리 미리 채워 둔 순번(A)·비고 열 등은 보지 않아 실제 기록이 끝나는 행을 싸게 알 수 있다.
   */
  async rangeValuesExtent(itemId: string, sheetId: string, address: string): Promise<string> {
    const json = await this.json<{ address?: string }>(worksheetRangeUrl(itemId, sheetId, address) + "/usedRange(valuesOnly=true)?$select=address");
    return json.address ?? "";
  }

  /** 범위의 값·수식(세션 없이 읽기). */
  async readRangeCells(itemId: string, sheetId: string, address: string): Promise<{ values: GraphCell[][]; formulas: GraphCell[][] }> {
    const json = await this.json<{ values?: GraphCell[][]; formulas?: GraphCell[][] }>(worksheetRangeUrl(itemId, sheetId, address) + "?$select=values,formulas");
    return { values: json.values ?? [], formulas: json.formulas ?? json.values ?? [] };
  }

  async readRange(itemId: string, sheetId: string, address: string): Promise<GraphCell[][]> {
    const json = await this.json<{ values?: GraphCell[][] }>(worksheetRangeUrl(itemId, sheetId, address) + "?$select=values");
    return json.values ?? [];
  }
}

export type GraphCell = string | number | null;
