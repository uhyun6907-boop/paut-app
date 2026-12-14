import { useEffect, useMemo, useRef, useState } from "react";
import { isRemovedSite } from "../domain/mapping";
import { LIST_BOOK_LABEL } from "../domain/types";
import { duplicateAppRows, duplicateRowsText, isDateCol, liveTarget, loadLiveList, type LiveRow, type LiveTable } from "../excel/liveList";
import { fileOf } from "../excel/engine";
import { CACHE_STALE_TEXT, REFRESHING_TEXT, openList, savedAtText, type CacheSlot, type ListView } from "./listLoad";
import { FilterPanel, FilterBar } from "./ListFilterPanel";
import { applyFilters, type ListFilters } from "./listFilter";
import { ALL_MONTHS, filterByMonth, monthChipLabel, monthsOfRows } from "./listMonth";
import { MODE_LABEL, ROW_PAGE, gridText, verdictOf, visibleColumns, type ColumnMode } from "./listLayout";

const MODE_KEY = "paut-list-columns";
function readMode(): ColumnMode {
  try {
    return localStorage.getItem(MODE_KEY) === "all" ? "all" : "key";
  } catch {
    return "key";
  }
}
import { BOT_EDITS_TEXT, getState, graphReadOk, liveListClient, pullFromList, rememberFile, signIn, useSession } from "../store/session";
import { GRAPH_TIMEOUT_TEXT, GraphError, type GraphClient } from "../sync/graph";
import { isLoginError, isLoginFailureText } from "../sync/authState";
import { ABORTED_TEXT, isTimeoutLike, TOKEN_TIMEOUT_TEXT, withTimeout } from "../sync/timeout";

/** 리스트 한 번 읽기 전체 시간 제한(ms). 넘으면 요청을 끊고 안내한다('읽는 중…'에 붙잡히지 않게). */
export const LIST_LOAD_MS = 90_000;
/** 로그인이 만료됐거나 필요할 때. 이 문구일 때 화면에 '다시 로그인' 버튼이 보인다. */
export const LIST_LOGIN_TEXT = "Microsoft 로그인 필요 — 로그인이 만료되어 OneDrive 검사리스트를 읽지 못했습니다. 아래 '다시 로그인'을 누르세요.";
export const LIST_TIMEOUT_TEXT = "OneDrive 응답이 없어(시간 초과) 리스트를 읽지 못했습니다. 인터넷 연결을 확인하고 '새로 불러오기'를 누르세요.";

/** 리스트 탭 오류 → 화면 문구(한국어). 로그인·시간 초과·Graph 실제 이유를 구분한다. */
export function listErrorText(error: unknown): string {
  if (isLoginError(error)) return LIST_LOGIN_TEXT;
  if (error instanceof GraphError && (error.status === 401 || error.detail === "expired")) return LIST_LOGIN_TEXT;
  if (error instanceof Error && isLoginFailureText(error.message)) return LIST_LOGIN_TEXT;
  if (isTimeoutLike(error)) return LIST_TIMEOUT_TEXT;
  if (error instanceof GraphError) {
    if (error.detail === "timeout" || error.detail === "aborted" || error.message === GRAPH_TIMEOUT_TEXT || error.message === ABORTED_TEXT) return LIST_TIMEOUT_TEXT;
    return `검사리스트를 읽지 못했습니다 — ${error.message}`;
  }
  if (error instanceof Error && error.message) {
    if (error.message === TOKEN_TIMEOUT_TEXT) return LIST_TIMEOUT_TEXT;
    return `검사리스트를 읽지 못했습니다 — ${error.message}`;
  }
  return "검사리스트를 읽지 못했습니다.";
}

/** 클라이언트를 만들고 시간 제한 안에 읽는다. 실패는 문구로 돌려준다(던지지 않음). */
export async function readLiveList(
  site: string,
  opts: { timeoutMs?: number; client?: GraphClient; onClient?: (client: GraphClient) => void } = {},
): Promise<{ ok: true; table: LiveTable } | { ok: false; message: string }> {
  const timeoutMs = opts.timeoutMs ?? LIST_LOAD_MS;
  if (!site) return { ok: false, message: "현장이 없습니다." };
  const { client, reason } = opts.client ? { client: opts.client, reason: "" } : liveListClient();
  if (!client) return { ok: false, message: reason };
  opts.onClient?.(client);
  try {
    const live = getState();
    const res = await withTimeout(loadLiveList(client, live.config, site, live.records), timeoutMs, LIST_TIMEOUT_TEXT);
    if (res.ok) {
      graphReadOk();
      await rememberFile(res.table.book, { id: res.table.itemId, name: res.table.fileName });
      await pullFromList(res.table, site);
      return res;
    }
    return { ok: false, message: isLoginFailureText(res.message) ? LIST_LOGIN_TEXT : res.message || "검사리스트를 읽지 못했습니다." };
  } catch (error) {
    client.abort();
    return { ok: false, message: listErrorText(error) };
  }
}

function SheetGrid(props: { shown: LiveRow[]; cols: { col: string; title: string }[] }) {
  const { shown, cols } = props;
  return (
    <div className="xg-wrap">
      <table className="xg">
        <thead>
          <tr>
            <th className="xg-rn" scope="col" aria-label="행" />
            {cols.map(({ col, title }) => (
              <th key={col} scope="col" className={`xg-h c-${col}`}>{title}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {shown.map((row) => (
            <tr key={row.row}>
              <th scope="row" className="xg-rn">{row.row}</th>
              {cols.map(({ col }) => {
                const cell = row.cells.find((c) => c.col === col)!;
                const verdict = col === "P" ? verdictOf(row) : "";
                const cls = [`c-${col}`, typeof cell.value === "number" && !isDateCol(col) ? "num" : "", verdict ? `v-${verdict}` : ""].filter(Boolean);
                return <td key={col} className={cls.join(" ")}>{gridText(cell)}</td>;
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

/** 리스트 본문: 걸러진 행 전체를 엑셀 같은 표 하나로(시트 행 순서, 날짜로 묶지 않음), limit 행까지. 읽기만 한다. */
export function ListSheet(props: { rows: LiveRow[]; limit: number; cols: { col: string; title: string }[]; onEdit: () => void; onMore: () => void }) {
  const { rows, limit, cols, onEdit, onMore } = props;
  return (
    <section className="lc-sheet">
      <div className="lc-bar">
        <span>읽기 전용</span>
        <button className="btn small" type="button" onClick={onEdit}>수정</button>
      </div>
      <SheetGrid shown={rows.slice(0, limit)} cols={cols} />
      {rows.length > limit && (
        <button type="button" className="btn block lc-more" onClick={onMore}>
          더 보기 ({(rows.length - limit).toLocaleString("ko-KR")}행 남음)
        </button>
      )}
    </section>
  );
}

/** 세 번째 탭: 현장별 OneDrive 검사리스트 시트를 그대로 보여 준다(읽기만. 엑셀 입력은 봇). */
export function ListScreen() {
  const session = useSession();
  const sites = useMemo(() => {
    const names = session.config.mappings.map((m) => m.site).filter((s) => !isRemovedSite(s));
    for (const rec of session.records) if (rec.site && !names.includes(rec.site) && !isRemovedSite(rec.site)) names.push(rec.site);
    return names;
  }, [session.config.mappings, session.records]);
  const [site, setSite] = useState(sites.includes(session.meta.lastSite) ? session.meta.lastSite : sites[0] ?? "");
  const [view, setView] = useState<ListView>({ status: "loading" });
  /** 같은 앱 ID(Y)가 두 줄 이상(엑셀에서 앱 행을 Y 째로 복사함) — 앱과 엑셀이 어긋나는 원인이라 위에 알린다. */
  const duplicates = useMemo(() => (view.status === "ok" ? duplicateAppRows(view.table.rows) : []), [view]);
  const [note, setNote] = useState("");
  const [filters, setFilters] = useState<ListFilters>({});
  /** 월별 보기: "" = 아직 안 고름(가장 최근 달), "all" = 전체 */
  const [month, setMonth] = useState<string>("");
  const [filterCol, setFilterCol] = useState<string | null>(null);
  const [mode, setMode] = useState<ColumnMode>(readMode);
  const [limit, setLimit] = useState(ROW_PAGE);
  function chooseMode(next: ColumnMode): void {
    setMode(next);
    try { localStorage.setItem(MODE_KEY, next); } catch { /* 저장 불가 */ }
  }
  const loadNo = useRef(0);
  const clientRef = useRef<GraphClient | null>(null);
  const viewRef = useRef(view);
  viewRef.current = view;
  const expired = session.config.syncMode === "graph" && (session.auth === "expired" || session.auth === "signedOut");
  const target = site ? liveTarget(site, session.records) : null;
  const slot: CacheSlot | null = target
    ? { book: target.book, fileId: fileOf(session.config, target.book)?.id ?? "", sheetName: target.sheetName }
    : null;

  /** keep: 같은 현장 새로 불러오기 — 지금 표를 그대로 둔 채 뒤에서 읽는다. */
  async function load(keep = false): Promise<void> {
    const no = ++loadNo.current;
    const current = keep && viewRef.current.status === "ok" ? viewRef.current.table : null;
    await openList({
      slot,
      current,
      alive: () => no === loadNo.current,
      show: (v) => {
        if (no === loadNo.current) setView(v);
      },
      read: async () => {
        const res = await readLiveList(site, { onClient: (c) => (clientRef.current = c) });
        if (no === loadNo.current) clientRef.current = null;
        return res;
      },
    });
  }

  // 현장·로그인 상태가 바뀔 때만 다시 읽는다(기록이 바뀔 때마다 OneDrive 를 부르지 않는다).
  // 현장이 바뀌면 열 필터도 비운다(열 값이 다르다).
  const lastSite = useRef(site);
  useEffect(() => {
    setNote("");
    const siteChanged = lastSite.current !== site;
    lastSite.current = site;
    if (siteChanged) {
      setLimit(ROW_PAGE);
      setFilters({});
      setFilterCol(null);
      setMonth("");
    }
    void load(!siteChanged && viewRef.current.status === "ok");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [site, session.account, session.config.syncMode]);

  // 읽는 도중 로그인이 만료되면 '읽는 중…'·'업데이트 중'에 남지 않는다: 요청을 끊고 바로 로그인 안내(보이던 표는 그대로).
  useEffect(() => {
    if (!expired) return;
    setView((v) => {
      if (v.status === "loading") {
        loadNo.current += 1;
        clientRef.current?.abort();
        clientRef.current = null;
        return { status: "error", message: LIST_LOGIN_TEXT };
      }
      if (v.status === "ok" && v.refreshing) {
        loadNo.current += 1;
        clientRef.current?.abort();
        clientRef.current = null;
        return { ...v, refreshing: false, staleError: LIST_LOGIN_TEXT };
      }
      return v;
    });
  }, [expired]);

  const table = view.status === "ok" ? view.table : null;
  const months = useMemo(() => (table ? monthsOfRows(table.rows) : []), [table]);
  const ym = month || months[0]?.ym || ALL_MONTHS;
  const monthRows = useMemo(() => (table ? filterByMonth(table.rows, ym) : []), [table, ym]);
  const shownRows = useMemo(() => applyFilters(monthRows, filters), [monthRows, filters]);
  useEffect(() => setLimit(ROW_PAGE), [filters, ym]);
  const cols = useMemo(() => (table ? visibleColumns(table.header, mode) : []), [table, mode]);
  const loginStale = view.status === "ok" && view.staleError === LIST_LOGIN_TEXT;

  return (
    <div className="list-screen">
      <div className="card">
        <div className="k" style={{ marginBottom: 6 }}>현장</div>
        <select className="site-select" value={site} onChange={(e) => setSite(e.target.value)}>
          {sites.map((name) => (
            <option key={name} value={name}>{name}</option>
          ))}
        </select>
        {target && (
          <p className="nav-hint">
            {LIST_BOOK_LABEL[target.book]} · 시트 「{target.sheetName}」 · OneDrive 에서 바로 읽음. 시트 행 순서 그대로 보입니다. 엑셀 입력은 봇이 합니다.
          </p>
        )}
        {view.status === "ok" && duplicates.length > 0 && <div className="warn">{duplicateRowsText(view.table.sheetName, duplicates)}</div>}
        <button className="btn block" type="button" disabled={view.status === "loading" || (view.status === "ok" && view.refreshing)} onClick={() => void load(view.status === "ok")}>
          {view.status === "loading" ? "읽는 중…" : view.status === "ok" && view.refreshing ? REFRESHING_TEXT : "새로 불러오기"}
        </button>
      </div>

      {view.status === "ok" && (view.refreshing || view.staleError) && (
        <div className={`list-refresh${view.staleError ? " stale" : ""}`} role="status">
          {view.refreshing ? (
            <>
              <span className="spin" aria-hidden="true" />
              {REFRESHING_TEXT}
              {view.fromCache && view.savedAt ? ` · 캐시 ${savedAtText(view.savedAt)}` : ""}
            </>
          ) : (
            <>
              {view.fromCache ? CACHE_STALE_TEXT : "갱신 실패 · 이전 내용 표시 중"}
              {view.savedAt ? ` (${savedAtText(view.savedAt)})` : ""}
              {view.staleError && view.staleError !== LIST_LOGIN_TEXT ? <small>{view.staleError}</small> : null}
            </>
          )}
        </div>
      )}
      {loginStale && (
        <button className="btn primary block" type="button" disabled={!session.online} onClick={() => void signIn()}>다시 로그인</button>
      )}

      {note && <div className="nav-hint" role="status">{note}</div>}

      {view.status === "loading" && <div className="empty-note" role="status">OneDrive 에서 {target ? `「${target.sheetName.trim()}」 시트를` : "검사리스트를"} 읽는 중…</div>}
      {view.status === "error" && <div className="empty-note list-error" role="alert">{view.message || "검사리스트를 읽지 못했습니다."}</div>}
      {view.status === "error" && view.message === LIST_LOGIN_TEXT && (
        <button className="btn primary block" type="button" disabled={!session.online} onClick={() => void signIn()}>다시 로그인</button>
      )}
      {table && (
        table.rows.length === 0 ? (
          <div className="empty-note">「{table.sheetName}」 시트에 행이 없습니다.</div>
        ) : (
          <>
            <div className="lc-mode" role="group" aria-label="보이는 열">
              {(["key", "all"] as const).map((m) => (
                <button key={m} type="button" className={`chip${mode === m ? " on" : ""}`} aria-pressed={mode === m} onClick={() => chooseMode(m)}>
                  {MODE_LABEL[m]}
                </button>
              ))}
            </div>
            {months.length > 0 && (
              <div className="lc-months" role="tablist" aria-label="달 고르기">
                {[...months.map((m) => m.ym), ALL_MONTHS].map((m) => (
                  <button key={m} type="button" role="tab" aria-selected={ym === m} className={`chip${ym === m ? " on" : ""}`} onClick={() => setMonth(m)}>
                    {monthChipLabel(m)}
                    <small> {m === ALL_MONTHS ? table.rows.length : months.find((x) => x.ym === m)?.count}</small>
                  </button>
                ))}
              </div>
            )}
            <FilterBar
              header={table.header}
              filters={filters}
              shown={shownRows.length}
              total={monthRows.length}
              onOpen={(col) => setFilterCol(col)}
              onClearAll={() => {
                setFilters({});
                setFilterCol(null);
              }}
            />
            {filterCol && (
              <FilterPanel
                col={filterCol}
                title={table.header.find((h) => h.col === filterCol)?.title || filterCol}
                rows={monthRows}
                filters={filters}
                onChange={setFilters}
                onClose={() => setFilterCol(null)}
              />
            )}
            {shownRows.length === 0 ? (
              <div className="empty-note">필터에 맞는 행이 없습니다.</div>
            ) : (
              <>
                <ListSheet rows={shownRows} limit={limit} cols={cols} onEdit={() => setNote(BOT_EDITS_TEXT)} onMore={() => setLimit(limit + ROW_PAGE)} />
                <div className="lc-end" />
              </>
            )}
          </>
        )
      )}
    </div>
  );
}
