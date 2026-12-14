import { useEffect, useMemo, useRef, useState } from "react";
import { iljiText, loadIlji, rowStaff, type IljiCell, type IljiTable } from "../excel/liveIlji";
import { adoptIljiDays, BOT_EDITS_TEXT, getState, graphReadOk, liveListClient, rememberFile, signIn, useSession } from "../store/session";
import { GraphError } from "../sync/graph";
import { isLoginError } from "../sync/authState";
import { isTimeoutLike } from "../sync/timeout";

export const ILJI_LOGIN_TEXT = "Microsoft 로그인 필요 — 로그인이 만료되어 OneDrive 작업일지를 읽지 못했습니다. 아래 '다시 로그인'을 누르세요.";

function iljiErrorText(error: unknown): string {
  if (isLoginError(error) || (error instanceof GraphError && error.status === 401)) return ILJI_LOGIN_TEXT;
  if (isTimeoutLike(error)) return "OneDrive 응답이 없어(시간 초과) 작업일지를 읽지 못했습니다. 인터넷 연결을 확인하고 '새로 불러오기'를 누르세요.";
  return `작업일지 — ${error instanceof Error ? error.message : String(error)}`;
}

type IljiView = { status: "loading" } | { status: "error"; message: string } | { status: "ok"; table: IljiTable };

export function monthLabel(month: string): string {
  const [y, m] = month.split("-");
  return `${y.slice(2)}년 ${Number(m)}월`;
}

export function defaultMonth(table: IljiTable, workDate: string): string {
  const want = workDate.slice(0, 7);
  return table.months.includes(want) ? want : table.months.at(-1) ?? "";
}

export function IljiGrid(props: { table: IljiTable; month: string }) {
  const { table, month } = props;
  const rows = table.rows.filter((r) => r.month === month);
  const shown = new Set(rows.map((r) => r.row));
  const visibleSpan = (cell: IljiCell) => {
    let n = 0;
    while (n < (cell.span?.rows ?? 1) && shown.has(cell.row + n)) n++;
    return n;
  };
  return (
    <div className="xg-wrap">
      <table className="xg ilji">
        <thead>
          {table.head.map((cells, i) => (
            <tr key={i}>
              {i === 0 && <th className="xg-rn" scope="col" rowSpan={2} aria-label="행" />}
              {cells.map((h) => (
                <th key={h.col} scope="col" className={`xg-h c-${h.col}`} rowSpan={h.rowSpan} colSpan={h.colSpan}>{h.text}</th>
              ))}
            </tr>
          ))}
        </thead>
        <tbody>
          {rows.map((row) => (
            <tr key={row.row} className={row.date ? "day" : "cont"}>
              <th scope="row" className="xg-rn">{row.row}</th>
              {row.cells.map((cell) => {
                if (cell.coveredBy && shown.has(Number(cell.coveredBy.replace(/^[A-Z]+/, "")))) return null;
                const text = iljiText(cell);
                const span = cell.span ? { rowSpan: visibleSpan(cell), colSpan: cell.span.cols } : {};
                const cls = [`c-${cell.col}`, `k-${cell.kind}`, typeof cell.value === "number" && cell.kind !== "date" && cell.kind !== "time" ? "num" : "", cell.lock === "excluded" ? "ex" : ""].filter(Boolean);
                return <td key={cell.col} className={cls.join(" ")} {...span}>{text}</td>;
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

/** 두 번째 탭 「근무일지」: OneDrive 작업일지를 달별로 엑셀처럼 보여 준다(읽기만. 엑셀 입력은 봇). */
export function IljiScreen() {
  const session = useSession();
  const [view, setView] = useState<IljiView>({ status: "loading" });
  const [month, setMonth] = useState("");
  const [note, setNote] = useState("");
  const loadNo = useRef(0);

  async function load(keepMonth: boolean): Promise<void> {
    const no = ++loadNo.current;
    const { client, reason } = liveListClient();
    if (!client) {
      setView({ status: "error", message: reason });
      return;
    }
    if (!keepMonth) setView({ status: "loading" });
    try {
      const res = await loadIlji(client, getState().config);
      if (no !== loadNo.current) return;
      if (!res.ok) {
        setView({ status: "error", message: res.message });
        return;
      }
      graphReadOk();
      if (res.table.file.id !== getState().config.files.ilji?.id) await rememberFile("ilji", res.table.file);
      setView({ status: "ok", table: res.table });
      // 입력 탭 「날짜별 기록」이 엑셀의 그날 검사자·시간을 바로 쓰게(PC 엑셀에서 고친 것 포함).
      void adoptIljiDays(res.table.rows.filter((r) => r.date).map((r) => ({ date: r.date, ...rowStaff(res.table, r) })));
      setMonth((m) => (keepMonth && res.table.months.includes(m) ? m : defaultMonth(res.table, getState().meta.workDate)));
    } catch (error) {
      if (no === loadNo.current) setView({ status: "error", message: iljiErrorText(error) });
    }
  }

  useEffect(() => {
    void load(false);
  }, []);

  const table = view.status === "ok" ? view.table : null;
  const at = table ? table.months.indexOf(month) : -1;
  const dayCount = useMemo(() => (table ? table.rows.filter((r) => r.month === month && r.date).length : 0), [table, month]);

  return (
    <div className="ilji-screen">
      <div className="ilji-bar">
        <button className="btn small" type="button" aria-label="이전 달" disabled={!table || at <= 0} onClick={() => table && setMonth(table.months[at - 1])}>‹</button>
        <select className="chip chip-select ilji-month" aria-label="달" value={month} disabled={!table} onChange={(e) => setMonth(e.target.value)}>
          {(table?.months ?? []).map((m) => (
            <option key={m} value={m}>{monthLabel(m)}</option>
          ))}
        </select>
        <button className="btn small" type="button" aria-label="다음 달" disabled={!table || at < 0 || at >= table.months.length - 1} onClick={() => table && setMonth(table.months[at + 1])}>›</button>
        <button className="btn small" type="button" disabled={view.status === "loading"} onClick={() => void load(true)}>새로 불러오기</button>
        <button className="btn small" type="button" disabled={!table} onClick={() => setNote(BOT_EDITS_TEXT)}>수정</button>
      </div>
      {table && (
        <p className="ilji-hint">
          {table.file.name} · 「{table.sheetName.trim()}」 · {dayCount}일 · 읽기 전용
        </p>
      )}
      {note && <div className="nav-hint" role="status">{note}</div>}
      {view.status === "loading" && <div className="empty-note" role="status">OneDrive 에서 작업일지를 읽는 중…</div>}
      {view.status === "error" && <div className="empty-note list-error" role="alert">{view.message}</div>}
      {view.status === "error" && view.message === ILJI_LOGIN_TEXT && (
        <button className="btn primary block" type="button" disabled={!session.online} onClick={() => void signIn()}>다시 로그인</button>
      )}
      {table && (
        <IljiGrid table={table} month={month} />
      )}
      <div className="lc-end" />
    </div>
  );
}
