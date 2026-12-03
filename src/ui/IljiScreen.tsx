import { useCallback, useEffect, useMemo, useRef, useState, type KeyboardEvent } from "react";
import { iljiInput, iljiText, loadIlji, planIljiEdit, rowStaff, writeIljiCell, LOCK_TEXT, type IljiCell, type IljiEditPlan, type IljiTable } from "../excel/liveIlji";
import { LiveConflictError } from "../excel/liveList";
import { columnIndex } from "../excel/ooxml";
import { adoptIljiDayStaff, adoptIljiDays, getState, graphReadOk, liveListClient, rememberFile, signIn, useSession } from "../store/session";
import { cachedRead } from "../excel/readCache";
import { GraphError, type GraphClient } from "../sync/graph";
import { excelWritesAllowed } from "../sync/excelGate";
import { isLoginError } from "../sync/authState";
import { isTimeoutLike } from "../sync/timeout";

export const ILJI_LOGIN_TEXT = "Microsoft 로그인 필요 — 로그인이 만료되어 OneDrive 작업일지를 읽지 못했습니다. 아래 '다시 로그인'을 누르세요.";

function iljiErrorText(error: unknown): string {
  if (isLoginError(error) || (error instanceof GraphError && error.status === 401)) return ILJI_LOGIN_TEXT;
  if (isTimeoutLike(error)) return "OneDrive 응답이 없어(시간 초과) 작업일지를 읽거나 쓰지 못했습니다. 인터넷 연결을 확인하고 '새로 불러오기'를 누르세요.";
  return `작업일지 — ${error instanceof Error ? error.message : String(error)}`;
}

type IljiView = { status: "loading" } | { status: "error"; message: string } | { status: "ok"; table: IljiTable };

export interface IljiEdit {
  cell: IljiCell;
  text: string;
}

export function monthLabel(month: string): string {
  const [y, m] = month.split("-");
  return `${y.slice(2)}년 ${Number(m)}월`;
}

export function defaultMonth(table: IljiTable, workDate: string): string {
  const want = workDate.slice(0, 7);
  return table.months.includes(want) ? want : table.months.at(-1) ?? "";
}

export function columnTitle(table: IljiTable, col: string): string {
  if (col === table.staff.start) return "근무 시작";
  if (col === table.staff.end) return "근무 종료";
  const at = columnIndex(col);
  const top = table.head[0].find((h) => columnIndex(h.col) <= at && at < columnIndex(h.col) + h.colSpan)?.text ?? "";
  const sub = table.head[1].find((h) => h.col === col)?.text ?? "";
  return [top, sub].filter(Boolean).join(" ") || col;
}

export const confirmText = (table: IljiTable, plan: IljiEditPlan) =>
  `${plan.cell.address} (${columnTitle(table, plan.cell.col)})\n${plan.before} → ${plan.after}\n작업일지(${table.file.name})에 바로 씁니다. 바꿀까요?`;

export type SaveResult = { done: false; note: string; conflict?: boolean } | { done: true; note: string; table: IljiTable };

/**
 * 칸 하나 저장: 확인(전 → 후)을 받은 뒤 쓰고 다시 읽어 확인한다. 날짜 행의 구분·검사자·근무시간이면 앱의 그날 값도 엑셀에 맞춘다.
 * 돌려주는 table 은 그 칸만 새 값으로 바꾼 사본.
 */
export async function saveIljiEdit(client: GraphClient, table: IljiTable, edit: IljiEdit, confirm: (text: string) => boolean): Promise<SaveResult> {
  let plan: IljiEditPlan;
  try {
    plan = planIljiEdit(table, edit.cell, edit.text);
  } catch (error) {
    return { done: false, note: error instanceof Error ? error.message : String(error) };
  }
  if (!confirm(confirmText(table, plan))) return { done: false, note: "" };
  let written: Awaited<ReturnType<typeof writeIljiCell>>;
  try {
    written = await writeIljiCell(client, table, plan);
  } catch (error) {
    if (error instanceof LiveConflictError) return { done: false, note: error.message, conflict: true };
    return { done: false, note: iljiErrorText(error) };
  }
  if (written.file.id !== table.file.id) await rememberFile("ilji", written.file);
  const rows = table.rows.map((row) =>
    row.row !== plan.cell.row ? row : { ...row, cells: row.cells.map((c) => (c.address === plan.cell.address ? { ...c, value: written.value } : c)) },
  );
  const next: IljiTable = { ...table, file: written.file, rows };
  const row = rows.find((r) => r.row === plan.cell.row)!;
  const staffCols = ["C", table.staff.insp1, table.staff.insp2, table.staff.start, table.staff.end];
  const synced = !!row.date && staffCols.includes(plan.cell.col);
  if (synced) await adoptIljiDayStaff(row.date, rowStaff(next, row));
  return { done: true, note: `${plan.cell.address} 저장됨 (${plan.before} → ${plan.after}) · 엑셀 다시 읽어 확인함${synced ? " · 앱의 그날 검사자·시간도 맞춤" : ""}`, table: next };
}

/**
 * 여러 칸을 한 번에 저장: 고친 칸을 모두 보여 주고 확인 한 번 → 차례로 쓰고 다시 읽어 확인한다.
 * 바뀐 것이 없는 칸·고칠 수 없는 칸은 빼고 알려 준다. 중간에 실패하면 거기서 멈추고 쓴 칸까지만 남는다.
 */
export async function saveIljiEdits(client: GraphClient, table: IljiTable, edits: IljiEdit[], confirm: (text: string) => boolean): Promise<SaveResult> {
  const plans: IljiEditPlan[] = [];
  const skipped: string[] = [];
  for (const edit of edits) {
    try {
      plans.push(planIljiEdit(table, edit.cell, edit.text));
    } catch (error) {
      skipped.push(error instanceof Error ? error.message : String(error));
    }
  }
  if (!plans.length) return { done: false, note: skipped.join(" · ") || "바뀐 칸이 없습니다." };
  const lines = plans.map((p) => `${p.cell.address} ${columnTitle(table, p.cell.col)}: ${p.before} → ${p.after}`);
  if (!confirm(`${plans.length}칸을 작업일지(${table.file.name})에 바로 씁니다. 바꿀까요?\n\n${lines.join("\n")}${skipped.length ? `\n\n빼는 칸: ${skipped.join(" · ")}` : ""}`)) {
    return { done: false, note: "" };
  }
  let next = table;
  let wrote = 0;
  for (const plan of plans) {
    let written: Awaited<ReturnType<typeof writeIljiCell>>;
    try {
      written = await writeIljiCell(client, next, plan);
    } catch (error) {
      const why = error instanceof LiveConflictError ? error.message : iljiErrorText(error);
      return { done: false, note: `${wrote}칸 저장 뒤 ${plan.cell.address} 에서 멈춤 — ${why}`, conflict: true };
    }
    if (written.file.id !== next.file.id) await rememberFile("ilji", written.file);
    const rows = next.rows.map((row) =>
      row.row !== plan.cell.row ? row : { ...row, cells: row.cells.map((c) => (c.address === plan.cell.address ? { ...c, value: written.value } : c)) },
    );
    next = { ...next, file: written.file, rows };
    wrote += 1;
  }
  // 날짜 행의 구분·검사자·근무시간을 고쳤으면 앱의 그날 값도 엑셀에 맞춘다.
  const staffCols = ["C", table.staff.insp1, table.staff.insp2, table.staff.start, table.staff.end];
  const touched = new Set(plans.filter((p) => staffCols.includes(p.cell.col)).map((p) => p.cell.row));
  let synced = false;
  for (const r of touched) {
    const row = next.rows.find((x) => x.row === r);
    if (!row?.date) continue;
    await adoptIljiDayStaff(row.date, rowStaff(next, row));
    synced = true;
  }
  return {
    done: true,
    note: `${wrote}칸 저장됨 · 엑셀 다시 읽어 확인함${synced ? " · 앱의 그날 검사자·시간도 맞춤" : ""}${skipped.length ? ` · 뺀 칸: ${skipped.join(" · ")}` : ""}`,
    table: next,
  };
}

function keepInside(el: HTMLDivElement | null): void {
  const wrap = el?.closest(".xg-wrap")?.getBoundingClientRect();
  const anchor = el?.parentElement?.getBoundingClientRect();
  if (!el || !wrap || !anchor) return;
  el.classList.toggle("end", anchor.left + el.offsetWidth > wrap.right && anchor.right - el.offsetWidth >= wrap.left);
  el.classList.toggle("up", anchor.bottom + el.offsetHeight > wrap.bottom && anchor.top - el.offsetHeight >= wrap.top);
  el.querySelector<HTMLElement>("input, select")?.focus({ preventScroll: true });
}

function IljiEditor(props: { title: string; edit: IljiEdit; busy: boolean; onText: (text: string) => void; onSave: () => void; onCancel: () => void }) {
  const { title, edit, busy, onText, onSave, onCancel } = props;
  const place = useCallback(keepInside, []);
  const { kind, address } = edit.cell;
  const label = `${address} ${title} 값`;
  const keys = (e: KeyboardEvent) => {
    if (e.key === "Enter") onSave();
    if (e.key === "Escape") onCancel();
  };
  return (
    <div className="xg-pop" ref={place} role="dialog" aria-label={`${address} 고치기`}>
      <div className="xg-pop-title">{address} · {title}</div>
      {kind === "dayType" ? (
        <select className="field-input" value={edit.text} aria-label={label} onChange={(e) => onText(e.target.value)}>
          {["평일", "공휴일", ""].map((v) => (
            <option key={v} value={v}>{v || "(비움)"}</option>
          ))}
        </select>
      ) : (
        <input
          className="field-input"
          type={kind === "date" ? "date" : kind === "time" ? "time" : "text"}
          inputMode={kind === "count" ? "numeric" : undefined}
          value={edit.text}
          aria-label={label}
          onChange={(e) => onText(e.target.value)}
          onKeyDown={keys}
        />
      )}
      <div className="xg-pop-row">
        <button className="btn small primary" type="button" disabled={busy} onClick={onSave}>확인</button>
        <button className="btn small" type="button" disabled={busy} onClick={onCancel}>취소</button>
      </div>
    </div>
  );
}

export function IljiGrid(props: {
  table: IljiTable;
  month: string;
  unlocked: boolean;
  busy: boolean;
  edit: IljiEdit | null;
  /** 고쳤지만 아직 저장 안 한 칸(주소 → 새 글자) */
  pending?: Map<string, string>;
  onCell: (cell: IljiCell) => void;
  onEditText: (text: string) => void;
  onSave: () => void;
  onCancelEdit: () => void;
}) {
  const { table, month, unlocked, busy, edit, pending, onCell, onEditText, onSave, onCancelEdit } = props;
  const rows = table.rows.filter((r) => r.month === month);
  const shown = new Set(rows.map((r) => r.row));
  const visibleSpan = (cell: IljiCell) => {
    let n = 0;
    while (n < (cell.span?.rows ?? 1) && shown.has(cell.row + n)) n++;
    return n;
  };
  return (
    <div className={`xg-wrap${unlocked ? " ilji-edit" : ""}`}>
      <table className={`xg ilji${unlocked ? " unlocked" : ""}`}>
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
                if (!unlocked) return <td key={cell.col} className={cls.join(" ")} {...span}>{text}</td>;
                if (cell.lock) return <td key={cell.col} className={[...cls, "ro"].join(" ")} title={LOCK_TEXT[cell.lock]} {...span}>{text}</td>;
                const editing = edit?.cell.address === cell.address;
                const title = columnTitle(table, cell.col);
                const changed = pending?.get(cell.address);
                return (
                  <td key={cell.col} className={[...cls, "ed", editing ? "on" : "", changed !== undefined ? "pend" : ""].filter(Boolean).join(" ")} {...span}>
                    <button type="button" className="xg-cb" aria-label={`${title} ${cell.address}`} disabled={busy} onClick={() => onCell(cell)}>{changed !== undefined ? changed || "(비움)" : text}</button>
                    {editing && <IljiEditor title={title} edit={edit} busy={busy} onText={onEditText} onSave={onSave} onCancel={onCancelEdit} />}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

/** 두 번째 탭 「근무일지」: OneDrive 작업일지를 달별로 엑셀처럼 보여 주고, 「수정」 중 칸 하나를 고치면 그 칸만 쓴다. */
export function IljiScreen() {
  const session = useSession();
  const [view, setView] = useState<IljiView>({ status: "loading" });
  const [month, setMonth] = useState("");
  const [unlocked, setUnlocked] = useState(false);
  const [edit, setEdit] = useState<IljiEdit | null>(null);
  /** 고친 칸(아직 엑셀에 안 씀). 「저장」 한 번에 모두 쓴다. */
  const [pending, setPending] = useState<Map<string, IljiEdit>>(new Map());
  const [busy, setBusy] = useState(false);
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
      const fileId = getState().config.files.ilji?.id ?? "ilji";
      const res = await cachedRead(`ilji:${fileId}`, {
        force: keepMonth,
        probe: async () => {
          const id = getState().config.files.ilji?.id;
          if (!id) return undefined;
          return (await client.itemMeta(id)).eTag;
        },
      }, async () => {
        const id = getState().config.files.ilji?.id;
        const etag = id ? (await client.itemMeta(id).catch(() => undefined))?.eTag : undefined;
        const loaded = await loadIlji(client, getState().config);
        if (!loaded.ok) throw Object.assign(new Error(loaded.message), { result: loaded });
        return { value: loaded, etag, itemId: loaded.table.file.id };
      }).catch((error: unknown) => {
        const result = (error as { result?: Awaited<ReturnType<typeof loadIlji>> }).result;
        return result ?? { ok: false as const, message: error instanceof Error ? error.message : "작업일지를 읽지 못했습니다." };
      });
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

  /** 칸 편집 「확인」: 엑셀에 쓰지 않고 고친 칸 목록에만 넣는다(원래 값으로 되돌리면 목록에서 뺌). */
  function stage(): void {
    if (!edit) return;
    const next = new Map(pending);
    if (edit.text === iljiInput(edit.cell)) next.delete(edit.cell.address);
    else next.set(edit.cell.address, edit);
    setPending(next);
    setEdit(null);
  }

  async function saveAll(): Promise<void> {
    if (!pending.size || view.status !== "ok" || busy) return;
    const { client, reason } = liveListClient();
    if (!client) {
      setNote(reason);
      return;
    }
    setBusy(true);
    try {
      const res = await saveIljiEdits(client, view.table, [...pending.values()], (text) => window.confirm(text));
      if (res.note) setNote(res.note);
      if (res.done) {
        setView({ status: "ok", table: res.table });
        setPending(new Map());
        setUnlocked(false);
      } else if (res.conflict) {
        setPending(new Map());
        await load(true);
      }
    } finally {
      setBusy(false);
    }
  }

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
        <button className="btn small" type="button" disabled={view.status === "loading" || busy} onClick={() => void load(true)}>새로 불러오기</button>
        {excelWritesAllowed() && (
        <button
          className={`btn small${unlocked ? " primary" : ""}`}
          type="button"
          disabled={!table || busy}
          onClick={() => {
            if (unlocked && pending.size && !window.confirm(`고친 ${pending.size}칸을 저장하지 않고 그만할까요?`)) return;
            setUnlocked(!unlocked);
            setEdit(null);
            setPending(new Map());
          }}
        >
          {unlocked ? (pending.size ? "취소" : "완료") : "수정"}
        </button>
        )}
      </div>
      {unlocked && pending.size > 0 && (
        <div className="ilji-savebar">
          <span>고친 칸 {pending.size}개</span>
          <button className="btn primary" type="button" disabled={busy} onClick={() => void saveAll()}>{busy ? "저장 중…" : `저장 (${pending.size}칸 한 번에)`}</button>
        </div>
      )}
      {table && (
        <p className="ilji-hint">
          {table.file.name} · 「{table.sheetName.trim()}」 · {dayCount}일 · {excelWritesAllowed() && unlocked ? "칸을 눌러 고친 뒤 「확인」, 다 고치면 위 「저장」 한 번 (회색은 고치지 않음)" : "읽기 전용 · 엑셀에서 새로 불러옵니다"}
        </p>
      )}
      {note && <div className="nav-hint" role="status">{note}</div>}
      {view.status === "loading" && <div className="empty-note" role="status">OneDrive 에서 작업일지를 읽는 중…</div>}
      {view.status === "error" && <div className="empty-note list-error" role="alert">{view.message}</div>}
      {view.status === "error" && view.message === ILJI_LOGIN_TEXT && (
        <button className="btn primary block" type="button" disabled={!session.online} onClick={() => void signIn()}>다시 로그인</button>
      )}
      {table && (
        <IljiGrid
          table={table}
          month={month}
          unlocked={unlocked}
          busy={busy}
          edit={edit}
          pending={new Map([...pending].map(([k, v]) => [k, v.text]))}
          onCell={(cell) => setEdit({ cell, text: pending.get(cell.address)?.text ?? iljiInput(cell) })}
          onEditText={(text) => setEdit((e) => e && { ...e, text })}
          onSave={stage}
          onCancelEdit={() => setEdit(null)}
        />
      )}
      <div className="lc-end" />
    </div>
  );
}
