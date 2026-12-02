/**
 * 저장 탭: 「저장」을 누를 때마다 한 덩어리로 남긴다(언제·날짜·현장·넣은/고친/지운 포인트).
 * 덩어리를 펼쳐 보고 「이 저장 취소」로 그 저장 전 모습으로 되돌린다(엑셀에도 바로 반영).
 * 이 기능을 넣기 전의 저장은 남아 있지 않다(마지막 저장 하나만 예전 판이 기억함).
 */
import { useMemo, useState } from "react";
import type { LastCommit } from "../domain/types";
import { commitHistory, undoCommit, useSession } from "../store/session";

function when(at: number): string {
  const d = new Date(at);
  const week = ["일", "월", "화", "수", "목", "금", "토"][d.getDay()];
  return `${d.getMonth() + 1}/${d.getDate()} (${week}) ${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
}

const md = (iso?: string) => (iso ? `${Number(iso.slice(5, 7))}/${Number(iso.slice(8, 10))}` : "");

interface Group {
  label: string;
  points: string[];
}

function groups(c: LastCommit): Group[] {
  const out = new Map<string, Group>();
  const add = (label: string, point: string) => {
    const g = out.get(label) ?? { label, points: [] };
    g.points.push(point);
    out.set(label, g);
  };
  for (const it of c.items) {
    const r = it.after ?? it.before;
    if (!r) {
      add(it.kind === "added" ? "넣음" : it.kind === "changed" ? "고침" : "지움", "?");
      continue;
    }
    const kind = it.kind === "added" ? "넣음" : it.kind === "changed" ? "고침" : "지움";
    const fail = r.result && r.result !== "합격" ? " 불" : "";
    add(`${kind} · ${r.site} · ${md(r.date)} · ${r.line}`, `${r.point}${fail}`);
  }
  return [...out.values()];
}

export function SavesScreen() {
  const session = useSession();
  const list = useMemo(() => commitHistory(session.meta), [session.meta]);
  const [busy, setBusy] = useState<number | null>(null);
  const unsaved = session.records.some((r) => r.sync === "local");

  async function cancel(c: LastCommit) {
    const n = c.items.length;
    const ok = window.confirm(
      `${when(c.at)} 저장(${(c.sites ?? []).join(", ")} · ${n}개)을 취소할까요?\n` +
        "넣은 것은 지우고, 고친 것은 원래대로, 지운 것은 되살립니다. 엑셀에도 바로 반영합니다.\n" +
        "그 뒤에 또 고친 기록은 그대로 둡니다.",
    );
    if (!ok) return;
    setBusy(c.at);
    try {
      await undoCommit(c.at);
    } finally {
      setBusy(null);
    }
  }

  return (
    <div className="saves">
      {unsaved && <div className="empty-note">저장 안 한 입력이 있어요. 저장하거나 초기화해야 취소할 수 있어요.</div>}
      {list.length === 0 && <div className="empty-note">저장 기록이 아직 없어요. 이제부터 「저장」할 때마다 여기에 남아요.</div>}
      {list.map((c) => {
        const added = c.items.filter((i) => i.kind === "added").length;
        const changed = c.items.filter((i) => i.kind === "changed").length;
        const deleted = c.items.filter((i) => i.kind === "deleted").length;
        const counts = [added ? `넣음 ${added}` : "", changed ? `고침 ${changed}` : "", deleted ? `지움 ${deleted}` : "", c.dayStaff ? "검사자·시간" : ""].filter(Boolean).join(" · ");
        return (
          <details key={c.at} className={`card save-entry${c.undoneAt ? " undone" : ""}`}>
            <summary>
              <b>{when(c.at)}</b>
              <span className="save-sites">{(c.sites ?? []).join(", ")}{c.date ? ` · ${md(c.date)} 작업` : ""}</span>
              <span className="save-counts">{c.undoneAt ? `취소됨 (${when(c.undoneAt)})` : counts || "바뀐 것 없음"}</span>
            </summary>
            <div className="save-groups">
              {groups(c).map((g) => (
                <div key={g.label} className="save-group">
                  <div className="save-group-head">{g.label} <small>({g.points.length})</small></div>
                  <div className="day-points">
                    {g.points.map((p, i) => (
                      <span key={`${p}-${i}`} className={`day-pt${p.endsWith(" 불") ? " bad" : ""}`}>{p}</span>
                    ))}
                  </div>
                </div>
              ))}
            </div>
            {!c.undoneAt && (c.items.length > 0 || c.dayStaff) && (
              <button type="button" className="btn block danger" disabled={busy !== null || unsaved} onClick={() => void cancel(c)}>
                {busy === c.at ? "취소하는 중…" : "이 저장 취소 (저장 전으로 되돌리기)"}
              </button>
            )}
          </details>
        );
      })}
    </div>
  );
}
