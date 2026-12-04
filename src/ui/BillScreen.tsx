/**
 * 명세서 탭: 달을 고르면(11월·12월…) 그 달에 한 작업을 현장별로 모아 얼마치인지 보여 준다.
 * 앱 기록만 읽는다(엑셀에 쓰지 않음). 현장을 누르면 날짜·관경별 줄이 펼쳐진다.
 */
import { useMemo, useState } from "react";
import { monthsOf, monthSummary } from "../domain/monthly";
import { readStatementWorkbook, type StatementSheetView } from "../excel/liveStatement";
import { liveListClient, useSession } from "../store/session";

const wonText = (n: number) => `${Math.round(n).toLocaleString("ko-KR")}원`;

function monthLabel(ym: string): string {
  const [y, m] = ym.split("-");
  return `${y.slice(2)}년 ${Number(m)}월`;
}

function dayLabel(iso: string): string {
  const [, m, d] = iso.split("-");
  const week = ["일", "월", "화", "수", "목", "금", "토"][new Date(`${iso}T00:00:00Z`).getUTCDay()];
  return `${Number(m)}/${Number(d)} (${week})`;
}

export function BillScreen() {
  const session = useSession();
  const months = useMemo(() => monthsOf(session.records, session.meta.workDate), [session.records, session.meta.workDate]);
  const [month, setMonth] = useState(session.meta.workDate.slice(0, 7));
  const sum = useMemo(() => monthSummary(session.records, session.config, month), [session.records, session.config, month]);
  const [excel, setExcel] = useState<StatementSheetView[] | null>(null);
  const [excelNote, setExcelNote] = useState("읽기 전용 · 엑셀 명세서를 불러오면 그 달 줄이 여기 나옵니다.");
  const [excelBusy, setExcelBusy] = useState(false);

  async function refreshExcel(): Promise<void> {
    const { client, reason } = liveListClient();
    if (!client) {
      setExcelNote(reason || "로그인 후 엑셀 명세서를 읽습니다.");
      return;
    }
    setExcelBusy(true);
    try {
      const views = await readStatementWorkbook(client, session.config, true);
      setExcel(views);
      setExcelNote(views.length ? "엑셀에서 읽음 · 읽기 전용" : "엑셀 명세서에서 PAUT 줄을 찾지 못했습니다.");
    } catch (error) {
      setExcelNote(error instanceof Error ? error.message : "명세서를 읽지 못했습니다.");
    } finally {
      setExcelBusy(false);
    }
  }

  const excelLines = (excel ?? []).flatMap((view) => view.paut.filter((line) => line.date.startsWith(month)).map((line) => ({ ...line, sheet: view.name, fileName: view.fileName })));

  return (
    <div className="bill">
      <div className="ilji-bar">
        <button className="btn small" type="button" disabled={excelBusy} onClick={() => void refreshExcel()}>{excelBusy ? "읽는 중…" : "엑셀에서 새로 읽기"}</button>
        <span className="nav-hint">{excelNote}</span>
      </div>
      {excelLines.length > 0 && (
        <div className="card bill-site">
          <div className="name">엑셀 명세서 · {monthLabel(month)}</div>
          {excelLines.map((line) => (
            <div key={`${line.fileName}|${line.sheet}|${line.date}|${line.item}`} className="bill-line">
              <span className="d">{line.date}</span>
              <span className="dia">{line.item}</span>
              <span className="n">{line.count}개소</span>
              <span className="a">{line.sheet}</span>
            </div>
          ))}
        </div>
      )}
      <div className="bill-months" role="tablist" aria-label="달 고르기">
        {months.map((ym) => (
          <button key={ym} type="button" role="tab" aria-selected={ym === month} className={ym === month ? "on" : ""} onClick={() => setMonth(ym)}>
            {monthLabel(ym)}
          </button>
        ))}
      </div>

      <div className="card bill-total">
        <div className="k">{monthLabel(month)} 합계 (부가세 포함, 천 원 미만 버림)</div>
        <div className="bill-grand">{wonText(sum.grand)}</div>
        <div className="sub">
          공급가액 {wonText(sum.supply)} · 합격 {sum.count}개소{sum.fail ? ` · 불합격 ${sum.fail}` : ""} · {sum.sites.length}개 현장
        </div>
      </div>

      {sum.sites.length === 0 && <div className="empty-note">{monthLabel(month)}에 한 작업이 없습니다.</div>}

      {sum.sites.map((s) => (
        <details key={s.site} className="card bill-site">
          <summary>
            <span className="name">{s.site}</span>
            <span className="amt">{s.unpriced ? "단가 없음" : wonText(s.grand)}</span>
            <span className="meta">
              {s.count}개소{s.fail ? ` · 불 ${s.fail}` : ""}
              {s.totalM ? ` · ${s.totalM.toFixed(1)}m` : ""} · {s.priceText}
            </span>
          </summary>
          <div className="bill-lines">
            {s.lines.map((l) => (
              <div key={`${l.date}|${l.diameter}`} className="bill-line">
                <span className="d">{dayLabel(l.date)}</span>
                <span className="dia">{l.diameter}</span>
                <span className="n">{l.count}개소{l.qtyM != null ? ` · ${l.qtyM}m` : ""}</span>
                <span className="a">{l.amount != null ? wonText(l.amount) : "—"}</span>
              </div>
            ))}
            {!s.unpriced && (
              <div className="bill-line foot">
                <span className="d">공급가액</span>
                <span className="a">{wonText(s.supply)}</span>
                <span className="d">부가세</span>
                <span className="a">{wonText(s.vat)}</span>
              </div>
            )}
            {s.missing.length > 0 && <div className="warn">금액을 셀 수 없는 관경: {s.missing.join(", ")} (설정에서 길이·단가 확인)</div>}
          </div>
        </details>
      ))}
      <p className="nav-hint">위 금액은 이 기기에 남은 입력으로 센 참고입니다. 엑셀 명세서는 「엑셀에서 새로 읽기」로만 보고, 앱은 명세서를 고치지 않습니다.</p>
    </div>
  );
}
