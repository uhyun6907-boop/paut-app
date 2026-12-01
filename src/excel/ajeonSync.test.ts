/**
 * 아전 군포 거래명세서: '01_PAUT 거래명세서 (아전).xlsx' 의 '아전 군포 YYMM' 시트.
 * 양식(실제 OneDrive 확인 2026-12-01): 일자 머리 행(13) 아래 A 일자·B 품명·E 관경·F 수량(개소)·G 단가(183,600)·H 금액(=F*G), '합계' 행(32).
 * 사람이 적은 줄은 건드리지 않는다. 가짜 OneDrive 로만 확인한다.
 */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import type { InspectionRecord } from "../domain/types";
import { FAIL, PASS } from "../domain/types";
import { GraphClient, graphRetry } from "../sync/graph";
import { FakeDrive } from "../test/fakeGraph";
import { AJ_ID, STMT_ID, graphConfig, meta, realDrive, rec } from "../test/realBooks";
import { restoreStatementOwnership, statementBookOf, syncGraph } from "./engine";
import { readPautRows } from "./statementBook";
import { cellText, readSheet, workbookSheets } from "./ooxml";
import { parseFlexibleDate } from "../domain/dates";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});
beforeEach(() => restoreStatementOwnership({}));

function client(drive: FakeDrive): GraphClient {
  return new GraphClient({ fetchImpl: drive.fetch, sleep: async () => undefined, getToken: async () => drive.validToken });
}

const aj = (point: string, partial: Partial<InspectionRecord> = {}) =>
  rec(point, PASS, { site: "아전 군포 PA", sheetName: "아전 군포 PA", line: "AJ-750A", diameter: "750A", date: "2026-11-03", steps: { list: { status: "done" }, ilji: { status: "done" } }, ...partial });

/** 시트 표(14~31행)의 채워진 줄: 날짜|관경|수량|단가|H수식|비고 */
function rows(drive: FakeDrive, sheet: string): string[] {
  const { cells } = readSheet(drive.files(AJ_ID), sheet);
  const out: string[] = [];
  for (let r = 14; r <= 31; r++) {
    const a = cellText(cells, "A", r);
    if (!a) continue;
    const h = cells.get(`H${r}`) as { f?: string } | undefined;
    out.push([parseFlexibleDate(a), cellText(cells, "E", r), cellText(cells, "F", r), cellText(cells, "G", r), h?.f ?? "", cellText(cells, "I", r)].join("|"));
  }
  return out;
}

const sync = (d: FakeDrive, jobs: InspectionRecord[], all = jobs) =>
  syncGraph({ client: client(d), jobs, all, config: graphConfig(), meta: meta(), sleep: async () => undefined });

describe("아전 군포 거래명세서", () => {
  it("아전 군포는 01 파일 몫, 다른 현장은 02 파일(예전 설정에 statementBook 이 없어도)", () => {
    const old = graphConfig();
    old.mappings = old.mappings.map((m) => ({ ...m, statementBook: undefined }));
    expect(statementBookOf(old, "아전 군포 PA")).toBe("statementAj");
    expect(statementBookOf(old, "아전 군포")).toBe("statementAj");
    expect(statementBookOf(old, "지성 군포 PA")).toBe("statement");
  });

  it("하루·관경마다 한 줄(합격 개소 수)을 빈 칸에 쓰고, 사람이 적은 11/17 줄은 그대로. 02 파일에는 아전 줄 없음", async () => {
    const d = realDrive();
    const hj = rec("S28", PASS);
    const jobs = [aj("S1"), aj("S2"), aj("S3", { result: FAIL }), aj("S4", { date: "2026-11-05" }), aj("S5", { date: "2026-11-17" }), hj];
    const out = await sync(d, jobs);
    for (const r of jobs) expect(out.steps.get(r.id)?.statement?.status).toBe("done");
    expect(rows(d, "아전 군포 2611")).toEqual([
      "2026-11-17|750A|20|183600|F14*G14|",
      "2026-11-03|750A|2|183600|F15*G15|",
      "2026-11-05|750A|1|183600|F16*G16|",
    ]);
    expect(cellText(readSheet(d.files(AJ_ID), "아전 군포 2611").cells, "B15", 0) || cellText(readSheet(d.files(AJ_ID), "아전 군포 2611").cells, "B", 15)).toBe("위상배열초음파탐상검사");
    // 다른 달 시트는 그대로
    expect(rows(d, "아전 군포 2612")).toEqual(["2026-11-17|750A|-8|183600|F14*G14|전월 과다청구분 차감"]);
    expect(readPautRows(d.files(STMT_ID), "드림합정26.11").some((r) => r.date === "2026-11-03")).toBe(false);
    expect(out.report.files.statement.status).not.toBe("error");
  });

  it("다시 보내도 같은 줄을 고쳐 쓰고(늘지 않음), 지운 기록은 그 줄을 비운다", async () => {
    const d = realDrive();
    const a = aj("S1");
    const b = aj("S2", { date: "2026-11-05" });
    await sync(d, [a, b]);
    const c = aj("S3");
    await sync(d, [c], [a, b, c]);
    expect(rows(d, "아전 군포 2611")).toEqual(["2026-11-17|750A|20|183600|F14*G14|", "2026-11-03|750A|2|183600|F15*G15|", "2026-11-05|750A|1|183600|F16*G16|"]);
    const gone = { ...b, deleted: true, steps: { ...b.steps, statement: undefined } };
    await sync(d, [gone], [a, gone, c]);
    expect(rows(d, "아전 군포 2611")).toEqual(["2026-11-17|750A|20|183600|F14*G14|", "2026-11-03|750A|2|183600|F15*G15|"]);
  });

  it("사람이 앱 줄의 수량을 고치면 사람 줄로 보고 다시 덮어쓰지 않는다", async () => {
    const d = realDrive();
    const a = aj("S1");
    await sync(d, [a]);
    const files = d.files(AJ_ID);
    const { info, xml } = readSheet(files, "아전 군포 2611");
    const { setCell, setXml } = await import("./ooxml");
    setXml(files, info.path, setCell(xml, "F15", { kind: "number", n: 5 }));
    const b = aj("S2");
    await sync(d, [b], [a, b]);
    expect(rows(d, "아전 군포 2611")).toEqual(["2026-11-17|750A|20|183600|F14*G14|", "2026-11-03|750A|5|183600|F15*G15|"]);
  });

  it("그 달 시트가 없으면 만들지 않고 대기(실패 아님)", async () => {
    const d = realDrive();
    const r = aj("S1", { date: "2027-01-05" });
    const out = await sync(d, [r]);
    expect(out.steps.get(r.id)?.statement?.status).toBe("wait");
    expect(out.steps.get(r.id)?.statement?.message).toContain("아전 군포 2701");
    expect(workbookSheets(d.files(AJ_ID)).map((s) => s.name)).not.toContain("아전 군포 2701");
  });
});

describe("예전 판이 남긴 아전 군포 명세서 표시", () => {
  it("앱을 켜면 '건너뜀'·'실패'를 지우고, 명세서 실패만 있던 기록은 실패에서 대기로", async () => {
    const { reopenAjeonStatement } = await import("../store/session");
    const skipped = aj("S1", { sync: "synced", steps: { list: { status: "done" }, ilji: { status: "done" }, statement: { status: "skip", message: "접두어" } } });
    const failed = aj("S2", {
      sync: "error",
      syncError: "거래명세서: 못 찾음",
      steps: { list: { status: "done" }, ilji: { status: "done" }, statement: { status: "error", message: "못 찾음" } },
    });
    const other = rec("S3", PASS, { steps: { statement: { status: "skip" } } });
    expect(reopenAjeonStatement([skipped, failed, other])).toBe(true);
    expect(skipped.steps?.statement).toBeUndefined();
    expect(failed).toMatchObject({ sync: "pending", syncError: undefined });
    expect(other.steps?.statement?.status).toBe("skip");
    expect(reopenAjeonStatement([skipped, failed, other])).toBe(false);
  });
});
