/** 리스트 숫자 점검: 날짜별 고유 포인트. 재검사(같은 포인트의 추가 행)는 한 번만 센다. */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import type { InspectionRecord } from "../domain/types";
import { PASS } from "../domain/types";
import { GraphClient, graphRetry } from "../sync/graph";
import { syncPanelModel } from "../store/syncStatus";
import { FakeDrive } from "../test/fakeGraph";
import { LIST_GM_ID, graphConfig, meta, realDrive, realGmRecords, rec } from "../test/realBooks";
import { restoreStatementOwnership, syncGraph } from "./engine";
import { checkListRows, mergeListChecks, uniquePointsForDay } from "./listCheck";
import { readSheet, setCell, setXml, workbookSheets } from "./ooxml";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});
beforeEach(() => restoreStatementOwnership({}));

const day = { date: "2026-11-30", line: "GP-009-750A" };
const aj = (point: string, partial: Partial<InspectionRecord> = {}) =>
  rec(point, PASS, { site: "아전 군포 PA", sheetName: "아전 군포 PA", diameter: "750A", ...day, ...partial });

const sync = (d: FakeDrive, jobs: InspectionRecord[], all: InspectionRecord[]) =>
  syncGraph({
    client: new GraphClient({ fetchImpl: d.fetch, sleep: async () => undefined, getToken: async () => d.validToken }),
    jobs,
    all,
    config: graphConfig(),
    meta: meta(),
    sleep: async () => undefined,
  });

describe("checkListRows", () => {
  const s = isoToExcelSerial("2026-11-17");
  const recs = ["S07", "S08", "R07"].map((p) => aj(p, { date: "2026-11-17", line: "GP-002-750A", steps: { list: { status: "done" } } }));
  it("맞으면 아무것도 없음", () => {
    const rows = ["S07", "S08", "R07"].map((p, i) => ({ row: 6 + i, date: s, line: "GP-002-750A", point: p }));
    expect(checkListRows("아전 군포 PA", rows, recs, recs).issues).toEqual([]);
  });
  it("재검사로 같은 포인트가 두 줄이어도 고유 수가 같으면 경고하지 않는다", () => {
    const rows = ["S07", "S08", "S08", "R07", "r07"].map((p, i) => ({ row: 6 + i, date: s, line: i === 4 ? "gp-002-750a " : "GP-002-750A", point: p }));
    const res = checkListRows("아전 군포 PA", rows, recs, recs);
    expect(res.checked).toEqual(["아전 군포 PA|2026-11-17"]);
    expect(res.issues).toEqual([]);
    expect(uniquePointsForDay(rows, "2026-11-17")).toEqual(["R07", "S07", "S08"]);
  });
  it("리스트에만 있는 고유 포인트가 더 많으면 그 날 합계로 알린다", () => {
    const rows = ["S07", "S08", "S08", "R07", "S09"].map((p, i) => ({ row: 6 + i, date: s, line: "GP-002-750A", point: p }));
    const res = checkListRows("아전 군포 PA", rows, recs, recs);
    expect(res.issues.map((i) => i.text)).toEqual(["아전 군포 11/17: 앱 3개 · 리스트 4개"]);
  });
  it("합정 11/25=8, 12/2=6, 아전 11/17=12, 12/1=16. 라인별 줄 수로 세면 4와 11이 된다", () => {
    const hj25 = [
      ...["S01", "S02", "R01", "R02"].map((point, i) => ({ row: i, date: isoToExcelSerial("2026-11-25"), line: "HJ-M-005-350A", point })),
      ...["S03", "S04", "R03", "R04"].map((point, i) => ({ row: 10 + i, date: isoToExcelSerial("2026-11-25"), line: "HJ-M-006-350A", point })),
    ];
    const hj22 = ["S05", "S06", "S06", "S08", "R05", "R06", "R08"].map((point, i) => ({ row: i, date: isoToExcelSerial("2026-12-02"), line: "HJ-M-006-350A", point }));
    const aj17main = ["S01", "S02", "S03", "S04", "S05", "S06", "R01", "R02", "R03", "R04", "R05"].map((point, i) => ({ row: i, date: isoToExcelSerial("2026-11-17"), line: "GP-002-750A", point }));
    const aj17 = [...aj17main, { row: 99, date: isoToExcelSerial("2026-11-17"), line: "GP-003-750A", point: "R06" }];
    const aj1201 = Array.from({ length: 8 }, (_, n) => n + 1).flatMap((n) => {
      const point = String(n).padStart(2, "0");
      return [
        { row: n, date: isoToExcelSerial("2026-12-01"), line: "GP-002-750A", point: `S${point}` },
        { row: 20 + n, date: isoToExcelSerial("2026-12-01"), line: "GP-002-750A", point: `R${point}` },
      ];
    });
    expect(uniquePointsForDay(hj25, "2026-11-25")).toHaveLength(8);
    expect(uniquePointsForDay(hj25.filter((row) => row.line === "HJ-M-006-350A"), "2026-11-25")).toHaveLength(4);
    expect(uniquePointsForDay(hj22, "2026-12-02")).toHaveLength(6);
    expect(uniquePointsForDay(aj17, "2026-11-17")).toHaveLength(12);
    expect(uniquePointsForDay(aj17main, "2026-11-17")).toHaveLength(11);
    expect(uniquePointsForDay(aj1201, "2026-12-01")).toHaveLength(16);
  });
  it("아직 리스트에 안 쓴 기록(대기·실패)은 세지 않는다", () => {
    const pending = aj("S09", { date: "2026-11-17", line: "GP-002-750A", steps: { list: { status: "error", message: "로그인" } } });
    const rows = ["S07", "S08", "R07"].map((p, i) => ({ row: 6 + i, date: s, line: "GP-002-750A", point: p }));
    expect(checkListRows("아전 군포 PA", rows, [pending], [...recs, pending]).issues).toEqual([]);
  });
  it("다시 점검해 맞으면 지난 경고는 사라지고, 다시 보지 않은 경고는 남는다", () => {
    const prev = [{ key: "a", text: "A" }, { key: "b", text: "B" }];
    expect(mergeListChecks(prev, ["a"], [])).toEqual([{ key: "b", text: "B" }]);
    expect(mergeListChecks(prev, ["a"], [{ key: "a", text: "A2" }])).toEqual([{ key: "b", text: "B" }, { key: "a", text: "A2" }]);
  });
});

describe("동기화 뒤 리스트 점검(가짜 OneDrive)", () => {
  it("맞게 쓰였으면 경고 없음", async () => {
    const d = realDrive();
    const jobs = [aj("S01"), aj("S02"), aj("R01")];
    const out = await sync(d, jobs, [...realGmRecords(), ...jobs]);
    expect(out.report.listChecks ?? []).toEqual([]);
    expect(out.report.listChecked).toContain("아전 군포 PA|2026-11-30");
  });

  it("엑셀에 같은 포인트 줄이 하나 더 있어도(재검사) 고유 수가 같으면 경고하지 않는다. 리스트는 고치지 않는다", async () => {
    const d = realDrive();
    const first = [aj("S01"), aj("S02")];
    const all = [...realGmRecords(), ...first];
    await sync(d, first, all);
    // 사람이 S02 줄을 복사해 아래에 붙여 넣은 상태(Y 없이)
    const files = d.files(LIST_GM_ID);
    const sheet = workbookSheets(files).find((x) => x.name === "아전 군포 PA")!;
    const { cells, xml } = readSheet(files, "아전 군포 PA");
    const ys = [...cells.values()].filter((c) => c.col === "Y" && c.v);
    const last = Math.max(...ys.map((c) => c.row));
    let next = setCell(xml, `E${last + 1}`, { kind: "number", n: isoToExcelSerial(day.date) });
    next = setCell(next, `F${last + 1}`, { kind: "inline", text: day.line });
    next = setCell(next, `G${last + 1}`, { kind: "inline", text: "S02" });
    setXml(files, sheet.path, next);
    const more = aj("S03");
    const out = await sync(d, [more], [...all, more]);
    expect(out.report.listChecks ?? []).toEqual([]);
    const model = syncPanelModel([], out.report, { online: true, syncing: false, mode: "graph" });
    expect(model.checks).toEqual([]);
  });
});
