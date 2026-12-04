/** 리스트 숫자 점검: 동기화 뒤 리스트를 다시 읽어 날짜·라인별 줄 수와 중복 포인트를 본다(고치지 않고 알려만 준다). */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import type { InspectionRecord } from "../domain/types";
import { PASS } from "../domain/types";
import { GraphClient, graphRetry } from "../sync/graph";
import { syncPanelModel } from "../store/syncStatus";
import { FakeDrive } from "../test/fakeGraph";
import { LIST_GM_ID, graphConfig, meta, realDrive, realGmRecords, rec } from "../test/realBooks";
import { restoreStatementOwnership, syncGraph } from "./engine";
import { checkListRows, mergeListChecks } from "./listCheck";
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
  it("줄 수가 다르고 같은 포인트가 두 줄이면 알려 준다(라인 띄어쓰기·대소문자는 같게 봄)", () => {
    const rows = ["S07", "S08", "S08", "R07", "r07"].map((p, i) => ({ row: 6 + i, date: s, line: i === 4 ? "gp-002-750a " : "GP-002-750A", point: p }));
    const res = checkListRows("아전 군포 PA", rows, recs, recs);
    expect(res.checked).toEqual(["아전 군포 PA|2026-11-17|GP-002-750A"]);
    expect(res.issues.map((i) => i.text)).toEqual(["아전 군포 11/17 GP-002-750A: 앱 3개 · 리스트 5줄 (R07 2줄, S08 2줄)"]);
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
    expect(out.report.listChecked).toContain("아전 군포 PA|2026-11-30|GP-009-750A");
  });

  it("엑셀에 같은 포인트 줄이 하나 더 있으면(11/17 같은 중복) 빨간 경고. 리스트는 고치지 않는다", async () => {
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
    expect(out.report.listChecks?.map((c) => c.text)).toEqual(["아전 군포 11/30 GP-009-750A: 앱 3개 · 리스트 4줄 (S02 2줄)"]);
    const model = syncPanelModel([], out.report, { online: true, syncing: false, mode: "graph" });
    expect(model.visible).toBe(true);
    expect(model.tone).toBe("bad");
    expect(model.checks).toEqual(["아전 군포 11/30 GP-009-750A: 앱 3개 · 리스트 4줄 (S02 2줄)"]);
  });
});
