/** 12/4 합정: Y(앱 ID) 없이 이미 있던 12/2 S05·S06 줄 아래에 앱이 같은 줄을 또 씀 → 평택 리스트도 날짜·라인·포인트로 같은 줄을 알아본다. */
import { beforeAll, describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import { PASS } from "../domain/types";
import { GraphClient, graphRetry } from "../sync/graph";
import { LIST_ID, graphConfig, meta, realDrive, rec } from "../test/realBooks";
import { syncGraph } from "./engine";
import { parseListWorkbook } from "./listBook";
import { readSheet, setCell, setXml, workbookSheets } from "./ooxml";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});

describe("평택 리스트: 앱 ID 없는 같은 줄", () => {
  it("이미 있는 줄(날짜·라인·포인트 같음)은 다시 쓰지 않고 완료로 둔다", async () => {
    const d = realDrive();
    const files = d.files(LIST_ID);
    const sheet = workbookSheets(files).find((s) => s.name.trim() === "드림 합정주공")!;
    const before = parseListWorkbook(files).flatMap((s) => s.records).filter((r) => r.sheetName.trim() === "드림 합정주공");
    const last = Math.max(...before.map((r) => r.excelRow ?? 0)) + 1;
    let xml = readSheet(files, sheet.name).xml;
    xml = setCell(xml, `E${last}`, { kind: "number", n: isoToExcelSerial("2026-12-02") });
    xml = setCell(xml, `F${last}`, { kind: "inline", text: "HJ-M-006-350A" });
    xml = setCell(xml, `G${last}`, { kind: "inline", text: "S05" });
    xml = setCell(xml, `P${last}`, { kind: "inline", text: "합격" });
    setXml(files, sheet.path, xml);
    const n0 = parseListWorkbook(files).flatMap((s) => s.records).length;
    const job = rec("S05", PASS, { date: "2026-12-02", line: "HJ-M-006-350A" });
    const client = new GraphClient({ fetchImpl: d.fetch, sleep: async () => undefined, getToken: async () => d.validToken });
    const out = await syncGraph({ client, jobs: [job], all: [job], config: graphConfig(), meta: meta(), sleep: async () => undefined });
    expect(out.steps.get(job.id)?.list?.status).toBe("done");
    expect(parseListWorkbook(files).flatMap((s) => s.records).length).toBe(n0);
    expect(job.excelRow).toBe(last);
  });
});
