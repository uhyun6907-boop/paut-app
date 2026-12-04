/** 앱 ID(Y)를 쓰지 않는 실제 앱(2026-12-04): 엑셀 줄을 날짜·라인·포인트(·합부)로 찾아 고치고, Y 는 건드리지 않는다. */
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { FAIL, PASS } from "../domain/types";
import { GraphClient, graphRetry, listIdWrite } from "../sync/graph";
import { LIST_ID, graphConfig, meta, realDrive, realListRecords, rec } from "../test/realBooks";
import { syncGraph } from "./engine";
import { parseListWorkbook } from "./listBook";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
  listIdWrite.enabled = false;
});
afterAll(() => {
  listIdWrite.enabled = true;
});

const LINE = "HJ-M-099-350A";
const rowsOf = (d: ReturnType<typeof realDrive>) =>
  parseListWorkbook(d.files(LIST_ID)).flatMap((s) => s.records).filter((r) => r.line === LINE).map((r) => `${r.excelRow} ${r.date} ${r.point} ${r.result} ${r.src}`);

describe("앱 ID 없이", () => {
  it("저장 → 같은 줄 고치기 → 재검(새 줄) → 지우기. Y 는 비어 있고 줄이 늘지 않는다", async () => {
    const d = realDrive();
    const client = new GraphClient({ fetchImpl: d.fetch, sleep: async () => undefined, getToken: async () => d.validToken });
    const go = (jobs: ReturnType<typeof rec>[], all: ReturnType<typeof rec>[]) =>
      syncGraph({ client, jobs, all, config: graphConfig(), meta: meta(), sleep: async () => undefined });
    const s1 = rec("S01", FAIL, { line: LINE });
    const s2 = rec("S02", PASS, { line: LINE });
    const base = realListRecords();
    await go([s1, s2], [...base, s1, s2]);
    const first = rowsOf(d);
    expect(first.map((x) => x.split(" ").slice(2).join(" "))).toEqual(["S01 불합격 xlsx", "S02 합격 xlsx"]);
    // 합부 고치기(S02 합격 → 불합격): 같은 줄
    const s2b = { ...s2, result: FAIL, lastSaved: { ...s2 }, steps: undefined };
    await go([s2b], [...base, s1, s2b]);
    expect(rowsOf(d)).toEqual([first[0], first[1].replace("합격", "불합격")]);
    // S01 재검 합격: 새 줄, 불합격 줄은 그대로
    const s1re = rec("S01", PASS, { line: LINE, reinspectOf: s1.id } as never);
    await go([s1re], [...base, s1, s2b, s1re]);
    const withRe = rowsOf(d);
    expect(withRe).toHaveLength(3);
    expect(withRe.filter((x) => x.includes(" S01 "))).toHaveLength(2);
    // S02 지우기: 그 줄만 비움
    const gone = { ...s2b, deleted: true, lastSaved: { ...s2b }, steps: undefined };
    await go([gone], [...base, s1, gone, s1re]);
    expect(rowsOf(d).filter((x) => x.includes(" S02 "))).toHaveLength(0);
    expect(rowsOf(d)).toHaveLength(2);
    // Y 는 하나도 안 썼다
    expect(parseListWorkbook(d.files(LIST_ID)).flatMap((s) => s.records).filter((r) => r.line === LINE && r.src === "user")).toHaveLength(0);
  });
});
