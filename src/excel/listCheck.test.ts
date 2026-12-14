/** 리스트 숫자 점검: 동기화 뒤 리스트를 다시 읽어 날짜·라인별 줄 수와 중복 포인트를 본다(고치지 않고 알려만 준다). */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { isoToExcelSerial } from "../domain/dates";
import type { InspectionRecord } from "../domain/types";
import { PASS } from "../domain/types";
import { graphRetry } from "../sync/graph";
import { rec } from "../test/realBooks";
import { restoreStatementOwnership } from "./engine";
import { checkListRows} from "./listCheck";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});
beforeEach(() => restoreStatementOwnership({}));

const day = { date: "2026-11-30", line: "GP-009-750A" };
const aj = (point: string, partial: Partial<InspectionRecord> = {}) =>
  rec(point, PASS, { site: "아전 군포 PA", sheetName: "아전 군포 PA", diameter: "750A", ...day, ...partial });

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
});
