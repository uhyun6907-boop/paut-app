/**
 * 리스트 E(날짜)가 카드 날짜보다 우선(2026-11-21).
 * 11/20 지성 마전 카드가 11/17 로 저장됐고 엑셀을 손으로 11/20 으로 고쳤는데, 앱을 켜자 백필이 카드의 옛 날짜(11/17)로
 * 근무일지 11/17 행을 다시 채웠다. 이제 앱을 켜면 리스트 Y 행의 날짜를 카드에 맞추고, 그 기록으로는 아무것도 쓰지 않는다.
 * 실제 파일 복사본 + 가짜 Graph 로만 시험한다.
 */
import { beforeAll, beforeEach, describe, expect, it, vi } from "vitest";

const mem = new Map<string, unknown>();
vi.mock("../store/db", () => ({
  kvGet: async (key: string) => (mem.has(key) ? structuredClone(mem.get(key)) : undefined),
  kvSet: async (key: string, value: unknown) => void mem.set(key, structuredClone(value)),
  kvDel: async (key: string) => void mem.delete(key),
}));
vi.stubGlobal("window", { setTimeout, clearTimeout });
vi.stubGlobal("localStorage", { getItem: () => null, setItem: () => undefined, removeItem: () => undefined });

import { isoToExcelSerial } from "../domain/dates";
import { GraphClient, graphRetry } from "../sync/graph";
import type { FakeDrive } from "../test/fakeGraph";
import { LIST_GM_ID, LIST_ID, STMT_ID, graphConfig, realDrive, realGmRecords, realListRecords } from "../test/realBooks";
import { userCreatesMonthSheet } from "../test/userSheet";
import { getState, pullFromList } from "../store/session";
import { restoreStatementOwnership } from "./engine";
import { loadLiveList } from "./liveList";

const at = 1;
let drive: FakeDrive;
const client = () => new GraphClient({ fetchImpl: drive.fetch, sleep: async () => undefined, getToken: async () => drive.validToken });

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});
beforeEach(() => {
  restoreStatementOwnership({});
  drive = realDrive();
  userCreatesMonthSheet(drive.files(STMT_ID), "지성 마전", 2026, 11);
});

describe("리스트 탭 pullFromList", () => {
  it("대기 카드도 Y 가 같은 행의 날짜로 맞추고 movedFrom·단계·상태는 그대로", async () => {
    const S22 = "62980e41-3f0b-436e-9a5d-0be156928211";
    const records = [...realListRecords(), ...realGmRecords()];
    const card = records.find((r) => r.id === S22)!;
    const steps = { list: { status: "done" as const, at } };
    Object.assign(card, { sync: "pending", steps });
    getState().records.splice(0, getState().records.length, ...records);
    const c = client();
    const sheetId = (await c.worksheetsOf(LIST_ID)).find((w) => w.name.trim() === "드림 합정주공")!.id;
    await drive.humanEdit(LIST_ID, sheetId, "E433", [[isoToExcelSerial("2026-11-09")]]);
    const res = await loadLiveList(c, graphConfig(), "드림 합정주공", getState().records);
    if (!res.ok) throw new Error(res.message);

    await pullFromList(res.table, "드림 합정주공");

    const after = getState().records.find((r) => r.id === S22)!;
    expect(after).toMatchObject({ date: "2026-11-09", sync: "pending", steps });
    expect(after.movedFrom).toBeUndefined();
  });
});

describe("리스트가 정답: 리스트 탭을 열면 그 시트 앱 기록을 엑셀과 똑같이", () => {
  it("엑셀에서 지운 줄은 앱에서도 지우고, 엑셀에만 있는 줄은 앱에 넣고, 바뀐 값은 고친다. 앱은 엑셀에 쓰지 않는다", async () => {
    const records = [...realListRecords(), ...realGmRecords()];
    for (const r of records) r.sync = "synced";
    getState().records.splice(0, getState().records.length, ...records);
    const c = client();
    const sheet = "아전 군포 PA";
    const mine = () => getState().records.filter((r) => r.sheetName === sheet && !r.deleted);
    const before = mine();
    expect(before.length).toBeGreaterThan(3);
    const sheetId = (await c.worksheetsOf(LIST_GM_ID)).find((w) => w.name.trim() === sheet)!.id;
    // 첫 줄 지움(라인·포인트 비움), 둘째 줄 합부 고침, 맨 아래에 사람이 한 줄 넣음
    const r0 = before[0];
    const r1 = before[1];
    await drive.humanEdit(LIST_GM_ID, sheetId, `F${r0.excelRow}:G${r0.excelRow}`, [["", ""]]);
    await drive.humanEdit(LIST_GM_ID, sheetId, `P${r1.excelRow}`, [["불합격"]]);
    const last = Math.max(...before.map((r) => r.excelRow ?? 0)) + 1;
    await drive.humanEdit(LIST_GM_ID, sheetId, `E${last}:G${last}`, [[isoToExcelSerial("2026-12-03"), "GP-009-750A", "S01"]]);
    await drive.humanEdit(LIST_GM_ID, sheetId, `P${last}`, [["합격"]]);
    const res = await loadLiveList(c, graphConfig(), sheet, getState().records);
    if (!res.ok) throw new Error(res.message);

    await pullFromList(res.table, sheet);

    const after = mine();
    expect(after.find((r) => r.id === r0.id)).toBeUndefined();
    // 10월(오래된 달) 줄: 앱 기록만 맞추고 작업일지·명세서는 다시 계산하지 않는다.
    expect(getState().records.find((r) => r.id === r0.id)).toMatchObject({ deleted: true, sync: "synced" });
    expect(after.find((r) => r.id === r1.id)).toMatchObject({ result: "불합격", sync: "synced" });
    expect(after.find((r) => r.date === "2026-12-03" && r.point === "S01")).toMatchObject({ line: "GP-009-750A", result: "합격", diameter: "750A", excelRow: last, sync: "synced" });
    expect(after.length).toBe(before.length);
    // 다시 해도 더 바뀌지 않는다
    const n = getState().records.length;
    await pullFromList(res.table, sheet);
    expect(getState().records.length).toBe(n);
  });
});

