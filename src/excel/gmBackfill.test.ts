/**
 * 마전·아전 기록이 군포·마전 리스트에 하나도 없던 문제(2026-11-13).
 * 원인: 군포·마전 리스트가 연결되기 전에 '새 현장'으로 직접 추가한 현장('지성 마전'·'아전 군포', PA 없음)의 기록은
 * 평택 리스트로 보내졌다(그 파일에는 시트가 없어 실패 또는 리스트 단계가 끝난 것으로 남음). 군포·마전 리스트는
 * 이런 기록을 다시 확인하지 않아 한 번도 쓰이지 않았다.
 * 고친 뒤: 앱을 열면(OneDrive 로그인 상태) 그 기록을 군포·마전 PA 시트로 옮겨, Y(앱 ID)·날짜+라인+포인트로 확인하고
 * 빠진 것만 날짜 → 라인 → 포인트(S 다음 R) 순으로 마지막 행 아래에 쓴다. 실제 파일 복사본 + 가짜 Graph 로만 시험한다.
 */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { graphRetry } from "../sync/graph";
import { restoreStatementOwnership } from "./engine";
import { gmSheetOf, listBookOf } from "./listBook";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});
beforeEach(() => restoreStatementOwnership({}));

describe("군포·마전 리스트 백필(마전·아전 기록이 없던 문제)", () => {
  it("이름 맞추기: '지성 마전'·'지성마전'·'아전 군포 PA' → PA 시트, RT 시트·평택 현장은 아님", () => {
    expect(gmSheetOf("지성 마전")).toBe("지성 마전 PA");
    expect(gmSheetOf("지성마전")).toBe("지성 마전 PA");
    expect(gmSheetOf(" 아전 군포 ")).toBe("아전 군포 PA");
    expect(gmSheetOf("지성 군포 PA")).toBe("지성 군포 PA");
    expect(gmSheetOf("지성마전 RT")).toBeNull();
    expect(gmSheetOf("드림 합정주공")).toBeNull();
    expect(listBookOf({ sheetName: "지성 마전", site: "지성 마전" })).toBe("listGm");
    expect(listBookOf({ sheetName: " 드림 합정주공" })).toBe("list");
  });

});
