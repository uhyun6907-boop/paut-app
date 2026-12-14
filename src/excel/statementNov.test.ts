/**
 * 거래명세서 11월(26.11) 채우기 — 실제 '02_PAUT 거래명세서 (지성, 드림).xlsx' 복사본(fixtures/real-statement.xlsx).
 * 복사본에는 지성군포 2611·지성브레인2611 만 있다. 사용자가 PC 엑셀에서 직접 만든 드림합정26.11·지성 마전 26.11 은
 * 테스트 도우미(userCreatesMonthSheet: 같은 접두어 최근 시트의 표기를 그대로 따름)로 흉내 낸다. 앱은 시트를 만들지 않는다.
 */
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { PASS } from "../domain/types";
import { graphRetry } from "../sync/graph";
import { syncPanelModel } from "../store/syncStatus";
import { fixture, rec } from "../test/realBooks";
import { missingSheetText, missingSheetsText, parseMissingSheetText, restoreStatementOwnership } from "./engine";
import { unzipXlsx, workbookSheets } from "./ooxml";
import { expectedMonthSheetName } from "./statementBook";

beforeAll(() => {
  graphRetry.baseMs = 0;
  graphRetry.maxWaitMs = 0;
});

beforeEach(() => restoreStatementOwnership({}));

describe("거래명세서 11월 시트 이름 — 이 통합 문서의 표기 그대로", () => {
  const names = workbookSheets(unzipXlsx(fixture("real-statement.xlsx"))).map((s) => s.name);

  it("복사본에 이미 있는 11월: 지성군포 2611, 지성브레인2611 (점 없음). 없는 11월: 드림합정26.11, 지성 마전 26.11 (최근 시트 표기)", () => {
    expect(names).toContain("지성군포 2611");
    expect(names).toContain("지성브레인2611");
    expect(expectedMonthSheetName(names, "지성군포", 2026, 11)).toBe("지성군포 2611");
    expect(expectedMonthSheetName(names, "지성브레인", 2026, 11)).toBe("지성브레인2611");
    expect(expectedMonthSheetName(names, "드림합정", 2026, 11)).toBe("드림합정26.11");
    // 'AM' 시트(단가 다름)는 기준으로 쓰지 않는다: 지성 마전 26.8 → 지성 마전 26.11
    expect(expectedMonthSheetName(names, "지성 마전", 2026, 11)).toBe("지성 마전 26.11");
    // 12월은 각 접두어 최근 표기를 따른다
    expect(expectedMonthSheetName(names, "드림합정", 2026, 12)).toBe("드림합정26.12");
    expect(expectedMonthSheetName(names, "지성군포", 2026, 12)).toBe("지성군포 2612");
  });

  it("사용자가 다른 표기(지성군포 26.12)로 만들어도 그 시트를 찾는다", () => {
    const files = unzipXlsx(fixture("real-statement.xlsx"));
    const all = [...workbookSheets(files).map((s) => s.name), "지성군포 26.12"];
    expect(expectedMonthSheetName(all, "지성군포", 2026, 12)).toBe("지성군포 26.12");
  });
});

describe("시트가 없을 때: 'N월 거래명세서 시트를 만들어주세요 (시트 이름)'", () => {
  it("문장 모양: 달은 숫자, 괄호 안은 만들 시트 이름. 여러 시트·여러 달은 달별로 모은다", () => {
    expect(missingSheetText("드림합정26.12", 12)).toBe("12월 거래명세서 시트를 만들어주세요 (드림합정26.12)");
    expect(missingSheetText("지성 마전 26.11", 11)).toBe("11월 거래명세서 시트를 만들어주세요 (지성 마전 26.11)");
    expect(parseMissingSheetText("11월 거래명세서 시트를 만들어주세요 (지성 마전 26.11)")).toEqual({ month: 11, sheets: ["지성 마전 26.11"] });
    expect(
      missingSheetsText([
        { sheet: "지성 마전 26.11", month: 11 },
        { sheet: "드림합정26.11", month: 11 },
        { sheet: "드림합정26.12", month: 12 },
      ]),
    ).toBe("11월 거래명세서 시트를 만들어주세요 (지성 마전 26.11, 드림합정26.11) · 12월 거래명세서 시트를 만들어주세요 (드림합정26.12)");
  });

  it("실패와 함께 있어도 시트 요청은 따로 보인다(prompts)", () => {
    const r = rec("S01", PASS, { date: "2026-12-01", sync: "error" });
    r.steps = {
      list: { status: "error", message: "PC 엑셀에서 파일이 잠겨 있습니다" },
      ilji: { status: "done" },
      statement: { status: "wait", message: "12월 거래명세서 시트를 만들어주세요 (드림합정26.12)" },
    };
    const model = syncPanelModel([r], null, { online: true, syncing: false, mode: "graph" });
    expect(model.tone).toBe("bad");
    expect(model.prompts).toEqual(["12월 거래명세서 시트를 만들어주세요 (드림합정26.12)"]);
  });
});
