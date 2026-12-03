/**
 * 화면 확인용 가짜 리스트. 실제 OneDrive 가 없어도 카드 체크가 예시와 같게 보이게 한다.
 * 합정 12/2 = S05 S06 S08 R05 R06 R08 (S06 은 재검사로 두 줄).
 * 합정 11/25 = 8(라인이 둘이라 라인만 세면 4). 아전 11/17 = 12(한 라인만 세면 11), 12/1 = 16.
 */
import type { ListPointRow } from "../domain/listCards";

export const MOCK_HJ_LINE = "HJ-M-006-350A";
export const MOCK_HJ_LINE_PREV = "HJ-M-005-350A";
export const MOCK_GP_LINE = "GP-002-750A";
export const MOCK_GP_LINE_EXTRA = "GP-003-750A";
export const MOCK_HJ_SITE = "드림 합정주공";
export const MOCK_GP_SITE = "아전 군포 PA";

const row = (date: string, line: string, point: string, result = "합격"): ListPointRow => ({ date, line, point, result });

function pair(date: string, line: string, nums: number[]): ListPointRow[] {
  const out: ListPointRow[] = [];
  for (const n of nums) {
    const label = String(n).padStart(2, "0");
    out.push(row(date, line, `S${label}`));
    out.push(row(date, line, `R${label}`));
  }
  return out;
}

export function mockRowsForSite(site: string): ListPointRow[] {
  if (site.includes("군포")) return mockGunpoRows();
  if (site.includes("마전")) return mockMajeonRows();
  return mockHapjeongRows();
}

/** 합정. 11/25 는 두 라인에 4개씩(날짜 합계 8). 12/2 는 고유 6, S06 재검사. */
export function mockHapjeongRows(): ListPointRow[] {
  return [
    ...pair("2026-11-25", MOCK_HJ_LINE_PREV, [1, 2]),
    ...pair("2026-11-25", MOCK_HJ_LINE, [3, 4]),
    ...pair("2026-12-01", MOCK_HJ_LINE, [1, 2, 3, 4]),
    row("2026-12-02", MOCK_HJ_LINE, "S05"),
    row("2026-12-02", MOCK_HJ_LINE, "S06", "불합격"),
    row("2026-12-02", MOCK_HJ_LINE, "S06", "합격"),
    row("2026-12-02", MOCK_HJ_LINE, "S08"),
    row("2026-12-02", MOCK_HJ_LINE, "R05"),
    row("2026-12-02", MOCK_HJ_LINE, "R06"),
    row("2026-12-02", MOCK_HJ_LINE, "R08"),
    row("2026-12-03", MOCK_HJ_LINE, "S09"),
    row("2026-12-03", MOCK_HJ_LINE, "S11"),
    row("2026-12-03", MOCK_HJ_LINE, "R09"),
  ];
}

/**
 * 아전 군포. 11/17 고유 12인데 주 라인만 세면 11.
 * 12/1 은 S01–S08 · R01–R08 = 16.
 */
export function mockGunpoRows(): ListPointRow[] {
  const main = ["S01", "S02", "S03", "S04", "S05", "S06", "R01", "R02", "R03", "R04", "R05"];
  return [
    ...main.map((point) => row("2026-11-17", MOCK_GP_LINE, point)),
    row("2026-11-17", MOCK_GP_LINE_EXTRA, "R06"),
    ...pair("2026-12-01", MOCK_GP_LINE, [1, 2, 3, 4, 5, 6, 7, 8]),
  ];
}

export function mockMajeonRows(): ListPointRow[] {
  return pair("2026-12-01", "MJ-001-200A", [1, 2, 3]);
}
