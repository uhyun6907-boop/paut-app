/**
 * 화면 확인용 가짜 리스트. 실제 OneDrive 가 없어도 카드가 실제 리스트와 같게 보이게 한다(값은 실제 리스트에서 옮김).
 * 합정 11/25 = S01–S04 · R01–R04(R04 만 불합격 뒤 합격 = 재검사). 12/1 = S07 S09 S12 S14 · R07 R09 R12 R14.
 * 12/2 = S05 S06 S08 · R05 R06 R08(S05·S06 은 합격 두 줄, 재검사 아님). 12/3 = S10 S11 S13 · R10 R11 R13, HJ-M-007-200A S01 · R01.
 * 아전 군포 11/17 = S07–S12 · R07–R12, 12/1 = S13–S20 · R13–R20.
 */
import type { ListPointRow } from "../domain/listCards";

export const MOCK_HJ_LINE = "HJ-M-006-350A";
export const MOCK_GP_LINE = "GP-002-750A";
export const MOCK_HJ_SITE = "드림 합정주공";

const row = (date: string, line: string, point: string, result = "합격"): ListPointRow => ({ date, line, point, result });

function points(date: string, line: string, labels: string[]): ListPointRow[] {
  return labels.map((point) => row(date, line, point));
}

function range(prefix: string, from: number, to: number): string[] {
  return Array.from({ length: to - from + 1 }, (_, i) => `${prefix}${String(from + i).padStart(2, "0")}`);
}

export function mockRowsForSite(site: string): ListPointRow[] {
  if (site.includes("군포")) return mockGunpoRows();
  if (site.includes("마전")) return mockMajeonRows();
  return mockHapjeongRows();
}

export function mockHapjeongRows(): ListPointRow[] {
  return [
    ...points("2026-11-25", MOCK_HJ_LINE, ["S01", "S02", "S03", "S04", "R01", "R02", "R03"]),
    row("2026-11-25", MOCK_HJ_LINE, "R04", "불합격"),
    row("2026-11-25", MOCK_HJ_LINE, "R04"),
    row("2026-11-25", MOCK_HJ_LINE, "R04"),
    ...points("2026-12-01", MOCK_HJ_LINE, ["S07", "S09", "S12", "S14", "R07", "R09", "R12", "R14"]),
    ...points("2026-12-02", MOCK_HJ_LINE, ["S05", "S06", "S08", "R05", "R06", "R08", "S05", "S06"]),
    ...points("2026-12-03", MOCK_HJ_LINE, ["S10", "S11", "S13", "R10", "R11", "R13"]),
    ...points("2026-12-03", "HJ-M-007-200A", ["S01", "R01"]),
  ];
}

export function mockGunpoRows(): ListPointRow[] {
  return [
    ...points("2026-11-17", MOCK_GP_LINE, [...range("S", 7, 12), ...range("R", 7, 12)]),
    ...points("2026-12-01", MOCK_GP_LINE, [...range("S", 13, 20), ...range("R", 13, 20)]),
  ];
}

export function mockMajeonRows(): ListPointRow[] {
  return points("2026-12-01", "MJ-001-200A", [...range("S", 1, 3), ...range("R", 1, 3)]);
}
