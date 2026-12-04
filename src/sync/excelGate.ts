/**
 * 앱은 엑셀을 읽기만 한다. 저장은 입력 탭과 워커 대기열에 남고, 엑셀 칸은 봇이 넣는다.
 * vitest 만 기존 쓰기 경로(동기화·칸 수정 테스트)를 그대로 돌리기 위해 예외다.
 */
export function excelWritesAllowed(): boolean {
  const flag = import.meta.env.VITEST;
  return flag === true || flag === "true";
}
