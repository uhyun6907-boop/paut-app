export type ResultKind = "합격" | "불합격";

/** saved: 저장해 봇에 넘겼고 아직 리스트에 안 보임(앱은 엑셀에 쓰지 않는다). 리스트에 그 줄이 보이면 리스트 값으로 바뀐다. */
export type SyncStatus = "local" | "pending" | "syncing" | "saved" | "synced" | "error";

/** 동기화 대상 파일. 각각 따로 성공·실패한다. */
export type SyncFile = "list" | "ilji" | "statement";

export const SYNC_FILES: readonly SyncFile[] = ["list", "ilji", "statement"];

export const SYNC_FILE_LABEL: Record<SyncFile, string> = {
  list: "검사리스트",
  ilji: "작업일지",
  statement: "거래명세서",
};

/**
 * 검사리스트 묶음. 둘 다 기본으로 '02_NDT 리스트/PAUT NDT 리스트.xlsx' 한 파일(LIST_MERGED_FILE)의 시트들이다.
 * - list: 평택 현장 시트(택지·브레인·합정주공·화양)
 * - listGm: 군포·마전 PA 시트(LIST_GM_SHEETS)
 * 기록의 steps.list 는 "자기 리스트에 반영됨"을 뜻한다(어느 쪽인지는 listBookOf).
 */
export type ListBookKind = "list" | "listGm";

export const LIST_BOOKS: readonly ListBookKind[] = ["list", "listGm"];

export const LIST_BOOK_LABEL: Record<ListBookKind, string> = {
  list: "검사리스트(평택)",
  listGm: "검사리스트(군포·마전)",
};

/** 아전 거래명세서(01, .xlsx). 아전 군포 PA 의 명세서는 이 파일에 쓴다. 설정에서 .xlsx 를 고르지 않았으면 이 파일. */
export const STATEMENT_AJ_FILE = {
  id: "73DF94A06E5230E0!sae0729551b7b46248f894aa660cba409",
  name: "01_PAUT 거래명세서 (아전).xlsx",
} as const;

/**
 * 평택·군포 리스트를 합친 파일(OneDrive '02_NDT 리스트' 폴더). 예전 두 파일
 * '평택에너지(택지,브레인,합정주공) NDT 리스트.xlsx'·'PAUT NDT 리스트(군포, 마전).xlsx' 를 대신한다.
 * 설정에서 다른 파일을 고르면 그 값이 우선.
 */
export const LIST_MERGED_FILE = {
  id: "73DF94A06E5230E0!s9a29450994984c97baafa28f1ea77efb",
  name: "PAUT NDT 리스트.xlsx",
} as const;

/** 군포·마전 PA 시트를 읽는 기본 파일 = 합본. */
export const LIST_GM_FILE = LIST_MERGED_FILE;

/** 군포·마전 PA 시트(listGm 쪽). 합본에는 '지성 마전 PA' 가 없지만 끝난 현장이라 매핑은 남긴다. */
export const LIST_GM_SHEETS: readonly string[] = ["지성 군포 PA", "아전 군포 PA", "지성 마전 PA"];

/** 기록 하나가 파일 하나에 반영된 상태. 없으면 아직 안 보냄. */
export interface FileStep {
  /** wait: 실패가 아니라 기다림(예: 거래명세서에 그 달 시트가 아직 없음). 다음 동기화 때 다시 쓴다. */
  status: "done" | "error" | "skip" | "wait";
  /** 실패 이유(한국어), 건너뛴 이유 또는 기다리는 이유. */
  message?: string;
  at?: number;
}

export type FileSteps = Partial<Record<SyncFile, FileStep>>;

/** 마지막 동기화 결과. IndexedDB 에 남아 앱을 다시 켜도 보인다. */
export interface SyncReport {
  at: number;
  offline?: boolean;
  files: Record<SyncFile, { status: "ok" | "error" | "skip" | "idle"; message?: string; count?: number }>;
  /** 검사리스트 파일별 결과(이번에 다룬 파일만). files.list 는 두 리스트를 합친 결과. */
  lists?: Partial<Record<ListBookKind, { status: "ok" | "error" | "skip" | "idle"; message?: string; count?: number }>>;
  /** 리스트 숫자 점검에서 안 맞은 것(앱 기록 수 ≠ 리스트 줄 수, 같은 포인트 두 줄). 다시 점검해 맞으면 사라진다. */
  listChecks?: ListCheckIssue[];
  /** 이번 동기화에서 점검한 키(시트|날짜|라인). 지난 점검 결과를 지울 때 쓴다. */
  listChecked?: string[];
}

export interface ListCheckIssue {
  /** 시트|YYYY-MM-DD|라인 */
  key: string;
  /** 예: "아전 군포 11/17 AJ-750A: 앱 12개 · 리스트 14줄 (S06 2줄, R12 2줄)" */
  text: string;
}

/** 그날 작업일지에 쓸 검사자·근무시간. 저장할 때 날짜별로 남긴다. */
export interface DayStaff {
  dayType: "평일" | "공휴일";
  insp1: string;
  insp2: string;
  timeStart: string;
  timeEnd: string;
  /** 현장별 값(siteStaff)에만: 그날 어느 「저장」으로 들어갔는지. 같은 값인 현장끼리만 작업일지 한 줄, 다르면 다른 줄. */
  group?: number;
}

export interface InspectionRecord {
  id: string;
  site: string;
  sheetName: string;
  date: string;
  line: string;
  point: string;
  result: ResultKind | string;
  /** 청구·개소에 쓰는 관경. 라인에서 마지막 `숫자A`를 우선합니다. */
  diameter: string;
  material: string;
  sch: string;
  reportNo: string;
  reportDate: string;
  defectNo: string;
  drawingNo: string;
  weldNo: string;
  rtSheets: string;
  flawType: string;
  flawLen: string;
  note: string;
  issued: string;
  src: "xlsx" | "user";
  /** 이 기록이 들어갈 검사리스트 파일. 없으면 시트 이름으로 정한다(listBookOf). */
  listBook?: ListBookKind;
  excelRow?: number;
  sync: SyncStatus;
  syncError?: string;
  /** 파일별 반영 상태. 리스트는 됐는데 작업일지가 실패하면 작업일지만 다시 보낸다. */
  steps?: FileSteps;
  /** 거래명세서를 건너뛴 이유 등 */
  syncNote?: string;
  deleted?: boolean;
  /**
   * 카드를 길게 눌러 날짜를 바꾼 뒤 아직 엑셀에 다 반영되지 않았을 때, 바꾸기 전 날짜들.
   * 동기화가 그 날짜(작업일지)·그 달(거래명세서)도 다시 계산해 옛 자리에 남은 개수를 지운다. 반영되면 지운다.
   */
  movedFrom?: string[];
  ts: number;
  /** sync 가 "local" 인 동안만 있다: 처음 미저장이 되기 직전(마지막 저장) 모습. 초기화가 이 모습으로 되돌린다. */
  lastSaved?: SavedRecord;
}

export type SavedRecord = Omit<InspectionRecord, "lastSaved">;

export interface SiteBundle {
  site: string;
  sheetName: string;
  records: InspectionRecord[];
}

/** 마지막 「저장」이 바꾼 것. 「방금 저장 되돌리기」가 이 모습으로 되돌린다. */
export interface LastCommit {
  at: number;
  /** added: 이번 저장으로 처음 들어간 기록 · changed: 고친 기록(before = 저장 전 모습) · deleted: 지운 기록(before = 지우기 전) */
  items: { id: string; kind: "added" | "changed" | "deleted"; before?: SavedRecord; after?: SavedRecord }[];
  /** 이번 저장 전 그날 검사자·시간(없었으면 null) */
  dayStaff?: { date: string; prev: DayStaff | null; after?: DayStaff };
  /** 저장한 날짜(작업 날짜)·현장 — 저장 기록 탭에 보인다 */
  date?: string;
  sites?: string[];
  /** 저장 기록 탭에서 취소한 때 */
  undoneAt?: number;
}

export interface DayMeta {
  workDate: string;
  /** 마지막 저장(되돌리기용). 되돌리거나 다음 저장을 하면 바뀐다. */
  lastCommit?: LastCommit;
  /** 그날·현장별 검사자·시간(`YYYY-MM-DD|현장`). 같은 날 다른 사람이 다른 현장을 따로 저장하면 각자 값 — 작업일지에 다른 줄로 쓴다. */
  siteStaff?: Record<string, DayStaff>;
  /** 「기록 다 지우고 리스트에서 새로 받기」를 한 판(한 번만 자동으로 한다). */
  listResetOn?: string;
  /** 저장 기록(최근 것 먼저, 최대 COMMIT_HISTORY 개). 저장 기록 탭에서 덩어리째 보고 취소한다. */
  commits?: LastCommit[];
  /** 작업 날짜를 마지막으로 오늘과 맞춰 본 날. 이 날이 지나기 전에는 작업 날짜를 저절로 바꾸지 않는다. */
  workDateCheckedOn?: string;
  dayType: "평일" | "공휴일";
  insp1: string;
  /** 빈 문자열이면 혼자 검사. 작업일지 둘째 칸은 비운다. */
  insp2: string;
  /** 날짜별 검사자 2. 빈 문자열은 혼자. */
  insp2ByDate?: Record<string, string>;
  timeStart: string;
  timeEnd: string;
  lastSite: string;
  activeLine: string;
  prefix: string;
  /** 라인별 진행 방향. 키는 `현장||라인`. */
  directionByLine?: Record<string, "up" | "down">;
  /** 날짜별로 저장 당시의 검사자·근무시간. 다른 날 기록을 나중에 보낼 때 그날 값을 쓴다. */
  dayStaff?: Record<string, DayStaff>;
  /** 아직 저장하지 않은 회색 카드. 키는 `현장||라인||접두어`. */
  draftCards?: Record<string, DraftCard[]>;
  /** 현장별 마지막 저장(또는 초기화) 때의 회색 카드. 초기화가 이 모습으로 되돌린다. */
  draftBaseline?: Record<string, Record<string, DraftCard[]>>;
}

/** 저장 전 카드. reinspectOf 가 있으면 그 불합격 행의 재검사(같은 포인트 번호). */
export interface DraftCard {
  id: string;
  point: string;
  reinspectOf?: string;
}

export interface SiteMapping {
  site: string;
  /** 작업일지 관경/개소 열 이름. 없는 현장은 '그 외'. */
  iljiColumn: string;
  /** 이 현장 명세서를 쓰는 파일. 없으면 거래명세서(02, 지성·드림). */
  statementBook?: "statementAj";
  /** 거래명세서 시트 이름 앞부분. 비어 있으면 시트를 만들지 않습니다. */
  statementPrefix: string;
  /** 사용자가 접두어를 확인했거나, 파일에서 시트를 찾았으면 true. */
  prefixConfirmed: boolean;
  /** 원/M. null 이면 금액을 쓰지 않습니다. */
  unitPrice: number | null;
  priceConfirmed: boolean;
  priceNote: string;
}

/** 설정에 저장한 OneDrive 파일. */
export interface DriveFile {
  id: string;
  name: string;
}

export interface AppConfig {
  clientId: string;
  syncMode: "demo" | "graph";
  files: {
    list: DriveFile | null;
    /** 군포·마전 리스트. 예전 설정에는 없다(undefined → 합본 LIST_GM_FILE). */
    listGm?: DriveFile | null;
    ilji: DriveFile | null;
    statement: DriveFile | null;
    /** 아전·승재 거래명세서(01). 예전 설정에는 없다(undefined → STATEMENT_AJ_FILE 이름으로 찾기). */
    statementAj?: DriveFile | null;
  };
  mappings: SiteMapping[];
  /** 관경(A) → 용접길이(m) */
  weldLengths: Record<string, number>;
  inspectors: string[];
  /** 목록에 직접 추가한 검사자. */
  addedInspectors?: string[];
}

export interface BillLine {
  date: string;
  diameter: string;
  count: number;
  lengthM: number | null;
  qtyM: number | null;
  unitPrice: number;
  amount: number | null;
}

export interface Bill {
  lines: BillLine[];
  totalM: number;
  supply: number;
  vat: number;
  grand: number;
  missingLengths: string[];
}

export const ILJI_COLUMNS = [
  "지성 브레인연계",
  "지성 마전",
  "지성 군포",
  "드림 합정주공",
  "아전 군포",
  "그 외",
] as const;

export type IljiColumn = (typeof ILJI_COLUMNS)[number];

export const PASS = "합격";
export const FAIL = "불합격";
