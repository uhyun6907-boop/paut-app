/**
 * 저장한 입력을 워커로 보낸다. 워커 주소나 기기 열쇠가 없으면 조용히 넘긴다(엑셀에는 쓰지 않음).
 */
import type { InspectionRecord } from "../domain/types";
import { backendEnabled, backendUrl, deviceToken } from "./backend";

/** worker 의 POST /api/entries 는 한 번에 100개까지만 받는다. */
const WORKER_BATCH = 100;

export interface BotEntry {
  id: string;
  site: string;
  sheetName: string;
  date: string;
  line: string;
  point: string;
  result: string;
  diameter: string;
  material: string;
  ts: number;
  deleted: boolean;
}

export function entryPayload(rec: InspectionRecord): BotEntry {
  return {
    id: rec.id,
    site: rec.site,
    sheetName: rec.sheetName,
    date: rec.date,
    line: rec.line,
    point: rec.point,
    result: rec.result,
    diameter: rec.diameter,
    material: rec.material,
    ts: rec.ts,
    deleted: !!rec.deleted,
  };
}

export async function queueBotEntries(recs: InspectionRecord[]): Promise<void> {
  if (!recs.length || !backendEnabled()) return;
  const device = deviceToken();
  if (!device) return;
  for (let at = 0; at < recs.length; at += WORKER_BATCH) {
    await fetch(`${backendUrl()}/api/entries`, {
      method: "POST",
      headers: { authorization: `Bearer ${device}`, "content-type": "application/json" },
      body: JSON.stringify({ entries: recs.slice(at, at + WORKER_BATCH).map(entryPayload) }),
    }).catch(() => undefined);
  }
}
