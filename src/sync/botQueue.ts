/**
 * 저장한 입력을 워커로 보낸다. 워커 주소나 기기 열쇠가 없으면 조용히 넘긴다(엑셀에는 쓰지 않음).
 */
import type { InspectionRecord } from "../domain/types";
import { backendEnabled, backendUrl } from "./backend";

const DEVICE_KEY = "paut-device-token";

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
  let device: string | null = null;
  try {
    device = localStorage.getItem(DEVICE_KEY);
  } catch {
    device = null;
  }
  if (!device) return;
  await fetch(`${backendUrl()}/api/entries`, {
    method: "POST",
    headers: { authorization: `Bearer ${device}`, "content-type": "application/json" },
    body: JSON.stringify({ entries: recs.map(entryPayload) }),
  }).catch(() => undefined);
}
