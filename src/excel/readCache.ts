/**
 * 엑셀 읽기 캐시. 같은 파일은 새로고침 한 번에 한 번만 받고, 짧은 시간 안에는 다시 받지 않는다.
 * 「새로 불러오기」는 항상 엑셀에서 다시 읽는다.
 */
import type { GraphClient } from "../sync/graph";

export const READ_TTL_MS = 20_000;

interface Slot<T> {
  at: number;
  etag?: string;
  itemId?: string;
  value: T;
}

const slots = new Map<string, Slot<unknown>>();
const flying = new Map<string, Promise<unknown>>();

export function clearReadCache(): void {
  slots.clear();
  flying.clear();
}

export async function cachedRead<T>(
  key: string,
  opts: { force?: boolean; probe?: () => Promise<string | undefined> },
  load: () => Promise<{ value: T; etag?: string; itemId?: string }>,
): Promise<T> {
  const hit = slots.get(key) as Slot<T> | undefined;
  const fresh = !!hit && Date.now() - hit.at < READ_TTL_MS;
  if (hit && !opts.force && fresh) return hit.value;
  if (!opts.force) {
    const pending = flying.get(key);
    if (pending) return pending as Promise<T>;
  }
  const run = (async () => {
    // 「새로 불러오기」(force)는 항상 다시 읽는다. 파일 eTag 는 웹 엑셀에서 고친 직후 바로 바뀌지 않을 때가 있어
    // (고친 값은 이미 보이는데 eTag 는 그대로) eTag 가 같다고 옛 표를 돌려주면 엑셀과 리스트 탭이 안 맞는다.
    const loaded = await load();
    slots.set(key, { at: Date.now(), etag: loaded.etag, itemId: loaded.itemId, value: loaded.value });
    return loaded.value;
  })();
  flying.set(key, run);
  try {
    return await run;
  } finally {
    if (flying.get(key) === run) flying.delete(key);
  }
}

/** 파일 바이트 하나. 새로고침이어도 eTag 가 같으면 다시 받지 않는다. */
export async function cachedDownload(client: GraphClient, itemId: string, force = false): Promise<Uint8Array> {
  return cachedRead<Uint8Array>(
    `file:${itemId}`,
    {
      force,
      probe: async () => (await client.itemMeta(itemId)).eTag,
    },
    async () => {
      const meta = await client.itemMeta(itemId);
      const bytes = await client.download(meta.id);
      return { value: bytes, etag: meta.eTag, itemId: meta.id };
    },
  );
}
