/**
 * 엑셀 읽기 캐시. 같은 파일은 새로고침 한 번에 한 번만 받고, 짧은 시간 안에는 다시 받지 않는다.
 * eTag 가 같으면 본문을 다시 받지 않는다.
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
    if (opts.force && hit?.etag && opts.probe) {
      const etag = await opts.probe().catch(() => undefined);
      if (etag && etag === hit.etag) {
        hit.at = Date.now();
        return hit.value;
      }
    }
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
