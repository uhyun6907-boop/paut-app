import { describe, expect, it, vi } from "vitest";
// @ts-expect-error 워커는 선언 파일 없는 Cloudflare JS 다.
import worker from "../../worker/src/index.js";

function memStore() {
  const map = new Map<string, string>();
  return {
    async put(key: string, value: string) {
      map.set(key, value);
    },
    async get(key: string, type?: string) {
      const value = map.get(key);
      if (value == null) return null;
      return type === "json" ? JSON.parse(value) : value;
    },
    async delete(key: string) {
      map.delete(key);
    },
    async list({ prefix }: { prefix: string }) {
      return { keys: [...map.keys()].filter((name) => name.startsWith(prefix)).map((name) => ({ name })) };
    },
  };
}

async function deviceHash(token: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(token));
  let text = "";
  for (const byte of new Uint8Array(digest)) text += String.fromCharCode(byte);
  return btoa(text).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

async function envWithDevice(extra: Record<string, string> = {}) {
  const STORE = memStore();
  await STORE.put(`dev:${await deviceHash("device-1")}`, JSON.stringify({ email: "field@example.com" }));
  return { STORE, APP_ORIGIN: "https://example.com", ...extra };
}

const call = (env: object, path: string, init: RequestInit = {}) =>
  worker.fetch(new Request(`https://paut.test${path}`, init), env);

describe("워커 입력 보관", () => {
  it("기기 열쇠로 저장하고 같은 열쇠로 읽는다. 웹훅 변수가 없으면 호출하지 않는다", async () => {
    const env = await envWithDevice();
    const spy = vi.spyOn(globalThis, "fetch");
    const saved = await call(env, "/api/entries", {
      method: "POST",
      headers: { authorization: "Bearer device-1", "content-type": "application/json" },
      body: JSON.stringify({ entries: [{ id: "e1", site: "드림 합정주공", date: "2026-12-02", line: "HJ-M-006-350A", point: "S05", result: "합격" }] }),
    });
    expect(saved.status).toBe(200);
    expect(await saved.json()).toMatchObject({ ok: true, ids: ["e1"] });
    expect(spy).not.toHaveBeenCalled();
    const listed = await call(env, "/api/entries", { headers: { authorization: "Bearer device-1" } });
    const body = await listed.json();
    expect(body.entries).toHaveLength(1);
    expect(body.entries[0]).toMatchObject({ id: "e1", point: "S05", email: "field@example.com" });
    spy.mockRestore();
  });

  it("열쇠가 없으면 401", async () => {
    const env = await envWithDevice();
    const res = await call(env, "/api/entries");
    expect(res.status).toBe(401);
  });

  it("BOT_WEBHOOK_URL 과 SECRET 이 둘 다 있으면 HMAC 서명을 붙여 보낸다", async () => {
    const env = await envWithDevice({ BOT_WEBHOOK_URL: "https://bot.example/hook", BOT_WEBHOOK_SECRET: "topsecret" });
    const seen: { url: string; sig: string; body: string }[] = [];
    const spy = vi.spyOn(globalThis, "fetch").mockImplementation(async (input, init) => {
      const url = String(input);
      if (url.includes("bot.example")) {
        seen.push({ url, sig: new Headers(init?.headers).get("x-paut-signature") ?? "", body: String(init?.body ?? "") });
        return new Response("ok");
      }
      return new Response("no", { status: 500 });
    });
    const res = await call(env, "/api/entries", {
      method: "POST",
      headers: { authorization: "Bearer device-1", "content-type": "application/json" },
      body: JSON.stringify({ id: "e2", point: "R05", result: "합격" }),
    });
    expect(res.status).toBe(200);
    expect(seen).toHaveLength(1);
    const key = await crypto.subtle.importKey("raw", new TextEncoder().encode("topsecret"), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
    const mac = await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(seen[0].body));
    const hex = [...new Uint8Array(mac)].map((b) => b.toString(16).padStart(2, "0")).join("");
    expect(seen[0].sig).toBe(hex);
    expect(JSON.parse(seen[0].body).point).toBe("R05");
    spy.mockRestore();
  });
});
