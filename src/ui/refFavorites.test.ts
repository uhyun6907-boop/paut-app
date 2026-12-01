import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { beforeEach, describe, expect, it, vi } from "vitest";

const bag = new Map<string, string>();
vi.stubGlobal("localStorage", {
  getItem: (k: string) => bag.get(k) ?? null,
  setItem: (k: string, v: string) => void bag.set(k, String(v)),
  removeItem: (k: string) => void bag.delete(k),
});

import { RefScreen } from "./RefScreen";
import { FAVORITES_KEY, loadFavorites, saveFavorites, toggleFavorite } from "./refFavorites";

beforeEach(() => bag.clear());

describe("참고 즐겨찾기 저장", () => {
  it("없거나 깨진 값이면 빈 즐겨찾기", () => {
    expect(loadFavorites()).toEqual({ od: [], jacket: [] });
    for (const raw of ["", "{oops", "null", "42", '"od"', '{"od":"4","jacket":{}}']) {
      bag.set(FAVORITES_KEY, raw);
      expect(loadFavorites()).toEqual({ od: [], jacket: [] });
    }
    bag.set(FAVORITES_KEY, '{"od":[4,"x",null,2.5]}');
    expect(loadFavorites()).toEqual({ od: [4, 2.5], jacket: [] });
  });

  it("누르면 추가, 다시 누르면 해제되고 새로 읽어도 남는다", () => {
    const added = toggleFavorite(loadFavorites(), "od", 4);
    saveFavorites(added);
    expect(JSON.parse(bag.get(FAVORITES_KEY)!)).toEqual({ od: [4], jacket: [] });
    expect(loadFavorites()).toEqual({ od: [4], jacket: [] });
    saveFavorites(toggleFavorite(loadFavorites(), "od", 4));
    expect(loadFavorites()).toEqual({ od: [], jacket: [] });
  });

  it("외경과 이중보온관 즐겨찾기는 섞이지 않는다", () => {
    saveFavorites(toggleFavorite(toggleFavorite(loadFavorites(), "od", 4), "jacket", 100));
    expect(loadFavorites()).toEqual({ od: [4], jacket: [100] });
    saveFavorites(toggleFavorite(loadFavorites(), "jacket", 4));
    expect(loadFavorites()).toEqual({ od: [4], jacket: [100, 4] });
  });
});

describe("참고 화면 즐겨찾기", () => {
  const render = () => renderToStaticMarkup(createElement(RefScreen));

  it("즐겨찾기가 없으면 섹션 없이 한 줄 안내만", () => {
    const html = render();
    expect(html).not.toContain("즐겨찾기</div>");
    expect(html).not.toContain("fav-section");
    expect(html.match(/<p class="fav-hint">[^<]*<\/p>/g)).toEqual(["<p class=\"fav-hint\">☆ 별을 누르면 위에 모아 둡니다</p>"]);
    expect(html).not.toContain("★");
  });

  it("즐겨찾기는 위에 관경 순서로 모이고 전체 목록에도 채운 별로 남는다", () => {
    bag.set(FAVORITES_KEY, JSON.stringify({ od: [4, 1, 999], jacket: [100] }));
    const html = render();
    expect(html).not.toContain("fav-hint");
    const section = html.match(/<section class="fav-section">(.*?)<\/section>/)![1];
    expect(section.startsWith('<div class="section-title">즐겨찾기</div>')).toBe(true);
    const labels = [...section.matchAll(/<button class="size-btn" type="button">([^<]*)<small>/g)].map((m) => m[1]);
    expect(labels).toEqual(["1&quot; / 25A", "4&quot; / 100A"]);
    expect(html.indexOf("fav-section")).toBeLessThan(html.indexOf("3/8&quot; / 10A"));

    const full = html.slice(html.indexOf("</section>"));
    const starOf = (label: string) => full.match(new RegExp(`${label}<small>[^<]*</small></button><button class="([^"]*)"`))![1];
    expect(starOf("4&quot; / 100A")).toBe("fav-star on");
    expect(starOf("1&quot; / 25A")).toBe("fav-star on");
    expect(starOf("2&quot; / 50A")).toBe("fav-star");
    expect(full.match(/fav-star on/g)).toHaveLength(2);
  });
});
