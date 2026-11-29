export type FavoriteKind = "od" | "jacket";
export type Favorites = Record<FavoriteKind, readonly number[]>;

export const FAVORITES_KEY = "paut-ref-favorites";
export const NO_FAVORITES: Favorites = { od: [], jacket: [] };

function numbers(value: unknown): number[] {
  return Array.isArray(value) ? value.filter((v): v is number => typeof v === "number" && Number.isFinite(v)) : [];
}

export function loadFavorites(): Favorites {
  try {
    const parsed: unknown = JSON.parse(localStorage.getItem(FAVORITES_KEY) ?? "null");
    if (parsed == null || typeof parsed !== "object") return NO_FAVORITES;
    const { od, jacket } = parsed as Record<string, unknown>;
    return { od: numbers(od), jacket: numbers(jacket) };
  } catch {
    return NO_FAVORITES;
  }
}

export function saveFavorites(favorites: Favorites): void {
  try { localStorage.setItem(FAVORITES_KEY, JSON.stringify(favorites)); } catch { /* 저장 불가 */ }
}

export function toggleFavorite(favorites: Favorites, kind: FavoriteKind, id: number): Favorites {
  const ids = favorites[kind];
  return { ...favorites, [kind]: ids.includes(id) ? ids.filter((v) => v !== id) : [...ids, id] };
}
