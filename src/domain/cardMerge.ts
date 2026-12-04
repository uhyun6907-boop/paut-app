import { pointKey, type LineCardState } from "./listCards";
import { orderPointCards } from "./point";

export interface InputCard {
  point: string;
  /** 기록의 검사일. 드래프트는 작업일의 새 입력이라 null. */
  date: string | null;
  re?: boolean;
  /** 불합격 포인트를 다시 입력하는 재검사 드래프트. 리스트에 같은 포인트가 있어도 숨기지 않는다. */
  reinspectDraft?: boolean;
}

export interface ListCard {
  kind: "list";
  key: string;
  point: string;
  re: boolean;
  list: LineCardState;
}

/** 리스트 카드와 같은 포인트인 작업일 기록·드래프트는 리스트 카드 한 장으로 보인다. 다른 날짜 기록과 재검사 드래프트는 그대로 둔다. */
export function mergeListAndInputCards<T extends InputCard>(list: LineCardState[], inputs: T[], workDate: string): (ListCard | T)[] {
  const listed = new Set(list.map((card) => pointKey(card.point)));
  const shownInputs = inputs.filter((card) => card.reinspectDraft || !((card.date ?? workDate) === workDate && listed.has(pointKey(card.point))));
  const listCards: ListCard[] = list.map((card) => ({ kind: "list", key: `list:${card.point}`, point: card.point, re: false, list: card }));
  return orderPointCards<ListCard | T>([...listCards, ...shownInputs]);
}
