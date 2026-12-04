import { pointKey, type LineCardState } from "./listCards";
import { orderPointCards } from "./point";

export interface InputCard {
  point: string;
  date: string;
  re?: boolean;
  /** 불합격 포인트를 다시 입력하는 재검사 드래프트. 리스트에 같은 포인트가 있어도 숨기지 않는다. */
  reinspectDraft?: boolean;
  /** 앱 기록 카드(누르기·길게 누르기 되는 카드). 리스트에 같은 포인트가 있으면 리스트 카드 대신 이 카드를 보인다. */
  live?: boolean;
}

export interface ListCard {
  kind: "list";
  key: string;
  point: string;
  re: boolean;
  list: LineCardState;
}

/** 작업일의 카드는 리스트 포인트와 그 날 입력·저장한 포인트뿐이다. 리스트에 있는 포인트의 입력 카드는 리스트 카드 한 장으로 보이고, 재검사 드래프트만 따로 남는다. */
export function mergeListAndInputCards<T extends InputCard>(list: LineCardState[], inputs: T[], workDate: string): (ListCard | T)[] {
  const today = inputs.filter((card) => card.date === workDate);
  // 리스트에 있는 포인트라도 앱 기록 카드가 있으면 그 카드를 보인다(카드 누르기·길게 누르기 기능 유지). 값은 리스트에 맞춰 둔 기록.
  const liveAt = new Set(today.filter((card) => card.live).map((card) => pointKey(card.point)));
  const listed = new Set(list.map((card) => pointKey(card.point)));
  const shownInputs = today.filter((card) => card.reinspectDraft || card.live || !listed.has(pointKey(card.point)));
  const listCards: ListCard[] = list
    .filter((card) => !liveAt.has(pointKey(card.point)))
    .map((card) => ({ kind: "list", key: `list:${card.point}`, point: card.point, re: false, list: card }));
  return orderPointCards<ListCard | T>([...listCards, ...shownInputs]);
}
