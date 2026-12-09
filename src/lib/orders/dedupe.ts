import { normalizeHeader, pickColumnText } from "@/lib/utils/normalize";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import type { TOrderRecord } from "./types";

const ITEM_CANDIDATES = ["상품약어", "품목명", "상품명"] as const;

/**
 * 같은 주문 안에서 상품 행을 구분하는 값.
 * 주문번호만으로 합치면 한 주문의 여러 상품이 사라지므로 "주문번호 + 품목"을 쓴다.
 * 수량은 넣지 않는다. 같은 주문·같은 품목의 수량이 바뀌면 새 행이 아니라 기존 행을 갱신한다.
 */
export const getApiRowSignature = (row: TOrderRecord) => {
  const orderKey = getOriginalOrderKey(row);
  if (!orderKey) return "";
  const itemName = normalizeHeader(pickColumnText(row, ITEM_CANDIDATES));
  return `${orderKey}\u0001${itemName}`;
};

export type TMergeRowsResult = {
  rows: TOrderRecord[];
  added: number;
  updated: number;
  /** 들어온 행 중 주문번호/품목이 없어 버린 행 */
  skipped: number;
};

/**
 * 같은 사이트를 같은 기간으로 다시 조회했을 때 중복 행이 쌓이지 않도록 병합한다.
 * - 처음 보는 (주문번호, 품목)은 뒤에 추가
 * - 이미 있는 (주문번호, 품목)은 기존 행을 유지한 채 값만 갱신 (운송장 등 기존 열 보존)
 */
export const mergeApiRows = (
  existingRows: readonly TOrderRecord[],
  incomingRows: readonly TOrderRecord[],
): TMergeRowsResult => {
  const rows = existingRows.map((row) => ({ ...row }));
  const indexBySignature = new Map<string, number>();
  rows.forEach((row, index) => {
    const signature = getApiRowSignature(row);
    if (signature) indexBySignature.set(signature, index);
  });

  let added = 0;
  let updated = 0;
  let skipped = 0;

  for (const incoming of incomingRows) {
    const signature = getApiRowSignature(incoming);
    if (!signature) {
      skipped += 1;
      continue;
    }
    const index = indexBySignature.get(signature);
    if (index === undefined) {
      indexBySignature.set(signature, rows.length);
      rows.push({ ...incoming });
      added += 1;
      continue;
    }
    rows[index] = { ...rows[index], ...incoming };
    updated += 1;
  }

  return { rows, added, updated, skipped };
};
