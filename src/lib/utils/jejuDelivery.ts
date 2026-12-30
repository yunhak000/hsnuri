import { RECIPIENT_ADDRESS_HEADERS } from "@/lib/constants/excel";
import { normalizeHeader, pickColumnText, toText } from "@/lib/utils/normalize";

type Order = Record<string, unknown>;

const arrivesInJeju = (row: Order) =>
  /^(?:\[?\(?\d{5}\)?\]?\s*)?(?:제주특별자치도|제주도|제주시|서귀포시|제주(?:\s|$))/.test(pickColumnText(row, RECIPIENT_ADDRESS_HEADERS));

const productColumns = new Set(["상품약어", "상품명", "품목명", "원본엑셀상품명", "어드민품목명"]);
export const isReshipment = (row: Order) => Object.entries(row).some(([key, value]) =>
  productColumns.has(normalizeHeader(key)) && /재\s*출고/.test(toText(value).normalize("NFC")));

export const shipmentPriority = (row: Order) => arrivesInJeju(row) ? 0 : isReshipment(row) ? 1 : 2;

export const getJejuDeliverySummary = (rows: Record<string, unknown>[]) => {
  let hasJejuDelivery = false;
  let totalBox = 0;

  for (const row of rows) {
    if (!arrivesInJeju(row)) continue;

    hasJejuDelivery = true;
    const quantityText = pickColumnText(row, ["박스수량", "수량"]);
    const quantity = Number(quantityText.replace(/,/g, ""));
    if (Number.isFinite(quantity)) totalBox += quantity;
  }

  return { hasJejuDelivery, totalBox };
};
