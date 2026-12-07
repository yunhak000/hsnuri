import { RECIPIENT_ADDRESS_HEADERS } from "@/lib/constants/excel";
import { normalizeHeader, pickColumnText, toText } from "@/lib/utils/normalize";

export const getJejuDeliverySummary = (rows: Record<string, unknown>[]) => {
  let hasJejuDelivery = false;
  let totalBox = 0;

  for (const row of rows) {
    const address = pickColumnText(row, RECIPIENT_ADDRESS_HEADERS);
    if (!/제주도|제주특별자치도/.test(address)) continue;

    hasJejuDelivery = true;
    const quantityKey = Object.keys(row).find((key) => normalizeHeader(key) === "박스수량");
    const fallbackQuantityKey = Object.keys(row).find((key) => normalizeHeader(key) === "수량");
    const boxText = toText(quantityKey ? row[quantityKey] : undefined).trim();
    const quantityText = boxText || toText(fallbackQuantityKey ? row[fallbackQuantityKey] : undefined).trim();
    const quantity = Number(quantityText.replace(/,/g, ""));
    if (Number.isFinite(quantity)) totalBox += quantity;
  }

  return { hasJejuDelivery, totalBox };
};
