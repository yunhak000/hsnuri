import { RECIPIENT_ADDRESS_HEADERS, RECIPIENT_NAME_HEADERS } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";

export type TUnmatchedRow = {
  customerOrderNo: string;
  tracking: string;
  itemName?: string;
  quantity?: number;
  recipient?: string;
  address?: string;
  source?: "원본" | "회신";
  sourceFileName?: string;
  rowNumber?: number;
  reason?: string;
};

const names = ["품목명", "상품명", "품목", "원본엑셀상품명", "어드민품목명", "상품약어"];
const specs = ["옵션", "상품옵션", "옵션명", "규격"];
const recipientNames = [...RECIPIENT_NAME_HEADERS, "수령인명", "받는분이름", "수취인성명", "수령인성명", "성명"];
const addresses = [...RECIPIENT_ADDRESS_HEADERS, "수령인주소", "배송주소"];
const quantities = ["박스수량", "수량", "주문수량"];
export const itemHeaders = [...names, ...specs, ...quantities, ...recipientNames, ...addresses];

export const readItemName = (row: Record<string, unknown>) => {
  const name = pickColumnText(row, names);
  const spec = pickColumnText(row, specs);
  return [name, spec && !name.includes(spec) ? spec : ""].filter(Boolean).join(" / ");
};

export const joinItems = (items: string[]) => [...new Set(items.filter(Boolean))].join(" · ");

export const displayItem = (row: TUnmatchedRow) => row.itemName || "(없음)";

export const readOrderDetails = (row: Record<string, unknown>) => {
  const raw = pickColumnText(row, quantities).replace(/,/g, "");
  return {
    itemName: readItemName(row),
    quantity: raw && Number.isFinite(Number(raw)) ? Number(raw) : undefined,
    recipient: pickColumnText(row, recipientNames),
    address: pickColumnText(row, addresses),
  };
};

type OrderDetails = Pick<TUnmatchedRow, "itemName" | "quantity" | "recipient" | "address">;

export const combineOrderDetails = (rows: OrderDetails[]) => {
  const values = rows.flatMap(row => row.quantity == null ? [] : [row.quantity]);
  const distinct = (field: "itemName" | "recipient" | "address") =>
    joinItems(rows.flatMap(row => row[field]?.split(" · ") ?? []));
  return {
    itemName: distinct("itemName"),
    quantity: values.length ? values.reduce((sum, value) => sum + value, 0) : undefined,
    recipient: distinct("recipient"),
    address: distinct("address"),
  };
};
