import { pickColumnText } from "@/lib/utils/normalize";

export type TUnmatchedRow = {
  customerOrderNo: string;
  tracking: string;
  itemName?: string;
  source?: "원본" | "회신";
  sourceFileName?: string;
  rowNumber?: number;
  reason?: string;
};

const names = ["품목명", "상품명", "품목", "원본엑셀상품명", "어드민품목명", "상품약어"];
const specs = ["옵션", "상품옵션", "옵션명", "규격"];
export const itemHeaders = [...names, ...specs];

export const readItemName = (row: Record<string, unknown>) => {
  const name = pickColumnText(row, names);
  const spec = pickColumnText(row, specs);
  return [name, spec && !name.includes(spec) ? spec : ""].filter(Boolean).join(" / ");
};

export const joinItems = (items: string[]) => [...new Set(items.filter(Boolean))].join(" · ");

export const displayItem = (row: TUnmatchedRow) => row.itemName || "(없음)";
