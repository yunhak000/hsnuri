import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { extractKg } from "@/lib/utils/sort";
import { makeDatedFileName } from "@/lib/utils/filename";
import { pickColumnText } from "@/lib/utils/normalize";
import { deliverySource, groupShipmentRows } from "./deliveryOrder";
import { getFruitKey, type ProductSource } from "./productGroup";

type TRow = Record<string, unknown>;

export type TAggregateRow = {
  itemName: string;
  totalBox: number;
  kg: number | null;
  fruitKey: string;
};

const extractCultivationKey = (itemName: string) => {
  if (itemName.includes("타이벡")) return "타이벡";
  if (itemName.includes("노지")) return "노지";
  return "";
};

export const buildAggregateRows = (originalRows: TRow[], source?: ProductSource): TAggregateRow[] => {
  const groups = groupShipmentRows(originalRows, source);
  const result = Array.from(groups, ([itemName, rows]) => ({
    itemName,
    totalBox: rows.reduce((sum, row) => {
      const qty = Number(pickColumnText(row, [ORIGINAL_BOX_COL, "수량"]).replace(/,/g, ""));
      return sum + (Number.isFinite(qty) ? qty : 0);
    }, 0),
    kg: extractKg(itemName),
    fruitKey: getFruitKey(itemName),
  }));

  if (source && deliverySource(source)) return result;

  // 타이벡 최우선 → 과일 종류 → 재배 유형별 묶음 → kg 오름차순 → 품목명
  result.sort((a, b) => {
    const aCultivation = extractCultivationKey(a.itemName);
    const bCultivation = extractCultivationKey(b.itemName);
    const tyvekPriority = Number(bCultivation === "타이벡") - Number(aCultivation === "타이벡");
    if (tyvekPriority !== 0) return tyvekPriority;

    const fk = a.fruitKey.localeCompare(b.fruitKey, "ko");
    if (fk !== 0) return fk;

    const cultivation = aCultivation.localeCompare(bCultivation, "ko");
    if (cultivation !== 0) return cultivation;

    const ak = a.kg ?? Number.POSITIVE_INFINITY;
    const bk = b.kg ?? Number.POSITIVE_INFINITY;
    if (ak !== bk) return ak - bk;

    return a.itemName.localeCompare(b.itemName, "ko");
  });

  return result;
};

export const downloadAggregateExcel = async (aggregateRows: TAggregateRow[]) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("품목별 집계");

  worksheet.columns = [
    { header: "상품분류", key: "itemName", width: 70 },
    { header: "총 박스수량", key: "totalBox", width: 16 },
  ];

  aggregateRows.forEach((row) => {
    worksheet.addRow({
      itemName: row.itemName,
      totalBox: row.totalBox,
    });
  });

  worksheet.getRow(1).font = { bold: true };

  // (필터 제거 정책이면 autoFilter는 없애는 게 맞음)
  // worksheet.autoFilter = ...

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer]), makeDatedFileName("한섬누리_품목별_집계.xlsx"));
};
