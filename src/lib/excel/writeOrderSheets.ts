import { shipmentPriority, isReshipment } from "@/lib/utils/jejuDelivery";
import { shipmentLines } from "./shipmentSummary";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import type { TJobState } from "@/lib/db";
import { makeDatedFileName } from "@/lib/utils/filename";
import { normalizeHeader, toText } from "@/lib/utils/normalize";
import { deliverySource, kakaoOrderSpec } from "./deliveryOrder";
import { addOrderPivot, type PivotValue } from "./orderPivot";

export const supportsOrderSheets = (job: TJobState) => {
  const source = deliverySource(job);
  return source === "kakao" || source === "talkDeal";
};

const sequence = ["타이벡감귤세트", "타이벡감귤벌크", "레드향벌크", "레드향세트", "한라봉벌크", "한라봉세트", "천혜향벌크", "천혜향세트"];

const baseAlias = (text: string) => text.normalize("NFKC")
  .replace(/(?:\[[^\]]*재\s*출고[^\]]*\]|\([^)]*재\s*출고[^)]*\)|재\s*출고)/g, "")
  .replace(/[\s_]/g, "").toLowerCase();

type Group = {
  key: string;
  rank: number;
  kg: number;
  label: string;
  isResend: boolean;
  count: number;
  rows: PivotValue[][];
};

function sheetName(book: ExcelJS.Workbook, group: Group) {
  const base = group.label.replace(/[\\/*?:[\]']/g, " ").trim() || "기타";
  for (let i = 1; ; i++) {
    const suffix = (group.isResend ? "_재출고" : "") + (i > 1 ? String(i) : "") + "_" + group.count;
    const name = base.slice(0, 31 - suffix.length) + suffix;
    if (!book.worksheets.some(sheet => sheet.name.toLowerCase() === name.toLowerCase())) return name;
  }
}

function addOrders(book: ExcelJS.Workbook, name: string, headers: string[], rows: PivotValue[][], color: string, showHeader = true) {
  const sheet = book.addWorksheet(name, {
    properties: { tabColor: { argb: color } }, views: showHeader ? [{ state: "frozen", ySplit: 1 }] : [],
  });
  sheet.columns = headers.map(header => ({
    header: showHeader ? header : undefined, width: /주소|메세지|메시지|상품명|옵션/.test(header) ? 52 :
      /번호|요청일|상품약어|일시/.test(header) ? 27 : /수량|^No\./.test(header) ? 9 : 16,
  }));
  sheet.addRows(rows);
  headers.forEach((header, i) => {
    if (!/^(운송장번호|송장번호)(?:\(\d+\))?$/.test(normalizeHeader(header))) return;
    sheet.getColumn(i + 1).eachCell((cell, n) => {
      if ((showHeader && n === 1) || !cell.text.trim()) return;
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
    });
  });
  if (!showHeader) return sheet;
  sheet.autoFilter = { from: "A1", to: sheet.getCell(1, headers.length).address };
  const header = sheet.getRow(1);
  header.height = 24;
  header.font = { name: "맑은 고딕", bold: true, color: { argb: "FFFFFFFF" } };
  header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF185949" } };
  header.alignment = { vertical: "middle", horizontal: "center" };
  return sheet;
}

export async function buildOrderSheets(job: TJobState) {
  if (!supportsOrderSheets(job) || !job.originalRows.length) throw new Error("출고할 카카오·원우 주문이 없습니다.");
  const talk = deliverySource(job) === "talkDeal";
  const headers = job.originalHeaders;
  const normalized = Array.from(headers, normalizeHeader);
  if (normalized.includes("") || new Set(normalized).size !== headers.length) {
    throw new Error("피벗을 만들려면 원본 첫 행의 빈 열 이름이나 중복된 열 이름을 확인해 주세요.");
  }
  const [alias, product, quantity] = ["상품약어", "상품명", normalized.includes("박스수량") ? "박스수량" : "수량"].map(field => {
    const index = normalized.indexOf(field);
    if (index < 0) throw new Error(`피벗에 필요한 ‘${field}’ 열이 없습니다.`);
    return index;
  });
  const groups = new Map<string, Group>();
  const ordered = shipmentLines(job).map(line => ({ ...line, priority: shipmentPriority(line.row) }))
    .sort((a, b) => a.priority - b.priority);
  const data = ordered.map(({ row, index }) => {
    const values = headers.map((header, i) => {
      const v = row[header];
      return typeof v === "number" && i !== alias && i !== product ? v : toText(v);
    });
    const raw = String(values[quantity]).trim() || String(values[normalized.indexOf("수량")] ?? "").trim();
    const count = Number(raw.replace(/,/g, ""));
    if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(raw) || !Number.isSafeInteger(count)) {
      throw new Error(`원본 ${job.originalRowNumbers?.[index] ?? index + 2}행의 수량을 확인해 주세요.`);
    }
    values[quantity] = count;
    const short = String(values[alias]);
    const name = String(values[product]);
    const isResend = isReshipment(row);
    const id = JSON.stringify([short.toLowerCase(), isResend, isResend || !short.trim() ? name : ""]);
    let group = groups.get(id);
    if (!group) {
      const spec = kakaoOrderSpec(row, talk);
      const kind = spec.kind ?? "";
      const priority = sequence.indexOf(spec.variety + kind);
      const house = /하우스/.test(short);
      const label = priority < 0 ? short || name :
        `${house ? "하" : spec.variety[0]}${spec.kg ?? ""}${kind}`;
      group = {
        key: baseAlias(short) || baseAlias(name),
        rank: priority < 0 ? sequence.length : priority, kg: spec.kg ?? Infinity,
        label, isResend, count: 0, rows: [],
      };
      groups.set(id, group);
    }
    group.rows.push(values);
    group.count += count;
    return values;
  });

  const book = new ExcelJS.Workbook();
  if (!talk) addOrders(book, job.suplinSheetName || "수플린", headers, data, "FF3964A3", false);
  const all = [...groups.values()];
  const regular = all.filter(g => !g.isResend);
  const main = [...regular];
  const adjacent = new Map<Group, Group[]>();
  for (const group of all.filter(g => g.isResend)) {
    const parent = regular.find(item => item.key === group.key)
      ?? regular.find(item => item.label === group.label && item.rank === group.rank);
    if (!parent) main.push(group);
    else {
      group.label = parent.label;
      const list = adjacent.get(parent) ?? [];
      list.push(group);
      adjacent.set(parent, list);
    }
  }
  main.sort((a, b) => a.rank - b.rank || a.kg - b.kg || a.label.localeCompare(b.label, "ko"));
  for (const group of main.flatMap(g => [g, ...(adjacent.get(g) ?? [])])) {
    addOrders(book, sheetName(book, group), headers, group.rows, group.isResend ? "FFE59A28" : "FF25816A");
  }
  const sheet = book.addWorksheet("Sheet1");
  if (talk) {
    const source = addOrders(book, job.suplinSheetName || "주문서확인처리_원우_발주양식", headers, data, "FF3964A3");
    return addOrderPivot(book, sheet, source, { headers, data, alias, product, quantity });
  }
  // 헤더 없는 수플린 첫 행도 새로 고침할 때 집계되도록 피벗 전용 범위만 별도로 둔다.
  const source = book.addWorksheet("_피벗원본", { state: "veryHidden" });
  const fields = ["상품약어", "상품명", "박스수량"];
  const records = data.map(row => [row[alias], row[product], row[quantity]]);
  source.addRow(fields);
  source.addRows(records);
  return addOrderPivot(book, sheet, source, { headers: fields, data: records, alias: 0, product: 1, quantity: 2 });
}

export async function downloadOrderSheets(job: TJobState, label: string, final: boolean) {
  const buffer = await buildOrderSheets(job);
  const filename = final
    ? `${job.originalFileName.replace(/\.xlsx$/i, "")}_품목별주문서_운송장반영.xlsx`
    : makeDatedFileName(`한섬누리_${label.replace(/\s/g, "")}_품목별주문서.xlsx`);
  saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    filename);
}
