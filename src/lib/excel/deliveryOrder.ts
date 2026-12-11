import ExcelJS from "exceljs";
import type { TJobState, TOriginalRow } from "@/lib/db";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { findSuplinWorksheet } from "./read";

type TChannel = "kakao" | "talkDeal" | "admin";
type TKind = "벌크" | "세트";
type TSpec = { variety: string; kind?: TKind; kg?: number; detail?: string; brix?: number };
type TTemplateRow = TSpec & { kind: TKind; kg: number; weight: string };

const tyvek = "타이벡감귤";
const sweet = "고당";
const specialty = ["레드향", "한라봉", "황금향", "천혜향"];
const royals = "S~M";

const makeRow = (
  variety: string, kind: TKind, kg: number, detail: string | undefined, weight: string, brix?: number,
): TTemplateRow => ({ variety, kind, kg, detail, weight, brix });

const template = [
  makeRow(sweet, "벌크", 2.5, royals, "2.5(S~M)", 12),
  makeRow(sweet, "세트", 3, royals, "3kg(S~M)", 13),
  makeRow(tyvek, "벌크", 1.5, royals, "1.5(S~M)"),
  makeRow(tyvek, "벌크", 2, "2S", "2kg(2S)"),
  makeRow(tyvek, "벌크", 2, royals, "2kg(S~M)"),
  makeRow(tyvek, "벌크", 2, "2L", "2kg(2L)"),
  makeRow(tyvek, "벌크", 2.5, royals, "2.5(S~M)"),
  makeRow(tyvek, "벌크", 3, royals, "3kg(S~M)"),
  makeRow(tyvek, "벌크", 3, "2L", "3kg(2L)"),
  makeRow(tyvek, "벌크", 4.5, "3S", "4.5kg(3S)"),
  makeRow(tyvek, "벌크", 4.5, royals, "4.5kg(S~M)"),
  makeRow(tyvek, "벌크", 4.5, "2L", "4.5kg(2L)"),
  makeRow(tyvek, "벌크", 5, royals, "5kg(S~M)"),
  makeRow(tyvek, "벌크", 9, royals, "9kg(S~M)"),
  makeRow(tyvek, "세트", 1.5, royals, "1.5kg(S~M)"),
  makeRow(tyvek, "세트", 3, royals, "3kg(S~M)"),
  makeRow("레드향", "벌크", 2, "9~12입", "2kg(9~12입)"),
  makeRow("레드향", "세트", 2.5, "7~11입", "2.5kg(7~11입)"),
  makeRow("레드향", "세트", 4.5, "13~18입", "4.5kg(13~18입)"),
  makeRow("한라봉", "벌크", 2, "8~11입", "2kg(8~11입)"),
  makeRow("한라봉", "세트", 2.5, "9~13입", "2.5kg(9~13입)"),
  makeRow("한라봉", "세트", 4.5, "12~16입", "4.5kg(12~16입)"),
  makeRow("황금향", "벌크", 2, "10~15입", "2kg(10~15입)"),
  makeRow("황금향", "벌크", 2.5, "10~15입", "2.5kg(10~15입)"),
  makeRow("황금향", "세트", 2.5, "9~13입", "2.5kg(9~13입)"),
  makeRow("황금향", "세트", 4.5, "15~21입", "4.5kg(15~21입)"),
  makeRow("천혜향", "세트", 2.5, undefined, "2.5kg"),
  makeRow("천혜향", "세트", 4.5, undefined, "4.5kg"),
];

export type TDeliveryRow = {
  variety: string;
  kind: string;
  weight: string;
  kakao: number;
  talkDeal: number;
  admin: number;
  newItem?: string;
};

const normalize = (text: string) => text.normalize("NFKC").replace(/\s+/g, " ").trim();
const stripTags = (text: string) => normalize(text.replace(/\[[^\]]*\]/g, " "));
const formatKind = ({ kind }: TSpec) => kind ?? "미표기";
const formatWeight = ({ kg, detail }: TSpec) => kg === undefined ? "미표기" : `${kg}kg${detail ? `(${detail})` : ""}`;

const readSource = async (job: TJobState): Promise<"admin" | "suplin" | undefined> => {
  const fileName = job.originalFileName.normalize("NFC");
  if (fileName.startsWith("주문서_")) return "admin";
  if (job.suplinSheetName?.normalize("NFC").includes("수플린")
    || ["수플린", "주문서확인처리", "주문서출력기본양식"].some((keyword) => fileName.includes(keyword))) {
    return "suplin";
  }
  if (job.originalWorkbookBuffer) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(job.originalWorkbookBuffer);
    if (findSuplinWorksheet(workbook)) return "suplin";
  }
};

const readTalkDealOption = (product: string, option: string) =>
  /\/\s*중량\s*:\s*(.+)$/i.exec(product)?.[1]
  ?? /^중량\s*:\s*(.+)$/i.exec(option)?.[1];

const isTalkDeal = (row: TOriginalRow, optionText?: string) =>
  ["쇼핑몰명", "매출처", "판매처"].some((header) => pickColumnText(row, [header]).includes("톡딜"))
  || Boolean(optionText && /타이벡\s*감귤/.test(optionText));

const readVariety = (value: string, channel: TChannel) => {
  if (channel === "admin") {
    if (/타이벡|초\s*고당도|\b1[23]\s*°?\s*brix/i.test(value)) return sweet;
    if (/노지/.test(value)) return tyvek;
  } else if (/타이벡/.test(value)) {
    return tyvek;
  }
  const fruit = specialty.find((name) => value.includes(name));
  if (fruit) return fruit;
  if (channel === "admin" && /\b11\s*°?\s*brix/i.test(value)) return tyvek;
  if (channel !== "admin" && /고당|\b1[23]\s*°?\s*brix/i.test(value)) return sweet;
};

const readWeight = (text: string) => {
  const weights = new Set([...text.matchAll(/(\d+(?:\.\d+)?)\s*(kg|킬로그램|g|그램)(?![a-z])/gi)]
    .map(([, amount, unit]) => Number(amount) / (/^(g|그램)$/i.test(unit) ? 1000 : 1)));
  if (weights.size > 1) return { ambiguous: true };
  const [kg] = weights;
  return kg === undefined ? undefined : { kg };
};

const readDetail = (text: string, citrus: boolean) => {
  if (citrus) {
    if (/꼬마과|(?:^|[^a-z0-9])3s(?![a-z0-9])/i.test(text)) return "3S";
    if (/로얄과|(?:^|[^a-z0-9])2?s\s*[~～–-]\s*m(?![a-z0-9])/i.test(text)) return royals;
    if (/중과|(?:^|[^a-z0-9])(?:m\s*[~～–-]\s*l|2l)(?![a-z0-9])/i.test(text)) return "2L";
    if (/소과|(?:^|[^a-z0-9])2s(?![a-z0-9])/i.test(text)) return "2S";
    const grade = /(?:^|[^a-z0-9])((?:\d+[sl]|[sml]{1,2})(?:\s*[~～–-]\s*(?:\d+[sl]|[sml]{1,2}))?)(?![a-z0-9])/i.exec(text);
    return grade?.[1].toUpperCase().replace(/\s/g, "").replace(/[～–-]/g, "~");
  }
  const count = /(\d+)\s*[~～–-]\s*(\d+)\s*입/.exec(text);
  return count ? `${count[1]}~${count[2]}입` : /\d+\s*입/.exec(text)?.[0].replace(/\s/g, "");
};

const classify = (row: TOriginalRow, source: "admin" | "suplin") => {
  const product = normalize(pickColumnText(row, ["상품명", "원본엑셀상품명"]));
  const item = normalize(pickColumnText(row, ["품목명", "어드민품목명"]));
  const alias = normalize(pickColumnText(row, ["상품약어"]));
  const option = normalize(pickColumnText(row, ["옵션", "상품옵션", "옵션명"]));
  const talkDealOption = readTalkDealOption(product, option);
  const channel: TChannel = source === "admin" ? "admin" : isTalkDeal(row, talkDealOption) ? "talkDeal" : "kakao";
  const input = channel === "admin" ? [item, alias, option, product]
    : channel === "talkDeal" && (talkDealOption || option) ? [talkDealOption || option]
    : [alias, option, item, product];
  const parts = input.map(stripTags).filter(Boolean);
  const variety = parts.map((part) => readVariety(part, channel)).find(Boolean) ?? "";
  const weight = parts.map(readWeight).find(Boolean);
  const kg = weight && "kg" in weight ? weight.kg : undefined;
  const brix = parts.map((part) => /\b(12|13)\s*°?\s*brix/i.exec(part)?.[1]).find(Boolean);
  const formText = parts.find((part) => /벌크|세트/.test(part)) ?? "";
  const ambiguousForm = formText.includes("벌크") && formText.includes("세트");
  const explicit: TKind | undefined = ambiguousForm ? undefined : /벌크/.test(formText) ? "벌크" : /세트/.test(formText) ? "세트" : undefined;
  const forceBulk = channel === "admin" && variety === tyvek;
  const highBrix = variety === sweet ? (brix ? Number(brix) : kg === 2.5 ? 12 : kg === 3 ? 13 : undefined) : undefined;
  let kind = explicit;
  if (forceBulk) kind = "벌크";
  else if (!kind && variety === sweet && highBrix) kind = highBrix === 12 ? "벌크" : "세트";
  else if (!kind && variety === tyvek) kind = "벌크";
  else if (!kind && specialty.includes(variety)) kind = kg === 2 ? "벌크" : kg === 2.5 || kg === 4.5 ? "세트" : undefined;

  const citrus = variety === tyvek || variety === sweet;
  const detail = parts.map((part) => readDetail(part, citrus)).find(Boolean) ?? (citrus ? royals : undefined);
  const spec = { variety, kg, kind, brix: highBrix, detail };
  const match = (ambiguousForm && !forceBulk) ? -1 : template.findIndex((candidate) =>
    candidate.variety === variety && candidate.kind === kind && candidate.kg === kg && candidate.brix === highBrix
    && (!citrus || detail === candidate.detail));
  const name = channel === "admin" ? item || alias || product : product || alias || item;
  const display = [...new Set([name, !name.includes("/ 중량:") ? option : "", !option && !product ? item : ""].filter(Boolean))]
    .join(" / ") || "품목명 없음";
  return { channel, match, spec, display };
};

export const buildDeliveryOrder = async (jobs: Record<string, TJobState>) => {
  const standardRows: TDeliveryRow[] = template.map((item) => ({
    variety: item.variety, kind: formatKind(item), weight: item.weight, kakao: 0, talkDeal: 0, admin: 0,
  }));
  const unknown = new Map<string, TDeliveryRow>();
  for (const job of Object.values(jobs)) {
    if (!job.originalRows.length) continue;
    const source = await readSource(job);
    if (!source) {
      throw new Error(`${job.originalFileName}: 택배 발주양식의 출처를 판별할 수 없어요. 어드민 주문서 또는 수플린 발주서인지 확인해 주세요.`);
    }
    for (const [index, row] of job.originalRows.entries()) {
      const value = pickColumnText(row, [ORIGINAL_BOX_COL, "수량"]);
      const quantity = Number(value.replace(/,/g, ""));
      if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(value) || !Number.isSafeInteger(quantity)) {
        throw new Error(`${job.originalFileName} ${job.originalRowNumbers?.[index] ?? index + 2}행: 박스수량 또는 수량에 0 이상의 정수가 필요해요.`);
      }
      const { channel, match, spec, display } = classify(row, source);
      if (match >= 0) {
        standardRows[match][channel] += quantity;
        continue;
      }
      const key = [display.toLowerCase(), spec.variety, formatKind(spec), formatWeight(spec)].join("\u0000");
      const custom = unknown.get(key) ?? {
        variety: spec.variety && !display.includes(spec.variety) ? `${spec.variety} · ${display}` : display,
        kind: formatKind(spec), weight: formatWeight(spec), kakao: 0, talkDeal: 0, admin: 0, newItem: display,
      };
      custom[channel] += quantity;
      unknown.set(key, custom);
    }
  }
  return [...standardRows, ...unknown.values()];
};
