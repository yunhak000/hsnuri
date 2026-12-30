import ExcelJS from "exceljs";
import type { TJobState, TOriginalRow } from "@/lib/db";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { getProductGroupName, type ProductSource, getSuplinGiftGroup, isSuplinSource, readTalkDealOption } from "./productGroup";
import { getProductMismatch, readWeight } from "./productMismatch";
import { findSuplinWorksheet, isTalkDealFile } from "./read";

type TChannel = "kakao" | "talkDeal" | "admin" | "personal";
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

const baseTemplate = [
  makeRow(sweet, "벌크", 2.5, royals, "2.5(S~M)", 12),
  makeRow(sweet, "세트", 1.5, royals, "1.5kg(S~M)", 13),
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
  makeRow("레드향", "벌크", 2.5, "10~14입", "2.5kg(10~14입)"),
  makeRow("레드향", "벌크", 2.5, "6~12입", "2.5kg(6~12입)"),
  makeRow("레드향", "벌크", 4, "17~25입", "4kg(17~25입)"),
  makeRow("레드향", "벌크", 4, "10~19입", "4kg(10~19입)"),
  makeRow("레드향", "벌크", 9, "24~42입", "9kg(24~42입)"),
  makeRow("레드향", "세트", 2.5, "7~11입", "2.5kg(7~11입)"),
  makeRow("레드향", "세트", 4.5, "13~18입", "4.5kg(13~18입)"),
  makeRow("한라봉", "벌크", 2, "8~11입", "2kg(8~11입)"),
  makeRow("한라봉", "벌크", 2.5, "9~13입", "2.5kg(9~13입)"),
  makeRow("한라봉", "벌크", 2.5, "6~12입", "2.5kg(6~12입)"),
  makeRow("한라봉", "벌크", 4, "16~22입", "4kg(16~22입)"),
  makeRow("한라봉", "벌크", 4, "10~19입", "4kg(10~19입)"),
  makeRow("한라봉", "벌크", 9, "24~42입", "9kg(24~42입)"),
  makeRow("한라봉", "세트", 2.5, "9~13입", "2.5kg(9~13입)"),
  makeRow("한라봉", "세트", 4.5, "12~16입", "4.5kg(12~16입)"),
  makeRow("황금향", "벌크", 2, "10~15입", "2kg(10~15입)"),
  makeRow("황금향", "벌크", 2.5, "10~15입", "2.5kg(10~15입)"),
  makeRow("황금향", "세트", 2.5, "9~13입", "2.5kg(9~13입)"),
  makeRow("황금향", "세트", 4.5, "15~21입", "4.5kg(15~21입)"),
  makeRow("천혜향", "벌크", 2.5, "6~12입", "2.5kg(6~12입)"),
  makeRow("천혜향", "벌크", 4, "10~19입", "4kg(10~19입)"),
  makeRow("천혜향", "벌크", 9, "24~42입", "9kg(24~42입)"),
  makeRow("천혜향", "세트", 2.5, "7~12입", "2.5kg(7~12입)"),
  makeRow("천혜향", "세트", 4.5, "12~22입", "4.5kg(12~22입)"),
];

export type TDeliveryRow = {
  variety: string;
  kind: string;
  weight: string;
  kakao: number;
  talkDeal: number;
  admin: number;
  personal: number;
  newItem?: string;
};

const normalize = (text: string) => text.normalize("NFKC").replace(/\s+/g, " ").trim();
const stripTags = (text: string) => normalize(text.replace(/\[[^\]]*\]/g, " "));
const formatKind = ({ kind }: TSpec) => kind ?? "미표기";
const formatWeight = ({ kg, detail }: TSpec) => kg === undefined ? "미표기" : `${kg}kg${detail ? `(${detail})` : ""}`;

export const deliverySource = (job: ProductSource) => {
  const fileName = job.originalFileName.normalize("NFC");
  if (fileName.startsWith("주문서_")) return "admin";
  if (fileName.startsWith("개인발주_")) return "personal";
  if (isTalkDealFile(fileName)) return "talkDeal";
  if (fileName.includes("카카오")) return "kakao";
  if (job.talkDeal) return "talkDeal";
  if (isSuplinSource(job)) return "kakao";
};

const readSource = async (job: TJobState): Promise<TChannel | undefined> => {
  const source = deliverySource(job);
  if (source) return source;
  if (job.originalWorkbookBuffer) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(job.originalWorkbookBuffer);
    if (findSuplinWorksheet(workbook)) return "kakao";
  }
};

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

const sweetGiftWeight = (item: string) => {
  if (!/타이벡\s*감귤\s*선물\s*세트/.test(item) || !/\b13\s*°?\s*brix/i.test(item)
    || /벌크|\b12\s*°?\s*brix/i.test(item) || (readDetail(item, true) ?? royals) !== royals) return;
  const kg = readWeight(item)?.kg;
  if (kg && Number.isFinite(kg)) return kg;
};

// 같은 어드민 선물세트의 추가 중량은 이번 산출물에서만 기본 규격 사이에 넣는다.
const deliveryTemplate = (adminRows: TOriginalRow[]) => {
  const template = [...baseTemplate];
  for (const row of adminRows) {
    const kg = sweetGiftWeight(stripTags(pickColumnText(row, ["품목명", "어드민품목명"])));
    if (!kg) continue;
    const index = template.findIndex(r => r.variety !== sweet || (r.kind === "세트" && r.kg >= kg));
    if (template[index].variety === sweet && template[index].kg === kg) continue;
    template.splice(index, 0, makeRow(sweet, "세트", kg, royals, `${kg}kg(S~M)`, 13));
  }
  return template;
};

const classify = (row: TOriginalRow, channel: TChannel, template: TTemplateRow[]) => {
  const product = normalize(pickColumnText(row, ["상품명", "원본엑셀상품명"]));
  const item = normalize(pickColumnText(row, ["품목명", "어드민품목명"]));
  const alias = normalize(pickColumnText(row, ["상품약어"]));
  const option = normalize(pickColumnText(row, ["옵션", "상품옵션", "옵션명"]));
  const selected = readTalkDealOption(product, option) ?? readTalkDealOption(item, "");
  const specOption = selected || option;
  const mismatch = channel === "admin" || channel === "personal" ? undefined : getProductMismatch(row);
  const gift = channel === "kakao" && !mismatch?.variety && getSuplinGiftGroup(stripTags(alias), stripTags(product));
  let input = [alias, option, item, product];
  if (gift) input = [gift, option, item, product];
  if (channel === "admin" || channel === "personal") input = [item, alias, option, product];
  if (channel === "talkDeal") {
    // 규격이 완전한 옵션은 상품명의 다른 중량·등급과 섞지 않는다.
    input = readVariety(specOption, channel) && readWeight(specOption)
      ? [specOption] : [specOption, alias, product, item];
  }
  // 여러 중량을 나열한 한라봉 상품은 실제 선택한 벌크 규격을 사용한다.
  if (selected?.includes("한라봉") && selected.includes("벌크") && readWeight(selected)?.kg === 2.5) {
    input = [selected];
  }
  const parts = input.map(stripTags).filter(Boolean);
  const variety = mismatch?.variety ?? parts.map((part) => readVariety(part, channel)).find(Boolean) ?? "";
  const weight = parts.map(readWeight).find(Boolean);
  const kg = mismatch?.kg ?? (weight && "kg" in weight ? weight.kg : undefined);
  const brix = parts.map((part) => /\b(12|13)\s*°?\s*brix/i.exec(part)?.[1]).find(Boolean);
  const formText = mismatch?.kind ?? parts.find((part) => /벌크|세트/.test(part)) ?? "";
  const ambiguousForm = formText.includes("벌크") && formText.includes("세트");
  const explicit: TKind | undefined = ambiguousForm ? undefined : /벌크/.test(formText) ? "벌크" : /세트/.test(formText) ? "세트" : undefined;
  const forceBulk = channel === "admin" && variety === tyvek;
  const highBrix = variety === sweet ? (brix ? Number(brix) : kg === 2.5 ? 12 : (kg === 1.5 || kg === 3) ? 13 : undefined) : undefined;
  const citrus = variety === tyvek || variety === sweet;
  const detailParts = mismatch?.variety ? [stripTags(product), stripTags(option)] : parts;
  const detail = (!citrus && !selected && readDetail(product, false)) || detailParts.map((part) => readDetail(part, citrus)).find(Boolean) || (citrus ? royals : undefined);
  let kind = explicit;
  if (forceBulk) kind = "벌크";
  else if (!kind && variety === sweet && highBrix) kind = highBrix === 12 ? "벌크" : "세트";
  else if (!kind && variety === tyvek) kind = "벌크";
  else if (!kind && ["레드향", "한라봉", "천혜향"].includes(variety)
    && (kg === 9 || kg === 4 || (kg === 2.5 && detail === "6~12입"))) kind = "벌크";
  else if (!kind && variety === "레드향" && kg === 2.5 && detail === "10~14입") kind = "벌크";
  else if (!kind && specialty.includes(variety)) kind = kg === 2 ? "벌크" : kg === 2.5 || kg === 4.5 ? "세트" : undefined;

  const spec = { variety, kg, kind, brix: highBrix, detail };
  // 기존 입수 기본값은 유지하고 같은 중량에 정확히 일치하는 입수가 있으면 그 행을 우선한다.
  const exactDetail = !citrus && detail && template.some(candidate =>
    candidate.variety === variety && candidate.kind === kind && candidate.kg === kg && candidate.detail === detail);
  const match = (ambiguousForm && !forceBulk) ? -1 : template.findIndex((candidate) =>
    candidate.variety === variety && candidate.kind === kind && candidate.kg === kg && candidate.brix === highBrix
    && ((!citrus && !exactDetail) || detail === candidate.detail)
    && (baseTemplate.includes(candidate) || (channel === "admin" && sweetGiftWeight(stripTags(item)) === kg)));
  const name = (channel === "admin" ? item || stripTags(alias) || product : product || stripTags(alias) || item)
    .replace(/\[\s*재\s*출고\s*\]/g, "").trim();
  const display = [...new Set([name, !name.includes("/ 중량:") ? option : "", !option && !product ? item : ""].filter(Boolean))]
    .join(" / ") || "품목명 없음";
  const key = match >= 0 ? match : [display.toLowerCase(), spec.variety, formatKind(spec), formatWeight(spec)].join("\u0000");
  return { channel, key, spec, display };
};

export const kakaoOrderSpec = (row: TOriginalRow, talkDeal: boolean) =>
  classify(row, talkDeal ? "talkDeal" : "kakao", baseTemplate).spec;

// 기본 행은 양식 순서, 신규 행은 처음 등장한 순서로 원본 하나 안에서만 묶는다.
export const groupShipmentRows = (rows: TOriginalRow[], job?: ProductSource) => {
  const source = job && deliverySource(job);
  const template = deliveryTemplate(source === "admin" ? rows : []);
  const standardNames = template.map(({ variety, kind, weight }) =>
    [variety, kind, weight.replace(/^(\d+(?:\.\d+)?)\(/, "$1kg(")].join("_"));
  const groups = new Map<string, TOriginalRow[]>();
  const customNames = new Map<string, string>();
  if (source) {
    for (const name of standardNames) groups.set(name, []);
  }

  const groupName = (row: TOriginalRow) => {
    if (!source) return getProductMismatch(row)?.product ?? getProductGroupName(row, job);
    const { key, display } = classify(row, source, template);
    if (typeof key === "number") return standardNames[key];
    const existing = customNames.get(key);
    if (existing) return existing;
    let name = display;
    let n = 2;
    while (groups.has(name)) name = `${display} (${n++})`;
    customNames.set(key, name);
    return name;
  };

  for (const row of rows) {
    const name = groupName(row);
    if (!name) continue;
    const group = groups.get(name) ?? [];
    group.push(row);
    groups.set(name, group);
  }
  for (const [name, group] of groups) {
    if (!group.length) groups.delete(name);
  }
  return groups;
};

export const buildDeliveryOrder = async (jobs: Record<string, TJobState>) => {
  const template = deliveryTemplate(Object.values(jobs).flatMap(job => deliverySource(job) === "admin" ? job.originalRows : []));
  const standardRows: TDeliveryRow[] = template.map((item) => ({
    variety: item.variety, kind: formatKind(item), weight: item.weight, kakao: 0, talkDeal: 0, admin: 0, personal: 0,
  }));
  const unknown = new Map<string, TDeliveryRow>();
  for (const job of Object.values(jobs)) {
    if (!job.originalRows.length) continue;
    const source = await readSource(job);
    if (!source) {
      throw new Error(`${job.originalFileName}: 택배 발주양식의 출처를 판별할 수 없어요. 어드민·톡딜·카카오 원본 또는 개인발주_로 시작하는 파일인지 확인해 주세요.`);
    }
    for (const [index, row] of job.originalRows.entries()) {
      const value = pickColumnText(row, [ORIGINAL_BOX_COL, "수량"]);
      const quantity = Number(value.replace(/,/g, ""));
      if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(value) || !Number.isSafeInteger(quantity)) {
        throw new Error(`${job.originalFileName} ${job.originalRowNumbers?.[index] ?? index + 2}행: 박스수량 또는 수량에 0 이상의 정수가 필요해요.`);
      }
      const { channel, key, spec, display } = classify(row, source, template);
      if (typeof key === "number") {
        standardRows[key][channel] += quantity;
        continue;
      }
      const custom = unknown.get(key) ?? {
        variety: spec.variety && !display.includes(spec.variety) ? `${spec.variety} · ${display}` : display,
        kind: formatKind(spec), weight: formatWeight(spec), kakao: 0, talkDeal: 0, admin: 0, personal: 0, newItem: display,
      };
      custom[channel] += quantity;
      unknown.set(key, custom);
    }
  }
  return [...standardRows, ...unknown.values()];
};
