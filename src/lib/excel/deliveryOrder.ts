import ExcelJS from "exceljs";
import type { TJobState, TOriginalRow } from "@/lib/db";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { findSuplinWorksheet } from "./read";

type TChannel = "kakao" | "admin";
type TKind = "벌크" | "세트";
type TSpec = { variety: string; kind?: TKind; kg?: number; detail?: string; brix?: number };
type TTemplateRow = TSpec & { kind: TKind; kg: number };

const tyvek = "타이벡감귤";
const sweet = "고당";
const specialty = ["레드향", "한라봉", "황금향", "천혜향"];
const royals = "S~M";

const template: TTemplateRow[] = [
  { variety: sweet, kind: "벌크", kg: 2.5, detail: royals, brix: 12 },
  { variety: sweet, kind: "세트", kg: 1.5, detail: royals, brix: 13 },
  { variety: sweet, kind: "세트", kg: 3, detail: royals, brix: 13 },
  { variety: tyvek, kind: "벌크", kg: 1.5, detail: royals },
  { variety: tyvek, kind: "벌크", kg: 2.5, detail: royals },
  { variety: tyvek, kind: "벌크", kg: 4.5, detail: "3S" },
  { variety: tyvek, kind: "벌크", kg: 4.5, detail: royals },
  { variety: tyvek, kind: "벌크", kg: 5, detail: royals },
  { variety: tyvek, kind: "벌크", kg: 9, detail: royals },
  { variety: tyvek, kind: "세트", kg: 1.5, detail: royals },
  { variety: tyvek, kind: "세트", kg: 3, detail: royals },
  { variety: "레드향", kind: "벌크", kg: 2, detail: "9~12입" },
  { variety: "레드향", kind: "세트", kg: 2.5, detail: "7~11입" },
  { variety: "레드향", kind: "세트", kg: 4.5, detail: "13~18입" },
  { variety: "한라봉", kind: "벌크", kg: 2, detail: "8~11입" },
  { variety: "한라봉", kind: "세트", kg: 2.5, detail: "7~11입" },
  { variety: "한라봉", kind: "세트", kg: 4.5, detail: "12~16입" },
  { variety: "황금향", kind: "벌크", kg: 2, detail: "10~15입" },
  { variety: "황금향", kind: "벌크", kg: 2.5, detail: "10~15입" },
  { variety: "황금향", kind: "세트", kg: 2.5, detail: "9~13입" },
  { variety: "황금향", kind: "세트", kg: 4.5, detail: "15~21입" },
  { variety: "천혜향", kind: "세트", kg: 2.5 },
  { variety: "천혜향", kind: "세트", kg: 4.5 },
];

export type TDeliveryRow = {
  variety: string;
  kind: string;
  weight: string;
  kakao: number;
  admin: number;
  newItem?: string;
};

const normalize = (text: string) => text.normalize("NFKC").replace(/\s+/g, " ").trim();
const formatKind = ({ kind, brix }: TSpec) => kind ? `${kind}${brix === undefined ? "" : `(${brix}brix)`}` : "미표기";
const formatWeight = ({ kg, detail }: TSpec) => kg === undefined ? "미표기" : `${kg}${detail ? `(${detail})` : ""}`;

const readChannel = async (job: TJobState): Promise<TChannel | undefined> => {
  const fileName = job.originalFileName.normalize("NFC");
  if (job.suplinSheetName?.normalize("NFC").includes("수플린")) return "kakao";
  const admin = fileName.startsWith("주문서_");
  const kakao = ["수플린", "주문서확인처리", "주문서출력기본양식"].some((keyword) => fileName.includes(keyword));
  if (!admin && kakao) return "kakao";

  // 저장된 작업에 선택 시트명이 없어도 원본에 수플린 시트가 있는지 확인한다.
  if (job.originalWorkbookBuffer) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(job.originalWorkbookBuffer);
    if (findSuplinWorksheet(workbook)) return "kakao";
  }
  if (admin) return "admin";
};

const readVariety = (value: string, channel: TChannel) => {
  if (channel === "admin" && /타이벡|초\s*고당도|1[23]\s*°?\s*brix/i.test(value)) return sweet;
  if (channel === "admin" && /노지/.test(value)) return tyvek;
  if (channel === "kakao" && /고당|1[23]\s*°?\s*brix/i.test(value)) return sweet;
  if (channel === "kakao" && /타이벡/.test(value)) return tyvek;
  return specialty.find((name) => value.includes(name));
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
    const range = /(?:^|[^a-z0-9])([sml]+)\s*[~～–-]\s*([sml]+)(?![a-z0-9])/i.exec(text);
    if (range) return `${range[1].toUpperCase()}~${range[2].toUpperCase()}`;
    return /(?:^|[^a-z0-9])([12]s)(?![a-z0-9])/i.exec(text)?.[1].toUpperCase();
  }
  const count = /(\d+)\s*[~～–-]\s*(\d+)\s*입/.exec(text);
  return count ? `${count[1]}~${count[2]}입` : /\d+\s*입/.exec(text)?.[0].replace(/\s/g, "");
};

const classify = (row: TOriginalRow, channel: TChannel) => {
  const product = normalize(pickColumnText(row, ["상품명", "원본엑셀상품명"]));
  const item = normalize(pickColumnText(row, ["품목명", "어드민품목명", "상품약어"]));
  const option = normalize(pickColumnText(row, ["옵션", "상품옵션", "옵션명"]));
  const parts = (channel === "admin" ? [item, option, product] : [option, item, product]).filter(Boolean);
  const recognized = parts.map((part) => ({ part, variety: readVariety(part, channel) })).find(({ variety }) => variety);
  const variety = recognized?.variety ?? "";
  const weight = parts.map(readWeight).find(Boolean);
  const kg = weight && "kg" in weight ? weight.kg : undefined;
  const brixText = parts.map((part) => /(\d+(?:\.\d+)?)\s*°?\s*brix/i.exec(part)).find(Boolean);
  const brix = brixText ? Number(brixText[1]) : undefined;
  const formText = parts.find((part) => /벌크|세트/.test(part)) ?? "";
  const ambiguousForm = formText.includes("벌크") && formText.includes("세트");
  const explicit: TKind | undefined = ambiguousForm ? undefined : /벌크/.test(formText) ? "벌크" : /세트/.test(formText) ? "세트" : undefined;
  const forceBulk = channel === "admin" && variety === tyvek;
  const highBrix = variety === sweet ? brix ?? (kg === 2.5 ? 12 : kg === 1.5 || kg === 3 ? 13 : undefined) : undefined;
  let kind = explicit;
  if (forceBulk) kind = "벌크";
  else if (!kind && variety === sweet && highBrix) kind = highBrix === 12 ? "벌크" : highBrix === 13 ? "세트" : undefined;
  else if (!kind && variety === tyvek) kind = "벌크";
  else if (!kind && specialty.includes(variety)) kind = kg === 2 ? "벌크" : kg === 2.5 || kg === 4.5 ? "세트" : undefined;

  const detail = parts.map((part) => readDetail(part, variety === tyvek || variety === sweet)).find(Boolean);
  const spec = { variety, kg, kind, brix: highBrix, detail };
  const match = (ambiguousForm && !forceBulk) ? -1 : template.findIndex((candidate) =>
    candidate.variety === variety && candidate.kind === kind && candidate.kg === kg && candidate.brix === highBrix
    && (detail ? !candidate.detail || detail === candidate.detail : candidate.detail !== "3S"));
  const name = channel === "admin" ? item || product : product || item;
  const display = [...new Set([name, option, !option && item !== name ? item : ""].filter(Boolean))].join(" / ") || "품목명 없음";
  return { match, spec, display };
};

export const buildDeliveryOrder = async (jobs: Record<string, TJobState>) => {
  const standardRows: TDeliveryRow[] = template.map((item) => ({
    variety: item.variety, kind: formatKind(item), weight: formatWeight(item), kakao: 0, admin: 0,
  }));
  const unknown = new Map<string, TDeliveryRow>();
  for (const job of Object.values(jobs)) {
    if (!job.originalRows.length) continue;
    const channel = await readChannel(job);
    if (!channel) {
      throw new Error(`${job.originalFileName}: 택배 발주양식의 출처를 판별할 수 없어요. 어드민 주문서 또는 카카오 발주서인지 확인해 주세요.`);
    }
    for (const [index, row] of job.originalRows.entries()) {
      const value = pickColumnText(row, [ORIGINAL_BOX_COL, "수량"]);
      const quantity = Number(value.replace(/,/g, ""));
      if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(value) || !Number.isSafeInteger(quantity)) {
        throw new Error(`${job.originalFileName} ${job.originalRowNumbers?.[index] ?? index + 2}행: 박스수량 또는 수량에 0 이상의 정수가 필요해요.`);
      }
      const { match, spec, display } = classify(row, channel);
      if (match >= 0) {
        standardRows[match][channel] += quantity;
        continue;
      }
      const key = [display.toLowerCase(), spec.variety, formatKind(spec), formatWeight(spec)].join("\u0000");
      const custom = unknown.get(key) ?? {
        variety: spec.variety && !display.includes(spec.variety) ? `${spec.variety} · ${display}` : display,
        kind: formatKind(spec), weight: formatWeight(spec), kakao: 0, admin: 0, newItem: display,
      };
      custom[channel] += quantity;
      unknown.set(key, custom);
    }
  }
  return [...standardRows, ...unknown.values()];
};
