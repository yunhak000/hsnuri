import { ORIGINAL_ITEM_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { extractKg } from "@/lib/utils/sort";

const fruitKeywords = ["천혜향", "한라봉", "레드향", "감귤", "황금향", "카라향", "청견", "세토카", "데코폰"];
const stripPrefixTags = (name: string) => name.replace(/^(?:\s*(?:\[[^\]]*\]|［[^］]*］))+\s*/, "");

const hasVariety = (name: string) =>
  /타이벡|노지|고당/.test(name) || fruitKeywords.some((fruit) => name.includes(fruit));

export const getFruitKey = (name: string) =>
  fruitKeywords.find((fruit) => name.includes(fruit)) ?? name.split(/\s+/)[0];

export type ProductSource = { originalFileName: string; suplinSheetName?: string; talkDeal?: boolean };

export const isSuplinSource = (source: ProductSource) => {
  const file = source.originalFileName.normalize("NFC");
  return !file.startsWith("주문서_") && (source.suplinSheetName?.normalize("NFC").includes("수플린")
    || ["수플린", "주문서확인처리", "주문서출력기본양식"].some((keyword) => file.includes(keyword)));
};

export const readTalkDealOption = (product: string, option: string) =>
  /\/\s*중량\s*:\s*(.+)$/i.exec(product)?.[1]
  ?? /^중량\s*:\s*(.+)$/i.exec(option)?.[1];

export const isTalkDeal = (row: Record<string, unknown>, optionText?: string) =>
  ["쇼핑몰명", "매출처", "판매처"].some((header) => pickColumnText(row, [header]).includes("톡딜"))
  || Boolean(optionText && /타이벡\s*감귤/.test(optionText));

export const getSuplinGiftGroup = (alias: string, product: string) => {
  const key = stripPrefixTags((alias || product).normalize("NFKC")).replace(/[\s_]/g, "").toLowerCase();
  const productKey = stripPrefixTags(product.normalize("NFKC")).replace(/[\s_"“”]/g, "").toLowerCase();
  if (/^(?:수플린)?고당도제주직송하우스감귤선물세트총1\.5kg\(로얄과\/12brix이상\)$/.test(productKey)) {
    return "타이벡 감귤 선물세트 1.5kg";
  }
  const weight = /^(?:\(세트\)(?:하우스|타이벡)감귤|타이벡감귤(?:선물)?세트)(1\.5|3)kg$/.exec(key)?.[1];
  if (weight) return `타이벡 감귤 선물세트 ${weight}kg`;
  if (!alias && key === "고당도제주직송감귤선물세트총3kg(로얄과/12brix이상)") return "타이벡 감귤 선물세트 3kg";
};
export const getProductGroupName = (row: Record<string, unknown>, source?: ProductSource) => {
  const rawAlias = pickColumnText(row, ["상품약어"]);
  const alias = stripPrefixTags(rawAlias);
  const product = stripPrefixTags(pickColumnText(row, ["상품명"]))
    || stripPrefixTags(pickColumnText(row, ["원본엑셀상품명"]));
  if (!source || isSuplinSource(source)) {
    const gift = getSuplinGiftGroup(alias, product);
    if (gift) {
      const option = pickColumnText(row, ["옵션", "상품옵션", "옵션명"]);
      if (!isTalkDeal(row, readTalkDealOption(product, option))) return gift;
    }
  }
  if (hasVariety(alias) && extractKg(alias) !== null) return alias;

  const item = stripPrefixTags(pickColumnText(row, [ORIGINAL_ITEM_COL]));
  if (!rawAlias) return item || product;
  if (!alias) return product || item || "품목명 없음";

  const specifiedName = [product, item].find((name) => extractKg(name) !== null || hasVariety(name));
  return specifiedName || (alias !== rawAlias ? product || item || alias : alias);
};
