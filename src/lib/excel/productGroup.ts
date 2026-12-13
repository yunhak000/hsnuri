import { ORIGINAL_ITEM_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { extractKg } from "@/lib/utils/sort";

const fruitKeywords = ["천혜향", "한라봉", "레드향", "감귤", "황금향", "카라향", "청견", "세토카", "데코폰"];
const stripPrefixTags = (name: string) => name.replace(/^(?:\s*(?:\[[^\]]*\]|［[^］]*］))+\s*/, "");

const hasVariety = (name: string) =>
  /타이벡|노지|고당/.test(name) || fruitKeywords.some((fruit) => name.includes(fruit));

export const getFruitKey = (name: string) =>
  fruitKeywords.find((fruit) => name.includes(fruit)) ?? name.split(/\s+/)[0];

export const getProductGroupName = (row: Record<string, unknown>) => {
  const rawAlias = pickColumnText(row, ["상품약어"]);
  const alias = stripPrefixTags(rawAlias);
  if (hasVariety(alias) && extractKg(alias) !== null) return alias;

  const product = stripPrefixTags(pickColumnText(row, ["상품명"]))
    || stripPrefixTags(pickColumnText(row, ["원본엑셀상품명"]));
  const item = stripPrefixTags(pickColumnText(row, [ORIGINAL_ITEM_COL]));
  if (!rawAlias) return item || product;
  if (!alias) return product || item || "품목명 없음";

  const specifiedName = [product, item].find((name) => extractKg(name) !== null || hasVariety(name));
  return specifiedName || (alias !== rawAlias ? product || item || alias : alias);
};
