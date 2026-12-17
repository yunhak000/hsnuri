import type { TJobState, TOriginalRow } from "@/lib/db";
import { pickColumnText } from "@/lib/utils/normalize";

export const readWeight = (text: string) => {
  const normalized = text.replace(/(\d),(?=\d{3}(?:\D|$))/g, "$1");
  const weights = new Set([...normalized.matchAll(/(\d+(?:\.\d+)?)\s*(kg|킬로그램|g|그램)(?![a-z])/gi)]
    .map(([, amount, unit]) => Number(amount) / (/^(g|그램)$/i.test(unit) ? 1000 : 1)));
  if (weights.size > 1) return { ambiguous: true };
  const [kg] = weights;
  return kg === undefined ? undefined : { kg };
};

const parse = (name: string) => {
  const text = name.normalize("NFKC").replace(/\[[^\]]*\]/g, " ");
  const fruits = new Set(text.match(/레드향|한라봉|황금향|천혜향|카라향|청견|세토카|데코폰|감귤/g));
  const variety = fruits.size === 1 ? [...fruits][0] : !fruits.size && /타이벡/.test(text) ? "감귤" : undefined;
  const kind: "세트" | "벌크" | undefined = text.includes("세트") === text.includes("벌크") ? undefined : text.includes("세트") ? "세트" : "벌크";
  // '3kg 외'는 판매 페이지의 대표 중량이며 해당 주문의 선택 중량이 아니다.
  const weight = /(?:kg|킬로그램|g|그램)\s*외/i.test(text) ? undefined : readWeight(text);
  const kg = weight && "kg" in weight ? weight.kg : undefined;
  return { variety, kind, kg };
};

export function getProductMismatch(row: TOriginalRow) {
  const product = pickColumnText(row, ["상품명", "원본엑셀상품명"]);
  const alias = pickColumnText(row, ["상품약어"]);
  if (!product || !alias) return;
  const actual = parse(product);
  const short = parse(alias);
  const variety = actual.variety && short.variety && actual.variety !== short.variety ? actual.variety : undefined;
  const kind = actual.kind && short.kind && actual.kind !== short.kind ? actual.kind : undefined;
  const kg = actual.kg !== undefined && short.kg !== undefined && actual.kg !== short.kg ? actual.kg : undefined;
  const differences: string[] = [];
  if (variety) differences.push(`품종 ${short.variety} → ${variety}`);
  if (kind) differences.push(`구분 ${short.kind} → ${kind}`);
  if (kg !== undefined) differences.push(`중량 ${short.kg}kg → ${kg}kg`);
  if (!differences.length) return;
  return { product, alias, differences, variety: variety === "감귤" && /타이벡/.test(product) ? "타이벡감귤" : variety, kind, kg };
}

export function collectProductMismatches(jobs: Record<string, TJobState>) {
  return Object.values(jobs).flatMap((job, index) => {
    if (/^(주문서_|개인발주_)/.test(job.originalFileName.normalize("NFC"))) return [];
    return job.originalRows.flatMap((row, i) => {
      const mismatch = getProductMismatch(row);
      return mismatch ? [{ ...mismatch, index, rowNumber: job.originalRowNumbers?.[i] ?? i + 2 }] : [];
    });
  });
}
