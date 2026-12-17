import type { collectProductMismatches } from "../lib/excel/productMismatch";
import { getOriginalLabel } from "../lib/utils/originalLabel";

export function ProductMismatchNotice({ mismatches }: { mismatches: ReturnType<typeof collectProductMismatches> }) {
  if (!mismatches.length) return null;
  return (
    <section role="status" className="rounded-2xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900">
      <h2 className="font-bold">상품명과 상품약어가 다른 주문이 {mismatches.length}건 있습니다.</h2>
      <ul className="my-2 max-h-64 divide-y divide-amber-200 overflow-y-auto">
        {mismatches.map(({ index, rowNumber, product, alias, differences }) => (
          <li key={`${index}-${rowNumber}`} className="break-words py-2">
            <p className="font-bold">{getOriginalLabel(index)} {rowNumber}행 · {differences.join(" · ")}</p>
            <p>상품약어 · {alias}</p>
            <p>상품명 · {product}</p>
          </li>
        ))}
      </ul>
      <p className="font-bold">*상품명을 기준으로 처리하였습니다*</p>
    </section>
  );
}
