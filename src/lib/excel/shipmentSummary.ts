import type { TJobState } from "@/lib/db";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { pickColumnText } from "@/lib/utils/normalize";
import { countManualCancellations } from "./manualCancellation";

// 주문번호가 같아도 원본 행이 다르면 서로 다른 출고 품목일 수 있다.
export const shipmentLines = (job: TJobState) => {
  const seen = new Set<number>();
  return job.originalRows.map((row, index) => ({ row, index })).filter(({ index }) => {
    const n = job.originalRowNumbers?.[index];
    if (n === undefined) return true;
    if (seen.has(n)) return false;
    seen.add(n);
    return true;
  });
};

export const getShipmentSummary = (job: TJobState) => {
  let boxes = 0;
  for (const { row } of shipmentLines(job)) {
    const quantity = Number(pickColumnText(row, [ORIGINAL_BOX_COL, "수량"]).replace(/,/g, ""));
    if (Number.isFinite(quantity)) boxes += quantity;
  }
  return { boxes, cancelled: (job.autoCancelledOrderCount ?? 0) + countManualCancellations(job) };
};
