import type { TJobState } from "@/lib/db";
import { ORIGINAL_BOX_COL } from "@/lib/constants/excel";
import { normalizeHeader, toText } from "@/lib/utils/normalize";
import { countManualCancellations } from "./manualCancellation";

export const getShipmentSummary = (job: TJobState) => {
  const quantityHeader = job.originalHeaders.find((header) => normalizeHeader(header) === ORIGINAL_BOX_COL)
    ?? job.originalHeaders.find((header) => normalizeHeader(header) === "수량");
  let boxes = 0;
  if (quantityHeader) {
    for (const row of job.originalRows) {
      const quantity = Number(toText(row[quantityHeader]).replace(/,/g, "").trim());
      if (Number.isFinite(quantity)) boxes += quantity;
    }
  }
  return { boxes, cancelled: (job.autoCancelledOrderCount ?? 0) + countManualCancellations(job) };
};
