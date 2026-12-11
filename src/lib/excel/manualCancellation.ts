import type { TJobState, TOriginalRow, TWorkspace } from "@/lib/db";
import { ORIGINAL_ORDER_KEY_COLS, RECIPIENT_ADDRESS_HEADERS, RECIPIENT_NAME_HEADERS } from "@/lib/constants/excel";
import { normalizeHeader, pickColumnText, toText } from "@/lib/utils/normalize";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";

type TOrderSelection = { source: string; orderKey: string };

const buyerHeaders = ["주문자명", "주문자성명", "주문자", "구매자명", "구매자"] as const;
const recipientHeaders = [...RECIPIENT_NAME_HEADERS, "수령인명", "받는분이름", "수취인성명"];
const orderNumberHeaders = new Set(
  [...ORIGINAL_ORDER_KEY_COLS, "사방넷 주문번호", "거래처주문번호", "주문번호"].map(normalizeHeader),
);

export const getCancellationOrderDetails = (row: TOriginalRow) => ({
  recipient: pickColumnText(row, recipientHeaders),
  buyer: pickColumnText(row, buyerHeaders),
  address: pickColumnText(row, RECIPIENT_ADDRESS_HEADERS),
  item: pickColumnText(row, ["상품명", "원본엑셀상품명", "품목명", "상품약어"]),
});

export const findCancellationOrders = (jobs: TWorkspace["jobs"], query: string) => {
  const term = normalizeHeader(query).toLowerCase();
  if (!term) return [];
  const results: Array<TOrderSelection & { rows: ReturnType<typeof getCancellationOrderDetails>[] }> = [];
  for (const [source, job] of Object.entries(jobs)) {
    const orders = new Map<string, { matches: boolean; rows: ReturnType<typeof getCancellationOrderDetails>[] }>();
    for (const row of job.originalRows) {
      const key = getOriginalOrderKey(row);
      if (!key) continue;
      const order = orders.get(key) ?? { matches: false, rows: [] };
      const details = getCancellationOrderDetails(row);
      order.rows.push(details);
      const { recipient, buyer, address } = details;
      const exact = (value: unknown) => normalizeHeader(toText(value)).toLowerCase() === term;
      order.matches ||= exact(recipient) || exact(buyer) || normalizeHeader(address).toLowerCase().includes(term)
        || Object.entries(row).some(([header, value]) => orderNumberHeaders.has(normalizeHeader(header)) && exact(value));
      orders.set(key, order);
    }
    for (const [orderKey, order] of orders) {
      if (order.matches) results.push({ source, orderKey, rows: order.rows });
    }
  }
  return results;
};

export const excludeManualCancelledRows = (job: TJobState): TJobState => {
  if (!job.manualCancelledOrderKeys?.length) return job;
  const keys = new Set(job.manualCancelledOrderKeys);
  const rowNumbers = job.originalRowNumbers;
  const retained = job.originalRows.map((row, index) => ({ row, index }))
    .filter(({ row }) => !keys.has(getOriginalOrderKey(row)));
  return {
    ...job,
    originalRows: retained.map(({ row }) => row),
    originalRowNumbers: rowNumbers && retained.map(({ index }) => rowNumbers[index]),
  };
};

export const cancelOriginalOrders = (workspace: TWorkspace, selections: TOrderSelection[]): TWorkspace => {
  const jobs = { ...workspace.jobs };
  for (const [source, job] of Object.entries(jobs)) {
    const requested = new Set(selections.filter((item) => item.source === source).map((item) => item.orderKey));
    if (!requested.size) continue;
    const existing = job.originalRows.map(getOriginalOrderKey).filter((key) => key && requested.has(key));
    const keys = new Set([...(job.manualCancelledOrderKeys ?? []), ...existing]);
    jobs[source] = excludeManualCancelledRows({ ...job, manualCancelledOrderKeys: [...keys] });
  }
  return { ...workspace, jobs };
};
