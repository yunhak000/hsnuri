import type { TJobState, TOriginalRow, TWorkspace } from "@/lib/db";
import { ORIGINAL_ORDER_KEY_COLS, RECIPIENT_ADDRESS_HEADERS, RECIPIENT_NAME_HEADERS } from "@/lib/constants/excel";
import { normalizeHeader, pickColumnText, toText } from "@/lib/utils/normalize";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";

export type TCancellationSelection = { source: string; orderKey: string; rowNumber?: number };
export type TCancellationOrder = TCancellationSelection & {
  rows: ReturnType<typeof getCancellationOrderDetails>[];
};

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
  const results: TCancellationOrder[] = [];
  for (const [source, job] of Object.entries(jobs)) {
    const orders = new Map<string | number, TCancellationOrder & { matches: boolean }>();
    for (const [index, row] of job.originalRows.entries()) {
      const orderKey = getOriginalOrderKey(row);
      const rowNumber = job.originalRowNumbers?.[index];
      const key = orderKey || rowNumber;
      if (key === undefined) continue;
      const order = orders.get(key) ?? { source, orderKey, rowNumber, matches: false, rows: [] };
      const details = getCancellationOrderDetails(row);
      order.rows.push(details);
      const { recipient, buyer, address } = details;
      const exact = (value: unknown) => normalizeHeader(toText(value)).toLowerCase() === term;
      order.matches ||= exact(recipient) || exact(buyer) || normalizeHeader(address).toLowerCase().includes(term)
        || Object.entries(row).some(([header, value]) => orderNumberHeaders.has(normalizeHeader(header)) && exact(value));
      orders.set(key, order);
    }
    for (const { matches, ...order } of orders.values()) {
      if (matches) results.push(order);
    }
  }
  return results;
};

export const excludeManualCancelledRows = (job: TJobState): TJobState => {
  const keys = new Set(job.manualCancelledOrderKeys);
  const cancelledRows = new Set(job.manualCancelledRowNumbers);
  if (!keys.size && !cancelledRows.size) return job;
  const rowNumbers = job.originalRowNumbers;
  const history = new Map((job.manualCancellationHistory ?? []).map(order => [order.orderKey || order.rowNumber, order]));
  const removed = new Map<string | number, Omit<TCancellationOrder, "source">>();
  const retained = job.originalRows.map((row, index) => ({ row, index }))
    .filter(({ row, index }) => {
      const orderKey = getOriginalOrderKey(row);
      const rowNumber = rowNumbers?.[index];
      if (!keys.has(orderKey) && !cancelledRows.has(rowNumber ?? -1)) return true;
      const id = orderKey || rowNumber;
      if (id === undefined) return true;
      const order = removed.get(id) ?? { orderKey, rowNumber, rows: [] };
      order.rows.push(getCancellationOrderDetails(row));
      removed.set(id, order);
      return false;
    });
  for (const [id, order] of removed) history.set(id, order);
  return {
    ...job,
    manualCancellationHistory: [...history.values()],
    originalRows: retained.map(({ row }) => row),
    originalRowNumbers: rowNumbers && retained.map(({ index }) => rowNumbers[index]),
  };
};

export const countManualCancellations = (job: TJobState) =>
  (job.manualCancelledOrderKeys?.length ?? 0) + (job.manualCancelledRowNumbers?.length ?? 0);

export const cancelOriginalOrders = (workspace: TWorkspace, selections: TCancellationSelection[]): TWorkspace => {
  const jobs = { ...workspace.jobs };
  for (const [source, job] of Object.entries(jobs)) {
    const requested = selections.filter((item) => item.source === source);
    if (!requested.length) continue;
    const requestedKeys = new Set(requested.map((item) => item.orderKey).filter(Boolean));
    const requestedRows = new Set(requested.filter((item) => !item.orderKey).map((item) => item.rowNumber));
    const keys = new Set(job.manualCancelledOrderKeys);
    const rowNumbers = new Set(job.manualCancelledRowNumbers);
    job.originalRows.forEach((row, index) => {
      const key = getOriginalOrderKey(row);
      const rowNumber = job.originalRowNumbers?.[index];
      if (requestedKeys.has(key)) keys.add(key);
      if (!key && rowNumber !== undefined && requestedRows.has(rowNumber)) {
        rowNumbers.add(rowNumber);
      }
    });
    jobs[source] = excludeManualCancelledRows({ ...job, manualCancelledOrderKeys: [...keys], manualCancelledRowNumbers: [...rowNumbers] });
  }
  return { ...workspace, jobs };
};
