"use client";

import { useMemo, useState } from "react";
import type { TWorkspace } from "@/lib/db";
import { countManualCancellations, type TCancellationOrder, findCancellationOrders, type TCancellationSelection } from "@/lib/excel/manualCancellation";

type TProps = {
  jobs: TWorkspace["jobs"];
  disabled: boolean;
  sourceLabel: (source: string) => string;
  onPendingChange: (pending: boolean) => void;
  onUndo: (order: TCancellationSelection) => Promise<boolean>;
  onConfirm: (orders: TCancellationSelection[]) => Promise<boolean>;
};

export function OrderCancellation({ jobs, disabled, sourceLabel, onPendingChange, onConfirm, onUndo }: TProps) {
  const [query, setQuery] = useState("");
  const [searched, setSearched] = useState("");
  const [selected, setSelected] = useState<number[]>([]);
  const [notice, setNotice] = useState("");
  const results = useMemo(() => findCancellationOrders(jobs, searched), [jobs, searched]);
  const total = Object.values(jobs).reduce((sum, job) => sum + countManualCancellations(job), 0);
  const renderOrder = ({ source, orderKey, rowNumber, rows }: TCancellationOrder) => (
    <span className="min-w-0 break-words text-sm">
      <span className="block font-bold text-[#191f28]">{orderKey || `원본 ${rowNumber}행 (주문번호 없음)`} · {sourceLabel(source)}</span>
      <span className="block text-xs text-[#6b7684]">{jobs[source].originalFileName}</span>
      {rows.map((row, rowIndex) => (
        <span className="mt-1 block text-[#4e5968]" key={rowIndex}>
          {[row.recipient && `받는 분 ${row.recipient}`, row.buyer && `주문자 ${row.buyer}`, row.address, row.item].filter(Boolean).join(" · ")}
        </span>
      ))}
    </span>
  );
  const updateSelection = (next: number[]) => {
    setSelected(next);
    onPendingChange(next.length > 0);
  };

  return (
    <section className="space-y-3 rounded-2xl bg-white p-4" aria-labelledby="cancellation-title">
      <h2 id="cancellation-title" className="text-[15px] font-bold text-[#191f28]">출고 취소</h2>
      <form className="space-y-2" onSubmit={(event) => {
        event.preventDefault();
        updateSelection([]);
        setNotice("");
        setSearched(query.trim());
      }}>
        <label htmlFor="cancellation-search" className="block text-sm text-[#4e5968]">주문번호, 주문자·받는 분 이름 또는 주소</label>
        <div className="flex gap-2">
          <input id="cancellation-search" type="search" value={query} disabled={disabled} placeholder="주문번호, 이름, 주소 일부"
            className="min-w-0 flex-1 rounded-xl border border-[#d1d6db] px-3 py-2 text-sm text-[#191f28]"
            onChange={(event) => {
              setQuery(event.target.value);
              setSearched("");
              setNotice("");
              updateSelection([]);
            }} />
          <button type="submit" disabled={disabled || !query.trim()}
            className="rounded-xl bg-[#f2f4f6] px-3 py-2 text-sm font-bold text-[#191f28] disabled:opacity-40">주문 찾기</button>
        </div>
      </form>
      <p role="status" className="text-sm text-[#4e5968]">
        {notice || (searched && (results.length ? `검색 결과 ${results.length}건. 출고에서 뺄 주문을 선택하세요.` : "일치하는 출고 주문이 없어요."))}
      </p>
      {results.length > 0 && (
        <>
          <div className="max-h-80 space-y-2 overflow-y-auto">
            {results.map(({ source, orderKey, rowNumber, rows }, index) => (
              <label key={JSON.stringify([source, orderKey || rowNumber])} className="flex gap-3 rounded-xl border border-[#e5e8eb] p-3">
                <input type="checkbox" checked={selected.includes(index)} disabled={disabled}
                  className="mt-1 size-4 shrink-0 accent-primary"
                  onChange={(event) => updateSelection(event.target.checked ? [...selected, index] : selected.filter((item) => item !== index))} />
                {renderOrder({ source, orderKey, rowNumber, rows })}
              </label>
            ))}
          </div>
          <button type="button" disabled={disabled || !selected.length}
            className="w-full rounded-xl bg-primary px-4 py-2 text-sm font-bold text-white disabled:opacity-40"
            onClick={async () => {
              const orders = selected.map((index) => results[index]);
              if (!await onConfirm(orders)) return;
              updateSelection([]);
              setQuery("");
              setSearched("");
              setNotice(`이번에 ${orders.length}건을 취소했어요. 누적 ${total + orders.length}건입니다.`);
            }}>
            {selected.length ? `${selected.length}건 출고 취소 확인` : "출고 취소 확인"}
          </button>
        </>
      )}
      {total > 0 && (
        <details open className="rounded-xl bg-[#f2f4f6] p-3">
          <summary className="cursor-pointer text-sm font-bold text-[#191f28]">수동 출고 취소 내역 · 누적 {total}건</summary>
          <ul className="mt-2 max-h-80 space-y-2 overflow-y-auto">
            {Object.entries(jobs).flatMap(([source, job]) =>
              job.manualCancellationHistory?.map(order => (
                <li className="rounded-lg bg-white p-3" key={JSON.stringify([source, order.orderKey || order.rowNumber])}>
                  {renderOrder({ source, ...order })}
                  <button type="button" className="mt-2 rounded-lg bg-blue-50 px-3 py-2 text-sm font-bold text-blue-700 disabled:opacity-50"
                    disabled={disabled || selected.length > 0}
                    onClick={async () => {
                      const id = order.orderKey || `원본 ${order.rowNumber}행`;
                      if (!confirm(`${sourceLabel(source)} · ${id} 주문을 출고 대상으로 복구할까요? 기존 CJ 파일은 다시 받아 주세요.`)) return;
                      if (await onUndo({ source, ...order })) setNotice(`${id} 주문을 복구했어요. 남은 취소는 ${total - 1}건입니다.`);
                    }}>출고 취소 되돌리기</button>
                </li>
              )) ?? [])}
          </ul>
        </details>
      )}
    </section>
  );
}
