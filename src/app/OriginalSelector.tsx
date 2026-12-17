import { getOriginalLabel, getOriginalOrdinal } from "../lib/utils/originalLabel";

type Props = {
  sources: string[];
  activeSource: string;
  onSelect: (source: string) => void;
};

export function OriginalSelector({ sources, activeSource, onSelect }: Props) {
  return (
    <div className="grid grid-cols-[repeat(auto-fit,minmax(4.25rem,1fr))] gap-2" role="group" aria-label="CJ 제출용 원본 엑셀 선택">
      {sources.map((source, index) => (
        <button key={source} type="button" aria-label={getOriginalLabel(index)} aria-pressed={activeSource === source}
          className={`whitespace-nowrap rounded-xl px-1 py-2 text-[13px] font-bold leading-[18px] ${activeSource === source ? "bg-primary text-white" : "bg-white text-[#4e5968]"}`}
          onClick={() => onSelect(source)}>
          <span className="block">{getOriginalOrdinal(index).replaceAll(" ", "")}</span>
          <span className="block">엑셀</span>
        </button>
      ))}
    </div>
  );
}
