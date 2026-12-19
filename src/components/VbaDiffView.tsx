import { ArrowLeft, Search } from 'lucide-react';
import { useMemo, useState } from 'react';
import {
  DIFF_STATUS_META,
  DiffStatus,
  VBA_DIFF_CATEGORIES,
} from '../data/vbaDifferences';

interface VbaDiffViewProps {
  onBackToPlayground: () => void;
}

type FilterValue = 'all' | DiffStatus;

export function VbaDiffView({ onBackToPlayground }: VbaDiffViewProps) {
  const [statusFilter, setStatusFilter] = useState<FilterValue>('all');
  const [query, setQuery] = useState('');

  const counts = useMemo(() => {
    const allItems = VBA_DIFF_CATEGORIES.flatMap((c) => c.items);
    return {
      all: allItems.length,
      behavior: allItems.filter((i) => i.status === 'behavior').length,
      partial: allItems.filter((i) => i.status === 'partial').length,
      unsupported: allItems.filter((i) => i.status === 'unsupported').length,
    };
  }, []);

  const filteredCategories = useMemo(() => {
    const q = query.trim().toLowerCase();
    return VBA_DIFF_CATEGORIES.map((cat) => ({
      ...cat,
      items: cat.items.filter((item) => {
        if (statusFilter !== 'all' && item.status !== statusFilter) return false;
        if (!q) return true;
        return (
          item.feature.toLowerCase().includes(q) ||
          item.simulator.toLowerCase().includes(q) ||
          item.realExcel.toLowerCase().includes(q) ||
          cat.title.toLowerCase().includes(q)
        );
      }),
    })).filter((cat) => cat.items.length > 0);
  }, [statusFilter, query]);

  const filterOptions: Array<{ id: FilterValue; label: string; count: number }> = [
    { id: 'all', label: '全部項目', count: counts.all },
    { id: 'behavior', label: '行為差異', count: counts.behavior },
    { id: 'partial', label: '部分支援', count: counts.partial },
    { id: 'unsupported', label: '尚未支援', count: counts.unsupported },
  ];

  return (
    <div className="space-y-6 pb-4">
      {/* Header */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div className="space-y-1.5">
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-[#111C16] dark:text-[#E8F1EC] text-balance">
            本網站模擬器與真實 Excel VBA 差異總覽
          </h1>
          <p className="text-sm text-[#526359] dark:text-[#9CB3A6] max-w-3xl leading-relaxed">
            以下內容依目前網站直譯器、詞法分析、公式引擎與介面實作逐項核對整理，協助您在練習時清楚分辨哪些觀念可直接沿用至桌面版 Excel，哪些行為屬於瀏覽器模擬器的限制。
          </p>
        </div>

        <button
          type="button"
          onClick={onBackToPlayground}
          className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg border border-[#DCE5DF] dark:border-[#243B2E] bg-white dark:bg-[#14241B] hover:bg-[#EDF5F0] dark:hover:bg-[#1C3326] text-xs font-medium text-[#111C16] dark:text-[#E8F1EC] transition-colors whitespace-nowrap shrink-0 self-start sm:self-auto"
        >
          <ArrowLeft className="w-3.5 h-3.5" />
          <span>返回 Playground</span>
        </button>
      </div>

      {/* Summary & Filter Bar */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-3 rounded-xl border border-[#DCE5DF] dark:border-[#233A2C] bg-white dark:bg-[#14241B] p-3.5">
        <div className="flex flex-wrap items-center gap-2">
          {filterOptions.map((opt) => {
            const active = statusFilter === opt.id;
            return (
              <button
                key={opt.id}
                type="button"
                onClick={() => setStatusFilter(opt.id)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                  active
                    ? 'bg-[#157347] text-white'
                    : 'bg-[#F4F7F5] dark:bg-[#182B20] text-[#405248] dark:text-[#B3C8BC] hover:bg-[#E7F0EA] dark:hover:bg-[#20382A]'
                }`}
              >
                <span>{opt.label}</span>
                <span
                  className={`tabular-nums text-[11px] ${
                    active ? 'text-[#D1FAE5]' : 'text-[#6B7E73] dark:text-[#849B8E]'
                  }`}
                >
                  {opt.count}
                </span>
              </button>
            );
          })}
        </div>

        <div className="relative w-full md:w-72 shrink-0">
          <Search className="w-3.5 h-3.5 text-[#6B7E73] dark:text-[#7E9689] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="搜尋語法、函式或關鍵字（如 MsgBox）"
            aria-label="搜尋差異項目"
            className="w-full h-8 pl-8 pr-3 rounded-lg border border-[#DCE5DF] dark:border-[#243B2E] bg-[#F7FAF8] dark:bg-[#0F1E16] text-xs text-[#111C16] dark:text-[#E8F1EC] placeholder:text-[#7A8C81] dark:placeholder:text-[#688073] focus:outline-none focus:ring-2 focus:ring-[#157347]"
          />
        </div>
      </div>

      {/* Category Tables */}
      {filteredCategories.length === 0 ? (
        <div className="rounded-xl border border-[#DCE5DF] dark:border-[#233A2C] bg-white dark:bg-[#14241B] px-6 py-12 text-center text-sm text-[#526359] dark:text-[#9CB3A6]">
          找不到符合條件的差異項目，請清除篩選或嘗試其他關鍵字。
        </div>
      ) : (
        <div className="space-y-5">
          {filteredCategories.map((cat) => (
            <section
              key={cat.id}
              className="rounded-xl border border-[#DCE5DF] dark:border-[#233A2C] bg-white dark:bg-[#14241B] overflow-hidden"
            >
              <div className="px-5 py-3.5 border-b border-[#E7EEE9] dark:border-[#21362A] bg-[#F7FAF8] dark:bg-[#112018]">
                <h2 className="text-sm font-semibold text-[#111C16] dark:text-[#E8F1EC]">
                  {cat.title}
                </h2>
                <p className="text-xs text-[#5B6D63] dark:text-[#8FA699] mt-0.5">
                  {cat.summary}
                </p>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse min-w-[680px]">
                  <thead>
                    <tr className="border-b border-[#E7EEE9] dark:border-[#21362A] text-[11px] font-semibold text-[#5B6D63] dark:text-[#89A193] bg-[#FBFCFB] dark:bg-[#132219]">
                      <th className="py-2.5 px-5 w-[22%]">項目／語法</th>
                      <th className="py-2.5 px-3 w-[11%]">差異類型</th>
                      <th className="py-2.5 px-4 w-[35%]">本網站模擬器現況</th>
                      <th className="py-2.5 px-5 w-[32%]">真實 Excel VBA</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EDF2EF] dark:divide-[#1D3126] text-xs leading-relaxed">
                    {cat.items.map((item) => {
                      const meta = DIFF_STATUS_META[item.status];
                      return (
                        <tr
                          key={item.id}
                          className="align-top hover:bg-[#F9FBFA] dark:hover:bg-[#17291F] transition-colors"
                        >
                          <td className="py-3 px-5 font-medium text-[#111C16] dark:text-[#E8F1EC]">
                            {item.feature}
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <span
                              className={`inline-block px-2 py-0.5 rounded border text-[11px] font-medium ${meta.className}`}
                            >
                              {meta.label}
                            </span>
                          </td>
                          <td className="py-3 px-4 text-[#37483E] dark:text-[#C5D8CD]">
                            {item.simulator}
                          </td>
                          <td className="py-3 px-5 text-[#526359] dark:text-[#96AEA0]">
                            {item.realExcel}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          ))}
        </div>
      )}
    </div>
  );
}
