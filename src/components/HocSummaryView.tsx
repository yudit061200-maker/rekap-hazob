import { ArrowRight } from 'lucide-react';
import { useMemo } from 'react';
import { HocRecord, SenderCategoryRule } from '../types/hoc';
import { formatDateId } from '../utils/hocParser';

interface HocSummaryViewProps {
  records: HocRecord[];
  senderRules: SenderCategoryRule[];
  onFilterBySenderCategory: (category: string) => void;
  onOpenSources: () => void;
}

export function HocSummaryView({
  records,
  senderRules,
  onFilterBySenderCategory,
  onOpenSources,
}: HocSummaryViewProps) {
  const accentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of senderRules) map.set(r.category, r.accentHex);
    return map;
  }, [senderRules]);

  const bySenderCategory = useMemo(() => {
    const grouped = new Map<string, HocRecord[]>();
    for (const r of records) {
      const list = grouped.get(r.senderCategory) || [];
      list.push(r);
      grouped.set(r.senderCategory, list);
    }
    return Array.from(grouped.entries())
      .map(([category, list]) => {
        const latestIso = list.reduce(
          (best, curr) =>
            new Date(curr.receivedAt).getTime() > new Date(best).getTime() ? curr.receivedAt : best,
          list[0].receivedAt
        );
        return {
          category,
          total: list.length,
          high: list.filter((i) => i.riskLevel === 'Tinggi').length,
          medium: list.filter((i) => i.riskLevel === 'Sedang').length,
          low: list.filter((i) => i.riskLevel === 'Rendah').length,
          open: list.filter((i) => i.status === 'Open').length,
          inProgress: list.filter((i) => i.status === 'In Progress').length,
          closed: list.filter((i) => i.status === 'Closed').length,
          latestIso,
          accentHex: accentMap.get(category) || '#475569',
        };
      })
      .sort((a, b) => b.total - a.total);
  }, [records, accentMap]);

  const byHazardType = useMemo(() => {
    const map = new Map<string, { type: string; count: number; high: number }>();
    for (const r of records) {
      const curr = map.get(r.hazardType) || { type: r.hazardType, count: 0, high: 0 };
      curr.count += 1;
      if (r.riskLevel === 'Tinggi') curr.high += 1;
      map.set(r.hazardType, curr);
    }
    return Array.from(map.values()).sort((a, b) => b.count - a.count);
  }, [records]);

  const byDate = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of records) {
      const d = new Date(r.receivedAt);
      if (Number.isNaN(d.getTime())) continue;
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(
        d.getDate()
      ).padStart(2, '0')}`;
      map.set(key, (map.get(key) || 0) + 1);
    }
    return Array.from(map.entries())
      .map(([dateKey, count]) => ({ dateKey, count }))
      .sort((a, b) => b.dateKey.localeCompare(a.dateKey))
      .slice(0, 14);
  }, [records]);

  if (records.length === 0) {
    return (
      <div className="flex flex-1 items-center justify-center p-8">
        <div className="max-w-md text-center">
          <h2 className="text-base font-semibold text-slate-900">
            Belum ada data Hazard Observation Card
          </h2>
          <p className="mt-2 text-xs leading-relaxed text-slate-600">
            Tarik email HOC dari Microsoft Outlook, impor file .eml/.csv, atau tempel isi email HOC untuk melihat rekap risiko dan status per departemen.
          </p>
          <button
            type="button"
            onClick={onOpenSources}
            className="mt-5 rounded-md bg-sky-900 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-950"
          >
            Muat Email HOC Sekarang
          </button>
        </div>
      </div>
    );
  }

  const totalHigh = records.filter((r) => r.riskLevel === 'Tinggi').length;
  const totalOpen = records.filter((r) => r.status === 'Open').length;
  const totalClosed = records.filter((r) => r.status === 'Closed').length;
  const maxHazard = Math.max(...byHazardType.map((h) => h.count), 1);
  const maxDaily = Math.max(...byDate.map((d) => d.count), 1);

  return (
    <div className="flex-1 overflow-y-auto p-6">
      <div className="mx-auto max-w-[1380px] space-y-6">
        {/* Flat 4-column HSE KPI Strip */}
        <section className="grid grid-cols-2 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white lg:grid-cols-4 lg:divide-x lg:divide-y-0">
          <div className="px-5 py-4">
            <p className="text-xs font-medium text-slate-500">Total HOC Masuk</p>
            <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-slate-900">
              {records.length}
            </p>
          </div>
          <div className="px-5 py-4">
            <p className="text-xs font-medium text-slate-500">Risiko Tinggi</p>
            <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-red-700">
              {totalHigh}
            </p>
          </div>
          <div className="px-5 py-4">
            <p className="text-xs font-medium text-slate-500">Status Open</p>
            <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-amber-700">
              {totalOpen}
            </p>
          </div>
          <div className="px-5 py-4">
            <p className="text-xs font-medium text-slate-500">Status Closed</p>
            <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-emerald-700">
              {totalClosed}
            </p>
          </div>
        </section>

        {/* Breakdown by Sender Category / Department */}
        <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
          <div className="border-b border-slate-200 px-5 py-3.5">
            <h2 className="text-sm font-semibold text-slate-900">
              Rekap HOC per Kategori Pengirim / Departemen
            </h2>
            <p className="text-xs text-slate-500">
              Struktur tabel ini otomatis menjadi sheet Ringkasan HOC saat diekspor ke Excel.
            </p>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 font-semibold text-slate-600">
                  <th className="px-5 py-2.5">Kategori Pengirim / Departemen</th>
                  <th className="px-4 py-2.5 text-right">Total</th>
                  <th className="px-4 py-2.5 text-right">Tinggi</th>
                  <th className="px-4 py-2.5 text-right">Sedang</th>
                  <th className="px-4 py-2.5 text-right">Rendah</th>
                  <th className="px-4 py-2.5 text-right">Open</th>
                  <th className="px-4 py-2.5 text-right">Progress</th>
                  <th className="px-4 py-2.5 text-right">Closed</th>
                  <th className="px-4 py-2.5 text-right">Masuk Terbaru</th>
                  <th className="px-5 py-2.5 text-right">Tabel</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {bySenderCategory.map((row) => (
                  <tr key={row.category} className="hover:bg-slate-50/80">
                    <td className="px-5 py-3 font-medium text-slate-900">
                      <span className="inline-flex items-center gap-2">
                        <span
                          className="h-2.5 w-1 rounded-xs shrink-0"
                          style={{ backgroundColor: row.accentHex }}
                          aria-hidden="true"
                        />
                        {row.category}
                      </span>
                    </td>
                    <td className="px-4 py-3 text-right font-mono font-semibold tabular-nums text-slate-900">
                      {row.total}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-red-700">
                      {row.high}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-amber-700">
                      {row.medium}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-emerald-700">
                      {row.low}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-700">
                      {row.open}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-700">
                      {row.inProgress}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-700">
                      {row.closed}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-500 whitespace-nowrap">
                      {formatDateId(row.latestIso)}
                    </td>
                    <td className="px-5 py-3 text-right">
                      <button
                        type="button"
                        onClick={() => onFilterBySenderCategory(row.category)}
                        className="inline-flex items-center gap-1 font-medium text-sky-900 hover:text-sky-950 whitespace-nowrap"
                      >
                        Buka
                        <ArrowRight className="h-3.5 w-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>

        {/* Secondary breakdown: Hazard Types & Incoming Dates */}
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
          <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
            <div className="border-b border-slate-200 px-5 py-3.5">
              <h2 className="text-sm font-semibold text-slate-900">Jenis Bahaya Terbanyak</h2>
            </div>
            <div className="divide-y divide-slate-100">
              {byHazardType.map((item) => (
                <div key={item.type} className="flex items-center gap-4 px-5 py-2.5 text-xs">
                  <span className="w-44 shrink-0 truncate font-medium text-slate-800">
                    {item.type}
                  </span>
                  <div className="h-2 flex-1 overflow-hidden rounded-xs bg-slate-100">
                    <div
                      className="h-full bg-sky-900"
                      style={{ width: `${(item.count / maxHazard) * 100}%` }}
                    />
                  </div>
                  <span className="w-20 shrink-0 text-right font-mono tabular-nums text-slate-700">
                    {item.count} HOC
                  </span>
                </div>
              ))}
            </div>
          </section>

          <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
            <div className="border-b border-slate-200 px-5 py-3.5">
              <h2 className="text-sm font-semibold text-slate-900">HOC Masuk per Tanggal</h2>
            </div>
            <div className="divide-y divide-slate-100">
              {byDate.map((day) => (
                <div key={day.dateKey} className="flex items-center gap-4 px-5 py-2.5 text-xs">
                  <span className="w-24 shrink-0 font-mono tabular-nums text-slate-700">
                    {day.dateKey}
                  </span>
                  <div className="h-2 flex-1 overflow-hidden rounded-xs bg-slate-100">
                    <div
                      className="h-full bg-emerald-700"
                      style={{ width: `${(day.count / maxDaily) * 100}%` }}
                    />
                  </div>
                  <span className="w-20 shrink-0 text-right font-mono tabular-nums text-slate-700">
                    {day.count} HOC
                  </span>
                </div>
              ))}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
