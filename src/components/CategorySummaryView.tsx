import { ArrowRight } from 'lucide-react';
import { useMemo } from 'react';
import { CategoryRule, EmailRecord } from '../types/email';
import { formatDateId } from '../utils/categorizer';

interface CategorySummaryViewProps {
  emails: EmailRecord[];
  rules: CategoryRule[];
  onSelectCategoryFilter: (category: string) => void;
  onOpenConnect: () => void;
}

export function CategorySummaryView({
  emails,
  rules,
  onSelectCategoryFilter,
  onOpenConnect,
}: CategorySummaryViewProps) {
  const accentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of rules) {
      map.set(r.category, r.accentHex);
    }
    return map;
  }, [rules]);

  const categoryStats = useMemo(() => {
    const grouped = new Map<string, EmailRecord[]>();
    for (const email of emails) {
      const list = grouped.get(email.category) || [];
      list.push(email);
      grouped.set(email.category, list);
    }

    return Array.from(grouped.entries())
      .map(([category, list]) => {
        const unread = list.filter((e) => !e.isRead).length;
        const withAttachments = list.filter((e) => e.hasAttachments).length;
        const latestIso = list.reduce(
          (best, curr) =>
            new Date(curr.receivedAt).getTime() > new Date(best).getTime() ? curr.receivedAt : best,
          list[0].receivedAt
        );
        const uniqueSenders = new Set(list.map((e) => e.senderEmail || e.senderName)).size;
        return {
          category,
          count: list.length,
          percent: emails.length > 0 ? (list.length / emails.length) * 100 : 0,
          unread,
          withAttachments,
          uniqueSenders,
          latestIso,
          accentHex: accentMap.get(category) || '#475569',
        };
      })
      .sort((a, b) => b.count - a.count);
  }, [emails, accentMap]);

  const dailyVolume = useMemo(() => {
    const map = new Map<string, { dateKey: string; count: number; unread: number }>();
    for (const email of emails) {
      const d = new Date(email.receivedAt);
      if (Number.isNaN(d.getTime())) continue;
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(
        d.getDate()
      ).padStart(2, '0')}`;
      const existing = map.get(key) || { dateKey: key, count: 0, unread: 0 };
      existing.count += 1;
      if (!email.isRead) existing.unread += 1;
      map.set(key, existing);
    }
    return Array.from(map.values())
      .sort((a, b) => b.dateKey.localeCompare(a.dateKey))
      .slice(0, 14);
  }, [emails]);

  const topSenders = useMemo(() => {
    const map = new Map<
      string,
      { name: string; email: string; category: string; count: number; latestIso: string }
    >();
    for (const e of emails) {
      const key = (e.senderEmail || e.senderName).toLowerCase();
      const existing = map.get(key);
      if (!existing) {
        map.set(key, {
          name: e.senderName,
          email: e.senderEmail,
          category: e.category,
          count: 1,
          latestIso: e.receivedAt,
        });
      } else {
        existing.count += 1;
        if (new Date(e.receivedAt).getTime() > new Date(existing.latestIso).getTime()) {
          existing.latestIso = e.receivedAt;
        }
      }
    }
    return Array.from(map.values())
      .sort((a, b) => b.count - a.count)
      .slice(0, 8);
  }, [emails]);

  if (emails.length === 0) {
    return (
      <div className="flex flex-1 items-center justify-center p-8">
        <div className="max-w-md text-center">
          <h2 className="text-base font-semibold text-slate-900">Belum ada ringkasan kategori</h2>
          <p className="mt-2 text-sm text-slate-600">
            Hubungkan akun Microsoft Outlook atau impor file email terlebih dahulu untuk melihat distribusi kategori pengirim dan tanggal masuk.
          </p>
          <button
            type="button"
            onClick={onOpenConnect}
            className="mt-5 rounded-md bg-sky-900 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-950 transition-colors"
          >
            Hubungkan Outlook atau Impor File
          </button>
        </div>
      </div>
    );
  }

  const totalUnread = emails.filter((e) => !e.isRead).length;
  const totalAttachments = emails.filter((e) => e.hasAttachments).length;
  const maxDailyCount = Math.max(...dailyVolume.map((d) => d.count), 1);

  return (
    <div className="flex-1 overflow-y-auto p-6 space-y-6">
      {/* Flat 4-column summary strip */}
      <section className="grid grid-cols-2 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white lg:grid-cols-4 lg:divide-x lg:divide-y-0">
        <div className="px-5 py-4">
          <p className="text-xs font-medium text-slate-500">Total Email Direkap</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-slate-900">
            {emails.length}
          </p>
        </div>
        <div className="px-5 py-4">
          <p className="text-xs font-medium text-slate-500">Kategori Pengirim Aktif</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-slate-900">
            {categoryStats.length}
          </p>
        </div>
        <div className="px-5 py-4">
          <p className="text-xs font-medium text-slate-500">Belum Dibaca</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-slate-900">
            {totalUnread}
          </p>
        </div>
        <div className="px-5 py-4">
          <p className="text-xs font-medium text-slate-500">Dengan Lampiran</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold tabular-nums text-slate-900">
            {totalAttachments}
          </p>
        </div>
      </section>

      {/* Main category breakdown table matching Excel summary sheet */}
      <section className="rounded-lg border border-slate-200 bg-white overflow-hidden">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">Distribusi per Kategori Pengirim</h2>
            <p className="text-xs text-slate-500">
              Struktur ini identik dengan sheet Ringkasan Kategori pada hasil ekspor Excel.
            </p>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                <th className="px-5 py-2.5">Kategori Pengirim</th>
                <th className="px-4 py-2.5 text-right">Email</th>
                <th className="px-4 py-2.5 w-44">Proporsi</th>
                <th className="px-4 py-2.5 text-right">Pengirim Unik</th>
                <th className="px-4 py-2.5 text-right">Belum Dibaca</th>
                <th className="px-4 py-2.5 text-right">Lampiran</th>
                <th className="px-4 py-2.5 text-right">Masuk Terbaru</th>
                <th className="px-5 py-2.5 text-right">Tindakan</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {categoryStats.map((row) => (
                <tr key={row.category} className="hover:bg-slate-50/80 transition-colors">
                  <td className="px-5 py-3 font-medium text-slate-900">
                    <span className="inline-flex items-center gap-2.5">
                      <span
                        className="h-2.5 w-1 rounded-xs shrink-0"
                        style={{ backgroundColor: row.accentHex }}
                        aria-hidden="true"
                      />
                      {row.category}
                    </span>
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-xs font-medium tabular-nums text-slate-900">
                    {row.count}
                  </td>
                  <td className="px-4 py-3">
                    <div className="flex items-center gap-2.5">
                      <div className="h-1.5 flex-1 overflow-hidden rounded-full bg-slate-100">
                        <div
                          className="h-full rounded-full"
                          style={{
                            width: `${Math.max(row.percent, 3)}%`,
                            backgroundColor: row.accentHex,
                          }}
                        />
                      </div>
                      <span className="w-11 text-right font-mono text-xs tabular-nums text-slate-500">
                        {row.percent.toFixed(1)}%
                      </span>
                    </div>
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-xs tabular-nums text-slate-600">
                    {row.uniqueSenders}
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-xs tabular-nums text-slate-600">
                    {row.unread}
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-xs tabular-nums text-slate-600">
                    {row.withAttachments}
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-xs tabular-nums text-slate-600 whitespace-nowrap">
                    {formatDateId(row.latestIso)}
                  </td>
                  <td className="px-5 py-3 text-right">
                    <button
                      type="button"
                      onClick={() => onSelectCategoryFilter(row.category)}
                      className="inline-flex items-center gap-1 text-xs font-medium text-sky-800 hover:text-sky-950 whitespace-nowrap"
                    >
                      Lihat Tabel
                      <ArrowRight className="h-3.5 w-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>

      {/* Two-column secondary breakdown: Daily volume & Top senders */}
      <div className="grid grid-cols-1 gap-6 xl:grid-cols-2">
        <section className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="border-b border-slate-200 px-5 py-3.5">
            <h2 className="text-sm font-semibold text-slate-900">Volume per Tanggal Masuk</h2>
            <p className="text-xs text-slate-500">14 hari aktif terbaru dari email yang dimuat.</p>
          </div>
          <div className="divide-y divide-slate-100">
            {dailyVolume.map((day) => (
              <div key={day.dateKey} className="flex items-center gap-4 px-5 py-2.5 text-xs">
                <span className="w-24 shrink-0 font-mono tabular-nums text-slate-700">
                  {day.dateKey}
                </span>
                <div className="h-2 flex-1 overflow-hidden rounded-xs bg-slate-100">
                  <div
                    className="h-full bg-sky-800"
                    style={{ width: `${(day.count / maxDailyCount) * 100}%` }}
                  />
                </div>
                <span className="w-16 shrink-0 text-right font-mono tabular-nums font-medium text-slate-900">
                  {day.count} email
                </span>
              </div>
            ))}
          </div>
        </section>

        <section className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="border-b border-slate-200 px-5 py-3.5">
            <h2 className="text-sm font-semibold text-slate-900">Pengirim Paling Sering</h2>
            <p className="text-xs text-slate-500">Pengirim teratas beserta kategori otomatisnya.</p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 font-semibold text-slate-600">
                  <th className="px-5 py-2.5">Pengirim</th>
                  <th className="px-4 py-2.5">Kategori</th>
                  <th className="px-5 py-2.5 text-right">Jumlah</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {topSenders.map((s) => (
                  <tr key={`${s.email}-${s.name}`}>
                    <td className="px-5 py-2.5">
                      <p className="font-medium text-slate-900 truncate max-w-[220px]">{s.name}</p>
                      <p className="font-mono text-[11px] text-slate-500 truncate max-w-[220px]">
                        {s.email || '-'}
                      </p>
                    </td>
                    <td className="px-4 py-2.5 text-slate-700 whitespace-nowrap">{s.category}</td>
                    <td className="px-5 py-2.5 text-right font-mono font-medium tabular-nums text-slate-900">
                      {s.count}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </div>
  );
}
