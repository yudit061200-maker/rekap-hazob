import {
  ChevronDown,
  ChevronRight,
  ClipboardPaste,
  Download,
  FileSpreadsheet,
  FolderSync,
  Paperclip,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { Fragment, useMemo, useState } from 'react';
import {
  HazardType,
  HocRecord,
  HocStatus,
  RiskLevel,
  SenderCategoryRule,
} from '../types/hoc';
import {
  downloadHocCsvTemplate,
  formatDateId,
  formatTimeId,
  HAZARD_TYPES,
  HOC_STATUSES,
  RISK_LEVELS,
} from '../utils/hocParser';

export type HocSortOrder = 'sender_category_then_date' | 'date_desc' | 'date_asc' | 'risk_desc';

interface HocTableViewProps {
  records: HocRecord[];
  totalCount: number;
  senderRules: SenderCategoryRule[];
  senderCategories: string[];
  searchQuery: string;
  senderCategoryFilter: string;
  hazardTypeFilter: string;
  riskFilter: string;
  statusFilter: string;
  dateFrom: string;
  dateTo: string;
  sortOrder: HocSortOrder;
  groupBySenderCategory: boolean;
  isLoading: boolean;
  selectedIds: Set<string>;
  onSearchChange: (val: string) => void;
  onSenderCategoryFilterChange: (val: string) => void;
  onHazardTypeFilterChange: (val: string) => void;
  onRiskFilterChange: (val: string) => void;
  onStatusFilterChange: (val: string) => void;
  onDateFromChange: (val: string) => void;
  onDateToChange: (val: string) => void;
  onSortOrderChange: (val: HocSortOrder) => void;
  onGroupBySenderCategoryChange: (val: boolean) => void;
  onResetFilters: () => void;
  onToggleSelectRow: (id: string) => void;
  onToggleSelectAllVisible: () => void;
  onBulkUpdateStatus: (status: HocStatus) => void;
  onBulkUpdateSenderCategory: (category: string) => void;
  onBulkDeleteSelected: () => void;
  onUpdateRecord: (id: string, patch: Partial<HocRecord>) => void;
  onOpenDetail: (record: HocRecord) => void;
  onOpenExportModal: () => void;
  onTriggerFileImport: () => void;
  onOpenSourcesTab: () => void;
}

export function HocTableView({
  records,
  totalCount,
  senderRules,
  senderCategories,
  searchQuery,
  senderCategoryFilter,
  hazardTypeFilter,
  riskFilter,
  statusFilter,
  dateFrom,
  dateTo,
  sortOrder,
  groupBySenderCategory,
  isLoading,
  selectedIds,
  onSearchChange,
  onSenderCategoryFilterChange,
  onHazardTypeFilterChange,
  onRiskFilterChange,
  onStatusFilterChange,
  onDateFromChange,
  onDateToChange,
  onSortOrderChange,
  onGroupBySenderCategoryChange,
  onResetFilters,
  onToggleSelectRow,
  onToggleSelectAllVisible,
  onBulkUpdateStatus,
  onBulkUpdateSenderCategory,
  onBulkDeleteSelected,
  onUpdateRecord,
  onOpenDetail,
  onOpenExportModal,
  onTriggerFileImport,
  onOpenSourcesTab,
}: HocTableViewProps) {
  const [collapsedGroups, setCollapsedGroups] = useState<Set<string>>(new Set());
  const [bulkCat, setBulkCat] = useState('');
  const [bulkStatus, setBulkStatus] = useState('');

  const accentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of senderRules) map.set(r.category, r.accentHex);
    return map;
  }, [senderRules]);

  const groupedSections = useMemo(() => {
    if (!groupBySenderCategory) return null;
    const map = new Map<string, HocRecord[]>();
    for (const rec of records) {
      const list = map.get(rec.senderCategory) || [];
      list.push(rec);
      map.set(rec.senderCategory, list);
    }
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], 'id'));
  }, [records, groupBySenderCategory]);

  const allVisibleSelected =
    records.length > 0 && records.every((rec) => selectedIds.has(rec.id));

  const hasActiveFilters =
    Boolean(searchQuery.trim()) ||
    senderCategoryFilter !== 'ALL' ||
    hazardTypeFilter !== 'ALL' ||
    riskFilter !== 'ALL' ||
    statusFilter !== 'ALL' ||
    Boolean(dateFrom) ||
    Boolean(dateTo);

  const toggleCollapse = (cat: string) => {
    setCollapsedGroups((prev) => {
      const next = new Set(prev);
      if (next.has(cat)) next.delete(cat);
      else next.add(cat);
      return next;
    });
  };

  const riskTextClass = (risk: RiskLevel) => {
    if (risk === 'Tinggi') return 'font-semibold text-red-700';
    if (risk === 'Sedang') return 'font-semibold text-amber-700';
    return 'font-semibold text-emerald-700';
  };

  const statusTextClass = (status: HocStatus) => {
    if (status === 'Closed') return 'font-semibold text-emerald-700';
    if (status === 'In Progress') return 'font-semibold text-sky-800';
    return 'font-semibold text-red-700';
  };

  const renderRow = (rec: HocRecord, rowIndex: number) => {
    const isSelected = selectedIds.has(rec.id);
    const accentHex = accentMap.get(rec.senderCategory) || '#475569';

    return (
      <tr
        key={rec.id}
        onClick={() => onOpenDetail(rec)}
        className={`cursor-pointer border-b border-slate-100 text-xs transition-colors ${
          isSelected ? 'bg-sky-50/75 hover:bg-sky-50' : 'bg-white hover:bg-slate-50/90'
        }`}
      >
        <td className="px-3 py-2.5 align-top" onClick={(e) => e.stopPropagation()}>
          <input
            type="checkbox"
            checked={isSelected}
            onChange={() => onToggleSelectRow(rec.id)}
            aria-label={`Pilih HOC ${rec.subject}`}
            className="mt-0.5 h-3.5 w-3.5 rounded border-slate-300 text-sky-900"
          />
        </td>

        <td className="px-2 py-2.5 align-top text-right font-mono tabular-nums text-slate-400">
          {rowIndex + 1}
        </td>

        <td className="px-3 py-2.5 align-top whitespace-nowrap">
          <div className="font-mono tabular-nums font-medium text-slate-900">
            {formatDateId(rec.receivedAt)}
          </div>
          <div className="font-mono text-[11px] tabular-nums text-slate-500">
            {formatTimeId(rec.receivedAt)}
          </div>
        </td>

        <td className="px-3 py-2.5 align-top" onClick={(e) => e.stopPropagation()}>
          <div className="flex items-center gap-1.5">
            <span
              className="h-2.5 w-1 rounded-xs shrink-0"
              style={{ backgroundColor: accentHex }}
              aria-hidden="true"
            />
            <select
              value={rec.senderCategory}
              onChange={(e) => onUpdateRecord(rec.id, { senderCategory: e.target.value })}
              aria-label={`Kategori pengirim untuk ${rec.reporterName}`}
              className="max-w-[155px] truncate rounded border border-transparent bg-transparent py-0.5 text-xs font-medium text-slate-800 hover:border-slate-300 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
            >
              {senderCategories.map((cat) => (
                <option key={cat} value={cat}>
                  {cat}
                </option>
              ))}
            </select>
          </div>
        </td>

        <td className="px-3 py-2.5 align-top max-w-[170px]">
          <p className="truncate font-medium text-slate-900">{rec.reporterName}</p>
          <p className="truncate font-mono text-[11px] text-slate-500">
            {rec.reporterEmail || '-'}
          </p>
        </td>

        <td className="px-3 py-2.5 align-top min-w-[130px]" onClick={(e) => e.stopPropagation()}>
          <input
            type="text"
            value={rec.location}
            onChange={(e) => onUpdateRecord(rec.id, { location: e.target.value })}
            aria-label="Lokasi temuan bahaya"
            className="w-full rounded border border-transparent bg-transparent px-1 py-0.5 text-xs text-slate-800 hover:border-slate-200 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
          />
        </td>

        <td className="px-3 py-2.5 align-top" onClick={(e) => e.stopPropagation()}>
          <select
            value={rec.hazardType}
            onChange={(e) =>
              onUpdateRecord(rec.id, { hazardType: e.target.value as HazardType })
            }
            aria-label="Jenis bahaya"
            className="max-w-[165px] truncate rounded border border-transparent bg-transparent py-0.5 text-xs text-slate-800 hover:border-slate-300 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
          >
            {HAZARD_TYPES.map((t) => (
              <option key={t} value={t}>
                {t}
              </option>
            ))}
          </select>
        </td>

        <td className="px-3 py-2.5 align-top whitespace-nowrap" onClick={(e) => e.stopPropagation()}>
          <select
            value={rec.riskLevel}
            onChange={(e) =>
              onUpdateRecord(rec.id, { riskLevel: e.target.value as RiskLevel })
            }
            aria-label="Tingkat risiko"
            className={`rounded border border-transparent bg-transparent py-0.5 text-xs hover:border-slate-300 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none ${riskTextClass(
              rec.riskLevel
            )}`}
          >
            {RISK_LEVELS.map((lvl) => (
              <option key={lvl} value={lvl} className="text-slate-900 font-normal">
                {lvl}
              </option>
            ))}
          </select>
        </td>

        <td className="px-3 py-2.5 align-top min-w-[260px] max-w-[380px]">
          <p className="line-clamp-2 text-xs leading-relaxed text-slate-800">
            {rec.hazardDescription}
          </p>
          {rec.hasAttachments && (
            <span className="mt-1 inline-flex items-center gap-1 text-[11px] text-slate-500">
              <Paperclip className="h-3 w-3" />
              {rec.attachmentNames.length > 0
                ? `${rec.attachmentNames.length} foto/lampiran`
                : 'Ada foto/lampiran'}
            </span>
          )}
        </td>

        <td className="px-3 py-2.5 align-top min-w-[200px] max-w-[260px]" onClick={(e) => e.stopPropagation()}>
          <input
            type="text"
            value={rec.correctiveAction}
            onChange={(e) => onUpdateRecord(rec.id, { correctiveAction: e.target.value })}
            aria-label="Tindakan perbaikan"
            className="w-full rounded border border-transparent bg-transparent px-1 py-0.5 text-xs text-slate-700 hover:border-slate-200 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
          />
        </td>

        <td className="px-3 py-2.5 align-top min-w-[110px]" onClick={(e) => e.stopPropagation()}>
          <input
            type="text"
            value={rec.pic}
            onChange={(e) => onUpdateRecord(rec.id, { pic: e.target.value })}
            aria-label="PIC"
            className="w-full rounded border border-transparent bg-transparent px-1 py-0.5 text-xs text-slate-700 hover:border-slate-200 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
          />
        </td>

        <td className="px-3 py-2.5 align-top whitespace-nowrap" onClick={(e) => e.stopPropagation()}>
          <select
            value={rec.status}
            onChange={(e) =>
              onUpdateRecord(rec.id, { status: e.target.value as HocStatus })
            }
            aria-label="Status tindak lanjut"
            className={`rounded border border-transparent bg-transparent py-0.5 text-xs hover:border-slate-300 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none ${statusTextClass(
              rec.status
            )}`}
          >
            {HOC_STATUSES.map((st) => (
              <option key={st} value={st} className="text-slate-900 font-normal">
                {st}
              </option>
            ))}
          </select>
        </td>
      </tr>
    );
  };

  return (
    <div className="flex flex-1 flex-col min-h-0">
      {/* Compact HSE Filter & Spreadsheet Controls Toolbar */}
      <div className="border-b border-slate-200 bg-white px-6 py-3 space-y-2.5">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="relative flex-1 min-w-[220px] max-w-sm">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => onSearchChange(e.target.value)}
              placeholder="Cari pelapor, lokasi, temuan bahaya, PIC..."
              className="w-full rounded-md border border-slate-300 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>

          <select
            value={senderCategoryFilter}
            onChange={(e) => onSenderCategoryFilterChange(e.target.value)}
            aria-label="Filter kategori pengirim"
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-sky-800 focus:outline-none"
          >
            <option value="ALL">Semua Kategori Pengirim</option>
            {senderCategories.map((cat) => (
              <option key={cat} value={cat}>
                {cat}
              </option>
            ))}
          </select>

          <select
            value={hazardTypeFilter}
            onChange={(e) => onHazardTypeFilterChange(e.target.value)}
            aria-label="Filter jenis bahaya"
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-sky-800 focus:outline-none"
          >
            <option value="ALL">Semua Jenis Bahaya</option>
            {HAZARD_TYPES.map((t) => (
              <option key={t} value={t}>
                {t}
              </option>
            ))}
          </select>

          <select
            value={riskFilter}
            onChange={(e) => onRiskFilterChange(e.target.value)}
            aria-label="Filter tingkat risiko"
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-sky-800 focus:outline-none"
          >
            <option value="ALL">Semua Risiko</option>
            {RISK_LEVELS.map((r) => (
              <option key={r} value={r}>
                Risiko {r}
              </option>
            ))}
          </select>

          <select
            value={statusFilter}
            onChange={(e) => onStatusFilterChange(e.target.value)}
            aria-label="Filter status HOC"
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-sky-800 focus:outline-none"
          >
            <option value="ALL">Semua Status</option>
            {HOC_STATUSES.map((s) => (
              <option key={s} value={s}>
                {s}
              </option>
            ))}
          </select>

          <div className="flex items-center gap-1.5 text-xs">
            <input
              type="date"
              value={dateFrom}
              onChange={(e) => onDateFromChange(e.target.value)}
              aria-label="Dari tanggal masuk"
              className="rounded-md border border-slate-300 px-2 py-1 font-mono text-xs text-slate-800"
            />
            <span className="text-slate-400">–</span>
            <input
              type="date"
              value={dateTo}
              onChange={(e) => onDateToChange(e.target.value)}
              aria-label="Sampai tanggal masuk"
              className="rounded-md border border-slate-300 px-2 py-1 font-mono text-xs text-slate-800"
            />
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center rounded-md bg-slate-100 p-0.5 text-xs">
              <button
                type="button"
                onClick={() => onGroupBySenderCategoryChange(true)}
                className={`rounded px-2.5 py-1 font-medium whitespace-nowrap transition-colors ${
                  groupBySenderCategory
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Kelompok Kategori Pengirim
              </button>
              <button
                type="button"
                onClick={() => onGroupBySenderCategoryChange(false)}
                className={`rounded px-2.5 py-1 font-medium whitespace-nowrap transition-colors ${
                  !groupBySenderCategory
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Tabel Datar Excel
              </button>
            </div>

            <select
              value={sortOrder}
              onChange={(e) => onSortOrderChange(e.target.value as HocSortOrder)}
              aria-label="Urutan tabel HOC"
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700"
            >
              <option value="sender_category_then_date">Urut: Kategori Pengirim → Tanggal Terbaru</option>
              <option value="date_desc">Urut: Tanggal Masuk Terbaru</option>
              <option value="date_asc">Urut: Tanggal Masuk Terlama</option>
              <option value="risk_desc">Urut: Risiko Tertinggi dulu</option>
            </select>

            {hasActiveFilters && (
              <button
                type="button"
                onClick={onResetFilters}
                className="px-1.5 text-xs font-medium text-sky-900 hover:text-sky-950 whitespace-nowrap"
              >
                Reset Filter
              </button>
            )}
          </div>

          <div className="font-mono text-xs tabular-nums text-slate-500 whitespace-nowrap">
            Menampilkan <strong className="font-semibold text-slate-900">{records.length}</strong>{' '}
            dari {totalCount} HOC
          </div>
        </div>

        {/* Bulk action bar when rows checked */}
        {selectedIds.size > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-md border border-sky-200 bg-sky-50/70 px-3.5 py-2 text-xs">
            <span className="font-mono font-medium tabular-nums text-sky-950">
              {selectedIds.size} HOC dipilih
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1">
                <select
                  value={bulkCat}
                  onChange={(e) => setBulkCat(e.target.value)}
                  className="rounded border border-slate-300 bg-white px-2 py-1 text-xs text-slate-800"
                >
                  <option value="">Ubah kategori pengirim...</option>
                  {senderCategories.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  disabled={!bulkCat}
                  onClick={() => {
                    if (bulkCat) {
                      onBulkUpdateSenderCategory(bulkCat);
                      setBulkCat('');
                    }
                  }}
                  className="rounded bg-sky-900 px-2 py-1 text-xs font-medium text-white hover:bg-sky-950 disabled:opacity-40"
                >
                  Set
                </button>
              </div>

              <div className="flex items-center gap-1">
                <select
                  value={bulkStatus}
                  onChange={(e) => setBulkStatus(e.target.value)}
                  className="rounded border border-slate-300 bg-white px-2 py-1 text-xs text-slate-800"
                >
                  <option value="">Ubah status...</option>
                  {HOC_STATUSES.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  disabled={!bulkStatus}
                  onClick={() => {
                    if (bulkStatus) {
                      onBulkUpdateStatus(bulkStatus as HocStatus);
                      setBulkStatus('');
                    }
                  }}
                  className="rounded bg-sky-900 px-2 py-1 text-xs font-medium text-white hover:bg-sky-950 disabled:opacity-40"
                >
                  Set
                </button>
              </div>

              <button
                type="button"
                onClick={onOpenExportModal}
                className="inline-flex items-center gap-1 rounded bg-emerald-700 px-2.5 py-1 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
              >
                <FileSpreadsheet className="h-3.5 w-3.5" />
                Ekspor Pilihan
              </button>

              <button
                type="button"
                onClick={onBulkDeleteSelected}
                className="inline-flex items-center gap-1 rounded border border-red-200 bg-white px-2.5 py-1 text-xs font-medium text-red-700 hover:bg-red-50 whitespace-nowrap"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Hapus
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Main Excel-style HOC Data Grid */}
      <div className="flex-1 overflow-auto bg-white">
        {isLoading ? (
          <table className="w-full border-collapse text-left">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                <th className="w-9 px-3 py-2.5" />
                <th className="w-10 px-2 py-2.5 text-right">No</th>
                <th className="w-28 px-3 py-2.5">Tgl Masuk</th>
                <th className="w-40 px-3 py-2.5">Kategori Pengirim</th>
                <th className="w-44 px-3 py-2.5">Pelapor</th>
                <th className="w-36 px-3 py-2.5">Lokasi</th>
                <th className="w-40 px-3 py-2.5">Jenis Bahaya</th>
                <th className="w-24 px-3 py-2.5">Risiko</th>
                <th className="px-3 py-2.5">Deskripsi Temuan Bahaya</th>
                <th className="w-52 px-3 py-2.5">Tindakan Perbaikan</th>
                <th className="w-28 px-3 py-2.5">PIC</th>
                <th className="w-28 px-3 py-2.5">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {Array.from({ length: 7 }).map((_, i) => (
                <tr key={i} className="animate-pulse">
                  <td className="px-3 py-3"><div className="h-3.5 w-3.5 rounded bg-slate-200" /></td>
                  <td className="px-2 py-3"><div className="ml-auto h-3 w-4 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-20 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-28 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-28 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-24 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-28 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-14 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-full rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-36 rounded bg-slate-100" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-16 rounded bg-slate-100" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-14 rounded bg-slate-200" /></td>
                </tr>
              ))}
            </tbody>
          </table>
        ) : totalCount === 0 ? (
          <div className="flex h-full min-h-[460px] items-center justify-center bg-slate-50/50 p-6">
            <div className="w-full max-w-3xl space-y-5">
              {/* Dominant direct Outlook Drag-and-Drop Zone */}
              <div className="rounded-lg border-2 border-dashed border-sky-800/40 bg-white px-8 py-12 text-center transition-colors hover:border-sky-800">
                <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-lg bg-sky-50 text-sky-900">
                  <Upload className="h-6 w-6" />
                </div>

                <h2 className="mt-4 text-xl font-bold tracking-tight text-slate-900 text-balance">
                  Seret beberapa email Hazard Observation Card langsung dari Microsoft Outlook ke sini
                </h2>

                <p className="mx-auto mt-2 max-w-xl text-sm leading-relaxed text-slate-600">
                  Pilih beberapa email HOC di Outlook lalu seret langsung ke layar ini. Aplikasi otomatis membaca file{' '}
                  <span className="font-mono font-medium text-slate-800">.msg</span> (Outlook Classic),{' '}
                  <span className="font-mono font-medium text-slate-800">.eml</span> (New Outlook / Mac), atau satu folder penuh, lalu menyusunnya ke tabel Excel berdasarkan kategori pengirim dan tanggal masuk.
                </p>

                <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                  <button
                    type="button"
                    onClick={onTriggerFileImport}
                    className="inline-flex items-center gap-2 rounded-md bg-sky-900 px-4 py-2.5 text-xs font-semibold text-white hover:bg-sky-950 transition-colors whitespace-nowrap"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    Pilih File Email Outlook (.msg / .eml / .csv)
                  </button>

                  <button
                    type="button"
                    onClick={onOpenSourcesTab}
                    className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-slate-800 hover:bg-slate-50 transition-colors whitespace-nowrap"
                  >
                    <FolderSync className="h-3.5 w-3.5 text-sky-900" />
                    Sinkronkan Outlook / Tempel Teks
                  </button>
                </div>

                <p className="mt-5 text-xs text-slate-500">
                  Tip Outlook Windows: Blok banyak email HOC dengan <span className="font-mono">Ctrl + Klik</span> atau{' '}
                  <span className="font-mono">Shift + Klik</span>, lalu seret langsung ke browser ini (atau seret dulu ke folder Desktop lalu jatuhkan seluruh file <span className="font-mono">.msg</span> ke sini).
                </p>
              </div>

              {/* Quiet secondary utilities row */}
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-slate-200 bg-white px-5 py-3 text-xs text-slate-600">
                <span>
                  Mendukung impor massal: <span className="font-mono text-slate-800">.msg</span> ·{' '}
                  <span className="font-mono text-slate-800">.eml</span> ·{' '}
                  <span className="font-mono text-slate-800">.mbox</span> ·{' '}
                  <span className="font-mono text-slate-800">.csv</span> · Folder email
                </span>
                <div className="flex items-center gap-4">
                  <button
                    type="button"
                    onClick={onOpenSourcesTab}
                    className="inline-flex items-center gap-1 font-medium text-sky-900 hover:text-sky-950 whitespace-nowrap"
                  >
                    <ClipboardPaste className="h-3.5 w-3.5" />
                    Tempel Isi Email
                  </button>
                  <button
                    type="button"
                    onClick={downloadHocCsvTemplate}
                    className="inline-flex items-center gap-1 font-medium text-slate-700 hover:text-slate-950 whitespace-nowrap"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Template CSV
                  </button>
                </div>
              </div>
            </div>
          </div>
        ) : records.length === 0 ? (
          <div className="flex h-full min-h-[300px] flex-col items-center justify-center p-8 text-center">
            <p className="text-sm font-semibold text-slate-900">
              Tidak ada data HOC yang cocok dengan filter
            </p>
            <button
              type="button"
              onClick={onResetFilters}
              className="mt-3 rounded-md border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-semibold text-slate-800 hover:bg-slate-50"
            >
              Reset Filter
            </button>
          </div>
        ) : (
          <table className="w-full border-collapse text-left">
            <thead className="sticky top-0 z-10 bg-slate-50 shadow-[inset_0_-1px_0_0_#e2e8f0]">
              <tr className="text-xs font-semibold text-slate-600">
                <th className="w-9 px-3 py-2.5">
                  <input
                    type="checkbox"
                    checked={allVisibleSelected}
                    onChange={onToggleSelectAllVisible}
                    aria-label="Pilih semua baris HOC yang tampil"
                    className="h-3.5 w-3.5 rounded border-slate-300 text-sky-900"
                  />
                </th>
                <th className="w-10 px-2 py-2.5 text-right">No</th>
                <th className="w-28 px-3 py-2.5 whitespace-nowrap">Tgl Masuk</th>
                <th className="w-44 px-3 py-2.5 whitespace-nowrap">Kategori Pengirim</th>
                <th className="w-44 px-3 py-2.5 whitespace-nowrap">Pelapor</th>
                <th className="w-36 px-3 py-2.5 whitespace-nowrap">Lokasi</th>
                <th className="w-44 px-3 py-2.5 whitespace-nowrap">Jenis Bahaya</th>
                <th className="w-24 px-3 py-2.5 whitespace-nowrap">Risiko</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Deskripsi Temuan Bahaya</th>
                <th className="w-56 px-3 py-2.5 whitespace-nowrap">Tindakan Perbaikan</th>
                <th className="w-28 px-3 py-2.5 whitespace-nowrap">PIC</th>
                <th className="w-28 px-3 py-2.5 whitespace-nowrap">Status</th>
              </tr>
            </thead>
            <tbody>
              {groupBySenderCategory && groupedSections
                ? (() => {
                    let idxCounter = 0;
                    return groupedSections.map(([category, groupItems]) => {
                      const isCollapsed = collapsedGroups.has(category);
                      const accentHex = accentMap.get(category) || '#475569';
                      const highCount = groupItems.filter((r) => r.riskLevel === 'Tinggi').length;
                      const openCount = groupItems.filter((r) => r.status === 'Open').length;

                      return (
                        <Fragment key={category}>
                          <tr className="border-b border-slate-200 bg-slate-100/80">
                            <td colSpan={12} className="px-3 py-2">
                              <button
                                type="button"
                                onClick={() => toggleCollapse(category)}
                                className="flex w-full items-center justify-between gap-4 text-left"
                              >
                                <div className="flex items-center gap-2">
                                  {isCollapsed ? (
                                    <ChevronRight className="h-3.5 w-3.5 text-slate-500" />
                                  ) : (
                                    <ChevronDown className="h-3.5 w-3.5 text-slate-500" />
                                  )}
                                  <span
                                    className="h-3 w-1 rounded-xs shrink-0"
                                    style={{ backgroundColor: accentHex }}
                                    aria-hidden="true"
                                  />
                                  <span className="text-xs font-semibold text-slate-900">
                                    {category}
                                  </span>
                                  <span className="font-mono text-xs tabular-nums text-slate-500">
                                    · {groupItems.length} HOC
                                    {highCount > 0 ? ` · ${highCount} Risiko Tinggi` : ''}
                                    {openCount > 0 ? ` · ${openCount} Open` : ''}
                                  </span>
                                </div>
                              </button>
                            </td>
                          </tr>
                          {!isCollapsed &&
                            groupItems.map((rec) => {
                              const current = idxCounter;
                              idxCounter += 1;
                              return renderRow(rec, current);
                            })}
                        </Fragment>
                      );
                    });
                  })()
                : records.map((rec, idx) => renderRow(rec, idx))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
