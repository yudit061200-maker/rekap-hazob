import {
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  FolderSync,
  Paperclip,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { Fragment, useMemo, useState } from 'react';
import { CategoryRule, EmailRecord } from '../types/email';
import { formatDateId, formatTimeId } from '../utils/categorizer';
import { downloadOutlookCsvTemplate } from '../utils/emailParser';

export type TableSortOrder = 'category_then_date' | 'date_desc' | 'date_asc' | 'sender_asc';

interface EmailRecapTableProps {
  emails: EmailRecord[];
  allEmailsCount: number;
  rules: CategoryRule[];
  categories: string[];
  selectedCategoryFilter: string;
  searchQuery: string;
  dateFrom: string;
  dateTo: string;
  onlyUnread: boolean;
  onlyWithAttachments: boolean;
  sortOrder: TableSortOrder;
  groupByCategory: boolean;
  isLoading: boolean;
  selectedIds: Set<string>;
  onSearchChange: (value: string) => void;
  onDateFromChange: (value: string) => void;
  onDateToChange: (value: string) => void;
  onQuickDateRange: (days: number | null) => void;
  onToggleOnlyUnread: () => void;
  onToggleOnlyWithAttachments: () => void;
  onSortOrderChange: (value: TableSortOrder) => void;
  onGroupByCategoryChange: (value: boolean) => void;
  onResetFilters: () => void;
  onToggleSelectRow: (id: string) => void;
  onToggleSelectAllVisible: () => void;
  onBulkUpdateCategory: (category: string) => void;
  onBulkDeleteSelected: () => void;
  onUpdateRowCategory: (id: string, category: string) => void;
  onUpdateRowNotes: (id: string, notes: string) => void;
  onOpenDetail: (email: EmailRecord) => void;
  onOpenExportModal: () => void;
  onTriggerFileImport: () => void;
  onOpenConnectView: () => void;
}

export function EmailRecapTable({
  emails,
  allEmailsCount,
  rules,
  categories,
  selectedCategoryFilter,
  searchQuery,
  dateFrom,
  dateTo,
  onlyUnread,
  onlyWithAttachments,
  sortOrder,
  groupByCategory,
  isLoading,
  selectedIds,
  onSearchChange,
  onDateFromChange,
  onDateToChange,
  onQuickDateRange,
  onToggleOnlyUnread,
  onToggleOnlyWithAttachments,
  onSortOrderChange,
  onGroupByCategoryChange,
  onResetFilters,
  onToggleSelectRow,
  onToggleSelectAllVisible,
  onBulkUpdateCategory,
  onBulkDeleteSelected,
  onUpdateRowCategory,
  onUpdateRowNotes,
  onOpenDetail,
  onOpenExportModal,
  onTriggerFileImport,
  onOpenConnectView,
}: EmailRecapTableProps) {
  const [collapsedGroups, setCollapsedGroups] = useState<Set<string>>(new Set());
  const [bulkCategoryValue, setBulkCategoryValue] = useState('');

  const accentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of rules) {
      map.set(r.category, r.accentHex);
    }
    return map;
  }, [rules]);

  const groupedSections = useMemo(() => {
    if (!groupByCategory) return null;
    const map = new Map<string, EmailRecord[]>();
    for (const email of emails) {
      const list = map.get(email.category) || [];
      list.push(email);
      map.set(email.category, list);
    }
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], 'id'));
  }, [emails, groupByCategory]);

  const allVisibleSelected =
    emails.length > 0 && emails.every((email) => selectedIds.has(email.id));

  const toggleGroupCollapse = (category: string) => {
    setCollapsedGroups((prev) => {
      const next = new Set(prev);
      if (next.has(category)) {
        next.delete(category);
      } else {
        next.add(category);
      }
      return next;
    });
  };

  const hasActiveFilters =
    Boolean(searchQuery.trim()) ||
    Boolean(dateFrom) ||
    Boolean(dateTo) ||
    onlyUnread ||
    onlyWithAttachments ||
    selectedCategoryFilter !== 'ALL';

  const renderRow = (email: EmailRecord, rowIndex: number) => {
    const accentHex = accentMap.get(email.category) || '#64748B';
    const isSelected = selectedIds.has(email.id);

    return (
      <tr
        key={email.id}
        onClick={() => onOpenDetail(email)}
        className={`group cursor-pointer border-b border-slate-100 text-xs transition-colors ${
          isSelected
            ? 'bg-sky-50/70 hover:bg-sky-50'
            : email.isRead
              ? 'bg-white hover:bg-slate-50/90'
              : 'bg-slate-50/40 hover:bg-slate-100/70'
        }`}
      >
        <td
          className="px-3 py-2.5 align-top"
          onClick={(e) => e.stopPropagation()}
        >
          <input
            type="checkbox"
            checked={isSelected}
            onChange={() => onToggleSelectRow(email.id)}
            aria-label={`Pilih email ${email.subject}`}
            className="mt-0.5 h-3.5 w-3.5 rounded border-slate-300 text-sky-900 focus:ring-sky-800"
          />
        </td>

        <td className="px-2 py-2.5 align-top text-right font-mono tabular-nums text-slate-400">
          {rowIndex + 1}
        </td>

        <td className="px-3 py-2.5 align-top whitespace-nowrap">
          <div className="font-mono tabular-nums font-medium text-slate-900">
            {formatDateId(email.receivedAt)}
          </div>
          <div className="font-mono text-[11px] tabular-nums text-slate-500">
            {formatTimeId(email.receivedAt)}
          </div>
        </td>

        <td
          className="px-3 py-2.5 align-top"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="flex items-center gap-1.5">
            <span
              className="h-2.5 w-1 rounded-xs shrink-0"
              style={{ backgroundColor: accentHex }}
              aria-hidden="true"
            />
            <select
              value={email.category}
              onChange={(e) => onUpdateRowCategory(email.id, e.target.value)}
              aria-label={`Kategori pengirim untuk ${email.senderName}`}
              className="max-w-[168px] truncate rounded border border-transparent bg-transparent py-0.5 pr-1 text-xs font-medium text-slate-800 hover:border-slate-300 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
            >
              {categories.map((cat) => (
                <option key={cat} value={cat}>
                  {cat}
                </option>
              ))}
            </select>
          </div>
          {email.matchedRuleLabel && (
            <p className="mt-0.5 pl-2.5 text-[10px] text-slate-400 truncate max-w-[168px]">
              {email.matchedRuleLabel}
            </p>
          )}
        </td>

        <td className="px-3 py-2.5 align-top max-w-[200px]">
          <p className={`truncate ${email.isRead ? 'font-medium text-slate-900' : 'font-semibold text-slate-950'}`}>
            {email.senderName}
          </p>
          <p className="mt-0.5 truncate font-mono text-[11px] text-slate-500">
            {email.senderEmail || '-'}
          </p>
        </td>

        <td className="px-3 py-2.5 align-top min-w-[300px] max-w-[480px]">
          <div className="flex items-baseline gap-2">
            <p className={`truncate ${email.isRead ? 'font-medium text-slate-900' : 'font-semibold text-slate-950'}`}>
              {email.subject}
            </p>
            {!email.isRead && (
              <span className="shrink-0 text-[10px] font-semibold text-sky-800">
                · Baru
              </span>
            )}
            {email.importance === 'high' && (
              <span className="shrink-0 text-[10px] font-semibold text-red-700">
                · Penting
              </span>
            )}
          </div>
          <p className="mt-0.5 line-clamp-2 text-[11px] leading-relaxed text-slate-600">
            {email.summary}
          </p>
        </td>

        <td className="px-3 py-2.5 align-top whitespace-nowrap text-slate-600">
          {email.hasAttachments ? (
            <span className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-700">
              <Paperclip className="h-3 w-3 text-slate-500" />
              {email.attachmentNames.length > 0 ? email.attachmentNames.length : 'Ada'}
            </span>
          ) : (
            <span className="text-slate-300">-</span>
          )}
        </td>

        <td
          className="px-3 py-2.5 align-top min-w-[160px]"
          onClick={(e) => e.stopPropagation()}
        >
          <input
            type="text"
            value={email.notes}
            onChange={(e) => onUpdateRowNotes(email.id, e.target.value)}
            placeholder="Tambah catatan..."
            aria-label={`Catatan untuk email ${email.subject}`}
            className="w-full rounded border border-transparent bg-transparent px-1.5 py-1 text-xs text-slate-700 placeholder:text-slate-300 hover:border-slate-200 hover:bg-white focus:border-sky-800 focus:bg-white focus:outline-none"
          />
        </td>
      </tr>
    );
  };

  return (
    <div className="flex flex-1 flex-col min-h-0">
      {/* Workspace filter & spreadsheet toolbar */}
      <div className="border-b border-slate-200 bg-white px-6 py-3 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          {/* Live search */}
          <div className="relative flex-1 min-w-[240px] max-w-md">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => onSearchChange(e.target.value)}
              placeholder="Cari pengirim, alamat email, subjek, atau ringkasan isi..."
              className="w-full rounded-md border border-slate-300 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none focus:ring-2 focus:ring-sky-800/15"
            />
          </div>

          {/* Date range + presets */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1.5 text-xs text-slate-600">
              <label htmlFor="filter-date-from" className="sr-only">
                Dari tanggal
              </label>
              <input
                id="filter-date-from"
                type="date"
                value={dateFrom}
                onChange={(e) => onDateFromChange(e.target.value)}
                className="rounded-md border border-slate-300 px-2 py-1 text-xs font-mono text-slate-800 focus:border-sky-800 focus:outline-none"
              />
              <span className="text-slate-400">–</span>
              <label htmlFor="filter-date-to" className="sr-only">
                Sampai tanggal
              </label>
              <input
                id="filter-date-to"
                type="date"
                value={dateTo}
                onChange={(e) => onDateToChange(e.target.value)}
                className="rounded-md border border-slate-300 px-2 py-1 text-xs font-mono text-slate-800 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div className="flex items-center rounded-md bg-slate-100 p-0.5 text-xs">
              <button
                type="button"
                onClick={() => onQuickDateRange(null)}
                className={`rounded px-2 py-1 font-medium transition-colors whitespace-nowrap ${
                  !dateFrom && !dateTo
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Semua
              </button>
              <button
                type="button"
                onClick={() => onQuickDateRange(7)}
                className="rounded px-2 py-1 font-medium text-slate-600 hover:text-slate-900 transition-colors whitespace-nowrap"
              >
                7 Hari
              </button>
              <button
                type="button"
                onClick={() => onQuickDateRange(30)}
                className="rounded px-2 py-1 font-medium text-slate-600 hover:text-slate-900 transition-colors whitespace-nowrap"
              >
                30 Hari
              </button>
            </div>
          </div>
        </div>

        {/* Second compact toolbar line: sorting, grouping, toggles */}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center rounded-md bg-slate-100 p-0.5 text-xs">
              <button
                type="button"
                onClick={() => onGroupByCategoryChange(true)}
                className={`rounded px-2.5 py-1 font-medium transition-colors whitespace-nowrap ${
                  groupByCategory
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Kelompok per Kategori
              </button>
              <button
                type="button"
                onClick={() => onGroupByCategoryChange(false)}
                className={`rounded px-2.5 py-1 font-medium transition-colors whitespace-nowrap ${
                  !groupByCategory
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Tabel Datar Excel
              </button>
            </div>

            <select
              value={sortOrder}
              onChange={(e) => onSortOrderChange(e.target.value as TableSortOrder)}
              aria-label="Urutkan tabel email"
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-sky-800 focus:outline-none"
            >
              <option value="category_then_date">Urut: Kategori → Tanggal Terbaru</option>
              <option value="date_desc">Urut: Tanggal Masuk Terbaru</option>
              <option value="date_asc">Urut: Tanggal Masuk Terlama</option>
              <option value="sender_asc">Urut: Nama Pengirim (A–Z)</option>
            </select>

            <button
              type="button"
              onClick={onToggleOnlyUnread}
              className={`rounded-md border px-2.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                onlyUnread
                  ? 'border-sky-800 bg-sky-50 text-sky-900'
                  : 'border-slate-300 bg-white text-slate-600 hover:bg-slate-50'
              }`}
            >
              Belum Dibaca
            </button>

            <button
              type="button"
              onClick={onToggleOnlyWithAttachments}
              className={`rounded-md border px-2.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                onlyWithAttachments
                  ? 'border-sky-800 bg-sky-50 text-sky-900'
                  : 'border-slate-300 bg-white text-slate-600 hover:bg-slate-50'
              }`}
            >
              Ada Lampiran
            </button>

            {hasActiveFilters && (
              <button
                type="button"
                onClick={onResetFilters}
                className="text-xs font-medium text-sky-800 hover:text-sky-950 px-1.5 whitespace-nowrap"
              >
                Reset Filter
              </button>
            )}
          </div>

          <div className="text-xs text-slate-500 font-mono tabular-nums whitespace-nowrap">
            Menampilkan <strong className="font-semibold text-slate-900">{emails.length}</strong> dari{' '}
            {allEmailsCount} email
          </div>
        </div>

        {/* Bulk selection bar */}
        {selectedIds.size > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-md border border-sky-200 bg-sky-50/70 px-3.5 py-2 text-xs">
            <span className="font-medium text-sky-950 font-mono tabular-nums">
              {selectedIds.size} email dipilih
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1.5">
                <select
                  value={bulkCategoryValue}
                  onChange={(e) => setBulkCategoryValue(e.target.value)}
                  aria-label="Pilih kategori untuk ubah massal"
                  className="rounded border border-slate-300 bg-white px-2 py-1 text-xs text-slate-800"
                >
                  <option value="">Ubah kategori massal...</option>
                  {categories.map((cat) => (
                    <option key={cat} value={cat}>
                      {cat}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  disabled={!bulkCategoryValue}
                  onClick={() => {
                    if (bulkCategoryValue) {
                      onBulkUpdateCategory(bulkCategoryValue);
                      setBulkCategoryValue('');
                    }
                  }}
                  className="rounded bg-sky-900 px-2.5 py-1 text-xs font-medium text-white hover:bg-sky-950 disabled:opacity-40 whitespace-nowrap"
                >
                  Terapkan
                </button>
              </div>

              <button
                type="button"
                onClick={onOpenExportModal}
                className="inline-flex items-center gap-1 rounded border border-emerald-700 bg-emerald-700 px-2.5 py-1 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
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
                Hapus dari Rekap
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Main data grid viewport */}
      <div className="flex-1 overflow-auto bg-white">
        {isLoading ? (
          <table className="w-full border-collapse text-left">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                <th className="w-10 px-3 py-2.5" />
                <th className="w-10 px-2 py-2.5 text-right">No</th>
                <th className="w-32 px-3 py-2.5">Tanggal Masuk</th>
                <th className="w-48 px-3 py-2.5">Kategori Pengirim</th>
                <th className="w-52 px-3 py-2.5">Pengirim</th>
                <th className="px-3 py-2.5">Subjek &amp; Ringkasan Isi</th>
                <th className="w-20 px-3 py-2.5">Lampiran</th>
                <th className="w-44 px-3 py-2.5">Catatan</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {Array.from({ length: 8 }).map((_, idx) => (
                <tr key={idx} className="animate-pulse">
                  <td className="px-3 py-3"><div className="h-3.5 w-3.5 rounded bg-slate-200" /></td>
                  <td className="px-2 py-3"><div className="ml-auto h-3 w-5 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-20 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-28 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3.5 w-36 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3 space-y-1.5">
                    <div className="h-3.5 w-2/3 rounded bg-slate-200" />
                    <div className="h-3 w-full rounded bg-slate-100" />
                  </td>
                  <td className="px-3 py-3"><div className="h-3 w-8 rounded bg-slate-200" /></td>
                  <td className="px-3 py-3"><div className="h-3 w-24 rounded bg-slate-100" /></td>
                </tr>
              ))}
            </tbody>
          </table>
        ) : allEmailsCount === 0 ? (
          <div className="flex h-full min-h-[420px] items-center justify-center p-8 bg-slate-50/50">
            <div className="w-full max-w-2xl rounded-lg border border-slate-200 bg-white p-8">
              <p className="text-xs font-medium text-sky-900">
                Rekap Otomatis Outlook ke Tabel Excel
              </p>
              <h2 className="mt-1.5 text-xl font-bold tracking-tight text-slate-900 text-balance">
                Muat email Microsoft Outlook untuk langsung tersusun dalam satu tabel Excel
              </h2>
              <p className="mt-2 text-sm leading-relaxed text-slate-600">
                Semua email akan diringkas isinya secara otomatis, dikelompokkan berdasarkan kategori pengirim (Keuangan, Klien, Vendor, HR, IT, Legal), dan diurutkan menurut tanggal masuk tanpa perlu membuka pesan satu per satu.
              </p>

              <div className="mt-6 grid grid-cols-1 gap-4 sm:grid-cols-2">
                <div className="flex flex-col justify-between rounded-md border border-slate-200 p-4">
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      1. Hubungkan Microsoft Outlook
                    </h3>
                    <p className="mt-1 text-xs leading-relaxed text-slate-600">
                      Tarik email kotak masuk secara otomatis via Microsoft Graph API OAuth 2.0.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={onOpenConnectView}
                    className="mt-4 inline-flex items-center justify-center gap-2 rounded-md bg-sky-900 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-950 transition-colors whitespace-nowrap"
                  >
                    <FolderSync className="h-3.5 w-3.5" />
                    Hubungkan Outlook
                  </button>
                </div>

                <div className="flex flex-col justify-between rounded-md border border-slate-200 p-4">
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      2. Impor File Outlook (.eml / .csv)
                    </h3>
                    <p className="mt-1 text-xs leading-relaxed text-slate-600">
                      Pilih banyak file <span className="font-mono">.eml</span>, ekspor <span className="font-mono">.csv</span> Outlook, atau <span className="font-mono">.mbox</span> sekaligus.
                    </p>
                  </div>
                  <div className="mt-4 flex items-center gap-2">
                    <button
                      type="button"
                      onClick={onTriggerFileImport}
                      className="flex-1 inline-flex items-center justify-center gap-2 rounded-md bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-800 transition-colors whitespace-nowrap"
                    >
                      <Upload className="h-3.5 w-3.5" />
                      Impor File
                    </button>
                    <button
                      type="button"
                      onClick={downloadOutlookCsvTemplate}
                      title="Unduh Template CSV Outlook"
                      className="inline-flex items-center justify-center rounded-md border border-slate-300 bg-white p-2 text-slate-700 hover:bg-slate-50 transition-colors"
                      aria-label="Unduh template CSV Outlook"
                    >
                      <Download className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        ) : emails.length === 0 ? (
          <div className="flex h-full min-h-[320px] flex-col items-center justify-center p-8 text-center">
            <p className="text-sm font-semibold text-slate-900">
              Tidak ada email yang cocok dengan filter aktif
            </p>
            <p className="mt-1 text-xs text-slate-500">
              Ubah kata kunci pencarian, rentang tanggal masuk, atau kategori pengirim.
            </p>
            <button
              type="button"
              onClick={onResetFilters}
              className="mt-4 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 transition-colors"
            >
              Reset Semua Filter
            </button>
          </div>
        ) : (
          <table className="w-full border-collapse text-left">
            <thead className="sticky top-0 z-10 bg-slate-50 shadow-[inset_0_-1px_0_0_#e2e8f0]">
              <tr className="text-xs font-semibold text-slate-600">
                <th className="w-10 px-3 py-2.5">
                  <input
                    type="checkbox"
                    checked={allVisibleSelected}
                    onChange={onToggleSelectAllVisible}
                    aria-label="Pilih semua email yang tampil"
                    className="h-3.5 w-3.5 rounded border-slate-300 text-sky-900 focus:ring-sky-800"
                  />
                </th>
                <th className="w-10 px-2 py-2.5 text-right">No</th>
                <th className="w-32 px-3 py-2.5 whitespace-nowrap">Tanggal Masuk</th>
                <th className="w-48 px-3 py-2.5 whitespace-nowrap">Kategori Pengirim</th>
                <th className="w-52 px-3 py-2.5 whitespace-nowrap">Pengirim</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Subjek &amp; Ringkasan Isi Otomatis</th>
                <th className="w-20 px-3 py-2.5 whitespace-nowrap">Lampiran</th>
                <th className="w-44 px-3 py-2.5 whitespace-nowrap">Catatan Excel</th>
              </tr>
            </thead>

            <tbody>
              {groupByCategory && groupedSections
                ? (() => {
                    let runningIndex = 0;
                    return groupedSections.map(([category, groupEmails]) => {
                      const isCollapsed = collapsedGroups.has(category);
                      const accentHex = accentMap.get(category) || '#64748B';
                      const unreadInGroup = groupEmails.filter((e) => !e.isRead).length;
                      const latestDate = groupEmails.reduce(
                        (best, curr) =>
                          new Date(curr.receivedAt).getTime() > new Date(best).getTime()
                            ? curr.receivedAt
                            : best,
                        groupEmails[0].receivedAt
                      );

                      return (
                        <Fragment key={category}>
                          <tr className="border-b border-slate-200 bg-slate-100/80">
                            <td colSpan={8} className="px-3 py-2">
                              <button
                                type="button"
                                onClick={() => toggleGroupCollapse(category)}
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
                                  <span className="text-xs text-slate-500 font-mono tabular-nums">
                                    · {groupEmails.length} email
                                    {unreadInGroup > 0 ? ` · ${unreadInGroup} belum dibaca` : ''}
                                  </span>
                                </div>
                                <span className="text-[11px] font-mono tabular-nums text-slate-500 whitespace-nowrap">
                                  Terbaru: {formatDateId(latestDate)}
                                </span>
                              </button>
                            </td>
                          </tr>
                          {!isCollapsed &&
                            groupEmails.map((email) => {
                              const idx = runningIndex;
                              runningIndex += 1;
                              return renderRow(email, idx);
                            })}
                        </Fragment>
                      );
                    });
                  })()
                : emails.map((email, idx) => renderRow(email, idx))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
