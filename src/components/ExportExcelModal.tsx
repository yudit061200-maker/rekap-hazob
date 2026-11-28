import { Download, FileSpreadsheet, X } from 'lucide-react';
import { useState } from 'react';
import { EmailRecord, ExportExcelOptions } from '../types/email';
import { sanitizeSpreadsheetCell } from '../utils/categorizer';

interface ExportExcelModalProps {
  open: boolean;
  allEmails: EmailRecord[];
  filteredEmails: EmailRecord[];
  selectedIds: Set<string>;
  onClose: () => void;
}

export function ExportExcelModal({
  open,
  allEmails,
  filteredEmails,
  selectedIds,
  onClose,
}: ExportExcelModalProps) {
  const todayStamp = new Date().toISOString().slice(0, 10);
  const [scope, setScope] = useState<'filtered' | 'selected' | 'all'>(
    selectedIds.size > 0 ? 'selected' : 'filtered'
  );
  const [options, setOptions] = useState<ExportExcelOptions>({
    fileName: `rekap-email-outlook-${todayStamp}`,
    includeSummarySheet: true,
    splitSheetByCategory: true,
    includeNotesColumn: true,
    includeFullBodyColumn: false,
    sortBy: 'category_then_date',
  });
  const [exporting, setExporting] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  if (!open) return null;

  const targetEmails: EmailRecord[] =
    scope === 'selected'
      ? allEmails.filter((e) => selectedIds.has(e.id))
      : scope === 'all'
        ? allEmails
        : filteredEmails;

  const uniqueCategoryCount = new Set(targetEmails.map((e) => e.category)).size;

  const handleExportXlsx = async () => {
    if (targetEmails.length === 0) {
      setErrorMessage('Tidak ada email pada cakupan yang dipilih.');
      return;
    }

    setExporting(true);
    setErrorMessage(null);
    try {
      const response = await fetch('/api/export/excel', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          emails: targetEmails,
          options,
        }),
      });

      if (!response.ok) {
        const errData = (await response.json().catch(() => ({}))) as { error?: string };
        throw new Error(errData.error || 'Gagal membuat file Excel.');
      }

      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const safeName = (options.fileName.trim() || `rekap-email-outlook-${todayStamp}`).replace(
        /[^a-zA-Z0-9._-]/g,
        '-'
      );
      const link = document.createElement('a');
      link.href = url;
      link.download = safeName.endsWith('.xlsx') ? safeName : `${safeName}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      onClose();
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Gagal mengunduh file Excel.');
    } finally {
      setExporting(false);
    }
  };

  const handleExportCsv = () => {
    if (targetEmails.length === 0) {
      setErrorMessage('Tidak ada email pada cakupan yang dipilih.');
      return;
    }

    const sorted = [...targetEmails].sort((a, b) => {
      if (options.sortBy === 'category_then_date') {
        const c = a.category.localeCompare(b.category, 'id');
        if (c !== 0) return c;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (options.sortBy === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      if (options.sortBy === 'sender_asc') {
        return a.senderName.localeCompare(b.senderName, 'id');
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });

    const escapeCsv = (val: string) => {
      const safe = sanitizeSpreadsheetCell(val);
      return `"${safe.replace(/"/g, '""')}"`;
    };

    const headers = [
      'No',
      'Tanggal Masuk',
      'Jam',
      'Kategori Pengirim',
      'Nama Pengirim',
      'Email Pengirim',
      'Subjek Email',
      'Ringkasan Isi Otomatis',
      'Lampiran',
      'Status Baca',
      'Folder',
    ];
    if (options.includeNotesColumn) headers.push('Catatan Tindak Lanjut');
    if (options.includeFullBodyColumn) headers.push('Isi Lengkap');

    const lines = [headers.map(escapeCsv).join(',')];
    sorted.forEach((item, index) => {
      const d = new Date(item.receivedAt);
      const dateStr = Number.isNaN(d.getTime()) ? '-' : d.toISOString().slice(0, 10);
      const timeStr = Number.isNaN(d.getTime())
        ? '-'
        : `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
      const cols = [
        String(index + 1),
        dateStr,
        timeStr,
        item.category,
        item.senderName,
        item.senderEmail,
        item.subject,
        item.summary,
        item.hasAttachments ? item.attachmentNames.join('; ') || 'Ada' : '-',
        item.isRead ? 'Sudah Dibaca' : 'Belum Dibaca',
        item.folder,
      ];
      if (options.includeNotesColumn) cols.push(item.notes || '');
      if (options.includeFullBodyColumn) cols.push(item.bodyText || '');
      lines.push(cols.map(escapeCsv).join(','));
    });

    const blob = new Blob([`\uFEFF${lines.join('\r\n')}`], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const safeName = (options.fileName.trim() || `rekap-email-outlook-${todayStamp}`).replace(
      /[^a-zA-Z0-9._-]/g,
      '-'
    );
    const link = document.createElement('a');
    link.href = url;
    link.download = safeName.endsWith('.csv') ? safeName : `${safeName}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/35 p-4">
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="export-modal-title"
        className="w-full max-w-lg rounded-lg border border-slate-200 bg-white shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 id="export-modal-title" className="text-base font-semibold text-slate-900">
              Ekspor Rekap ke Excel (.xlsx)
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Susun seluruh email menjadi workbook rapi dengan filter otomatis dan sheet kategori.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
            aria-label="Tutup dialog ekspor"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-5 px-6 py-5">
          {/* Scope selection */}
          <div>
            <span className="block text-xs font-semibold text-slate-700">Cakupan Data Email</span>
            <div className="mt-2 grid grid-cols-3 gap-2">
              <button
                type="button"
                onClick={() => setScope('filtered')}
                className={`rounded-md border px-3 py-2 text-left transition-colors ${
                  scope === 'filtered'
                    ? 'border-sky-800 bg-sky-50/70 text-sky-950'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <p className="text-xs font-medium whitespace-nowrap">Hasil Filter</p>
                <p className="mt-0.5 font-mono text-xs tabular-nums text-slate-500">
                  {filteredEmails.length} email
                </p>
              </button>

              <button
                type="button"
                onClick={() => setScope('selected')}
                disabled={selectedIds.size === 0}
                className={`rounded-md border px-3 py-2 text-left transition-colors disabled:opacity-45 disabled:cursor-not-allowed ${
                  scope === 'selected'
                    ? 'border-sky-800 bg-sky-50/70 text-sky-950'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <p className="text-xs font-medium whitespace-nowrap">Dipilih</p>
                <p className="mt-0.5 font-mono text-xs tabular-nums text-slate-500">
                  {selectedIds.size} email
                </p>
              </button>

              <button
                type="button"
                onClick={() => setScope('all')}
                className={`rounded-md border px-3 py-2 text-left transition-colors ${
                  scope === 'all'
                    ? 'border-sky-800 bg-sky-50/70 text-sky-950'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <p className="text-xs font-medium whitespace-nowrap">Semua Data</p>
                <p className="mt-0.5 font-mono text-xs tabular-nums text-slate-500">
                  {allEmails.length} email
                </p>
              </button>
            </div>
          </div>

          {/* File name & sorting */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <label htmlFor="excel-filename" className="block text-xs font-semibold text-slate-700">
                Nama File
              </label>
              <input
                id="excel-filename"
                type="text"
                value={options.fileName}
                onChange={(e) => setOptions((prev) => ({ ...prev, fileName: e.target.value }))}
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-sky-800 focus:outline-none focus:ring-2 focus:ring-sky-800/15"
              />
            </div>

            <div>
              <label htmlFor="excel-sort" className="block text-xs font-semibold text-slate-700">
                Urutan Baris Excel
              </label>
              <select
                id="excel-sort"
                value={options.sortBy}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    sortBy: e.target.value as ExportExcelOptions['sortBy'],
                  }))
                }
                className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-sky-800 focus:outline-none focus:ring-2 focus:ring-sky-800/15"
              >
                <option value="category_then_date">Kategori Pengirim lalu Tanggal Terbaru</option>
                <option value="date_desc">Tanggal Masuk (Terbaru dulu)</option>
                <option value="date_asc">Tanggal Masuk (Terlama dulu)</option>
                <option value="sender_asc">Nama Pengirim (A–Z)</option>
              </select>
            </div>
          </div>

          {/* Workbook sheets & column checkboxes */}
          <div className="space-y-2.5 border-t border-slate-200 pt-4">
            <span className="block text-xs font-semibold text-slate-700">Struktur Workbook Excel</span>

            <label className="flex items-start gap-2.5 text-sm text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.includeSummarySheet}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, includeSummarySheet: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-800 focus:ring-sky-800"
              />
              <span>
                Sertakan sheet <strong className="font-medium text-slate-900">Ringkasan Kategori</strong>{' '}
                (total email, belum dibaca, dan tanggal terbaru per kategori)
              </span>
            </label>

            <label className="flex items-start gap-2.5 text-sm text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.splitSheetByCategory}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, splitSheetByCategory: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-800 focus:ring-sky-800"
              />
              <span>
                Buat sheet terpisah untuk setiap kategori pengirim (
                <span className="font-mono tabular-nums">{uniqueCategoryCount}</span> tab kategori)
              </span>
            </label>

            <label className="flex items-start gap-2.5 text-sm text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.includeNotesColumn}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, includeNotesColumn: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-800 focus:ring-sky-800"
              />
              <span>Sertakan kolom Catatan Tindak Lanjut</span>
            </label>

            <label className="flex items-start gap-2.5 text-sm text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.includeFullBodyColumn}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, includeFullBodyColumn: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-800 focus:ring-sky-800"
              />
              <span>Sertakan kolom Isi Email Lengkap (selain kolom ringkasan otomatis)</span>
            </label>
          </div>

          {errorMessage && (
            <p className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {errorMessage}
            </p>
          )}
        </div>

        <div className="flex items-center justify-between gap-3 border-t border-slate-200 bg-slate-50 px-6 py-3.5 rounded-b-lg">
          <button
            type="button"
            onClick={handleExportCsv}
            disabled={exporting || targetEmails.length === 0}
            className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 transition-colors whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" />
            Unduh CSV
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md px-3.5 py-2 text-xs font-medium text-slate-600 hover:bg-slate-200/70 transition-colors whitespace-nowrap"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={() => void handleExportXlsx()}
              disabled={exporting || targetEmails.length === 0}
              className="inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              {exporting ? 'Menyusun Excel...' : `Unduh Excel (${targetEmails.length})`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
