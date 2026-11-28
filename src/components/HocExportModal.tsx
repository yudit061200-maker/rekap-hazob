import { Download, FileSpreadsheet, X } from 'lucide-react';
import { useState } from 'react';
import { HocExportOptions, HocRecord } from '../types/hoc';
import { sanitizeSpreadsheetCell } from '../utils/hocParser';

interface HocExportModalProps {
  open: boolean;
  allRecords: HocRecord[];
  filteredRecords: HocRecord[];
  selectedIds: Set<string>;
  onClose: () => void;
}

export function HocExportModal({
  open,
  allRecords,
  filteredRecords,
  selectedIds,
  onClose,
}: HocExportModalProps) {
  const todayStamp = new Date().toISOString().slice(0, 10);
  const [scope, setScope] = useState<'filtered' | 'selected' | 'all'>(
    selectedIds.size > 0 ? 'selected' : 'filtered'
  );
  const [options, setOptions] = useState<HocExportOptions>({
    fileName: `rekap-hoc-outlook-${todayStamp}`,
    includeSummarySheet: true,
    splitSheetBySenderCategory: true,
    includeRawBodyColumn: false,
    sortBy: 'sender_category_then_date',
  });
  const [exporting, setExporting] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  if (!open) return null;

  const targetRecords: HocRecord[] =
    scope === 'selected'
      ? allRecords.filter((r) => selectedIds.has(r.id))
      : scope === 'all'
        ? allRecords
        : filteredRecords;

  const uniqueCategoryCount = new Set(targetRecords.map((r) => r.senderCategory)).size;

  const handleExportXlsx = async () => {
    if (targetRecords.length === 0) {
      setErrorMessage('Tidak ada data HOC pada cakupan yang dipilih.');
      return;
    }

    setExporting(true);
    setErrorMessage(null);
    try {
      const res = await fetch('/api/export/excel', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ records: targetRecords, options }),
      });

      if (!res.ok) {
        const err = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(err.error || 'Gagal membuat file Excel HOC.');
      }

      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const safeName = (options.fileName.trim() || `rekap-hoc-outlook-${todayStamp}`).replace(
        /[^a-zA-Z0-9._-]/g,
        '-'
      );
      const a = document.createElement('a');
      a.href = url;
      a.download = safeName.endsWith('.xlsx') ? safeName : `${safeName}.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      onClose();
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Gagal mengunduh file Excel.');
    } finally {
      setExporting(false);
    }
  };

  const handleExportCsv = () => {
    if (targetRecords.length === 0) {
      setErrorMessage('Tidak ada data HOC pada cakupan yang dipilih.');
      return;
    }

    const riskWeight = { Tinggi: 3, Sedang: 2, Rendah: 1 };
    const sorted = [...targetRecords].sort((a, b) => {
      if (options.sortBy === 'sender_category_then_date') {
        const cmp = a.senderCategory.localeCompare(b.senderCategory, 'id');
        if (cmp !== 0) return cmp;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (options.sortBy === 'risk_desc') {
        const diff = riskWeight[b.riskLevel] - riskWeight[a.riskLevel];
        if (diff !== 0) return diff;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (options.sortBy === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });

    const esc = (v: string) => `"${sanitizeSpreadsheetCell(v).replace(/"/g, '""')}"`;

    const headers = [
      'No',
      'Tanggal Masuk',
      'Jam',
      'Kategori Pengirim / Dept',
      'Nama Pelapor',
      'Email Pelapor',
      'Lokasi Temuan',
      'Jenis Bahaya',
      'Tingkat Risiko',
      'Deskripsi Temuan Bahaya',
      'Tindakan Perbaikan',
      'PIC',
      'Status',
      'Lampiran',
    ];
    if (options.includeRawBodyColumn) headers.push('Isi Email Asli');

    const lines = [headers.map(esc).join(',')];
    sorted.forEach((r, idx) => {
      const d = new Date(r.receivedAt);
      const dateStr = Number.isNaN(d.getTime()) ? '-' : d.toISOString().slice(0, 10);
      const timeStr = Number.isNaN(d.getTime())
        ? '-'
        : `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
      const cols = [
        String(idx + 1),
        dateStr,
        timeStr,
        r.senderCategory,
        r.reporterName,
        r.reporterEmail,
        r.location,
        r.hazardType,
        r.riskLevel,
        r.hazardDescription,
        r.correctiveAction,
        r.pic,
        r.status,
        r.hasAttachments ? r.attachmentNames.join('; ') || 'Ada Lampiran' : '-',
      ];
      if (options.includeRawBodyColumn) cols.push(r.rawEmailBody);
      lines.push(cols.map(esc).join(','));
    });

    const blob = new Blob([`\uFEFF${lines.join('\r\n')}`], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const safeName = (options.fileName.trim() || `rekap-hoc-outlook-${todayStamp}`).replace(
      /[^a-zA-Z0-9._-]/g,
      '-'
    );
    const a = document.createElement('a');
    a.href = url;
    a.download = safeName.endsWith('.csv') ? safeName : `${safeName}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/35 p-4">
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="hoc-export-title"
        className="w-full max-w-lg rounded-lg border border-slate-200 bg-white shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 id="hoc-export-title" className="text-base font-semibold text-slate-900">
              Ekspor Rekap HOC ke Excel (.xlsx)
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Tabel Hazard Observation Card lengkap dengan filter otomatis dan ringkasan departemen.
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
          <div>
            <span className="block text-xs font-semibold text-slate-700">Cakupan Data HOC</span>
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
                  {filteredRecords.length} HOC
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
                  {selectedIds.size} HOC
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
                  {allRecords.length} HOC
                </p>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <label htmlFor="hoc-file-name" className="block text-xs font-semibold text-slate-700">
                Nama File Excel
              </label>
              <input
                id="hoc-file-name"
                type="text"
                value={options.fileName}
                onChange={(e) => setOptions((prev) => ({ ...prev, fileName: e.target.value }))}
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="hoc-sort-by" className="block text-xs font-semibold text-slate-700">
                Urutan Baris Tabel
              </label>
              <select
                id="hoc-sort-by"
                value={options.sortBy}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    sortBy: e.target.value as HocExportOptions['sortBy'],
                  }))
                }
                className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
              >
                <option value="sender_category_then_date">Kategori Pengirim → Tanggal Terbaru</option>
                <option value="date_desc">Tanggal Masuk (Terbaru dulu)</option>
                <option value="date_asc">Tanggal Masuk (Terlama dulu)</option>
                <option value="risk_desc">Tingkat Risiko (Tinggi dulu)</option>
              </select>
            </div>
          </div>

          <div className="space-y-2.5 border-t border-slate-200 pt-4">
            <span className="block text-xs font-semibold text-slate-700">Struktur Workbook</span>

            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.includeSummarySheet}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, includeSummarySheet: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-900"
              />
              <span>
                Sertakan sheet <strong className="font-semibold text-slate-900">Ringkasan HOC</strong>{' '}
                (total, tingkat risiko, dan status Open/Closed per kategori pengirim)
              </span>
            </label>

            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.splitSheetBySenderCategory}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    splitSheetBySenderCategory: e.target.checked,
                  }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-900"
              />
              <span>
                Buat tab sheet terpisah per kategori pengirim / departemen (
                <span className="font-mono tabular-nums">{uniqueCategoryCount}</span> tab)
              </span>
            </label>

            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={options.includeRawBodyColumn}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, includeRawBodyColumn: e.target.checked }))
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-sky-900"
              />
              <span>Sertakan kolom Isi Email Asli untuk audit</span>
            </label>
          </div>

          {errorMessage && (
            <p className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {errorMessage}
            </p>
          )}
        </div>

        <div className="flex items-center justify-between gap-3 rounded-b-lg border-t border-slate-200 bg-slate-50 px-6 py-3.5">
          <button
            type="button"
            onClick={handleExportCsv}
            disabled={exporting || targetRecords.length === 0}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" />
            Unduh CSV
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md px-3.5 py-2 text-xs font-medium text-slate-600 hover:bg-slate-200/70 whitespace-nowrap"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={() => void handleExportXlsx()}
              disabled={exporting || targetRecords.length === 0}
              className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              {exporting ? 'Menyusun Excel...' : `Unduh Excel (${targetRecords.length})`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
