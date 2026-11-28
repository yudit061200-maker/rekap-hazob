import {
  Check,
  ClipboardPaste,
  Copy,
  Download,
  FolderSync,
  LogOut,
  Plus,
  RefreshCw,
  Trash2,
  Upload,
} from 'lucide-react';
import { DragEvent, FormEvent, useRef, useState } from 'react';
import {
  OutlookConfigStatus,
  OutlookFolder,
  OutlookUser,
  SenderCategoryRule,
} from '../types/hoc';
import { downloadHocCsvTemplate } from '../utils/hocParser';

interface HocSourcesViewProps {
  configStatus: OutlookConfigStatus | null;
  outlookUser: OutlookUser | null;
  isSyncing: boolean;
  syncError: string | null;
  syncNotice: string | null;
  onlyHocEmails: boolean;
  hocKeywords: string[];
  senderRules: SenderCategoryRule[];
  onToggleOnlyHocEmails: (val: boolean) => void;
  onUpdateHocKeywords: (keywords: string[]) => void;
  onAddSenderRule: (rule: Omit<SenderCategoryRule, 'id'>) => void;
  onDeleteSenderRule: (id: string) => void;
  onConnectOutlook: () => void;
  onDisconnectOutlook: () => void;
  onSyncOutlook: (params: {
    folder: OutlookFolder;
    top: number;
    startDate: string;
    endDate: string;
  }) => void;
  onImportFiles: (files: FileList | File[]) => void;
  onDropDataTransfer: (dataTransfer: DataTransfer) => void;
  onParsePastedText: (rawText: string) => void;
}

export function HocSourcesView({
  configStatus,
  outlookUser,
  isSyncing,
  syncError,
  syncNotice,
  onlyHocEmails,
  hocKeywords,
  senderRules,
  onToggleOnlyHocEmails,
  onUpdateHocKeywords,
  onAddSenderRule,
  onDeleteSenderRule,
  onConnectOutlook,
  onDisconnectOutlook,
  onSyncOutlook,
  onImportFiles,
  onDropDataTransfer,
  onParsePastedText,
}: HocSourcesViewProps) {
  const [folder, setFolder] = useState<OutlookFolder>('inbox');
  const [top, setTop] = useState<number>(150);
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [copiedUri, setCopiedUri] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [pastedText, setPastedText] = useState('');
  const [keywordsInput, setKeywordsInput] = useState(hocKeywords.join(', '));

  // New department / sender category rule inputs
  const [newDeptName, setNewDeptName] = useState('');
  const [newDeptDomains, setNewDeptDomains] = useState('');
  const [newDeptKeywords, setNewDeptKeywords] = useState('');

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const callbackUrl =
    configStatus?.callbackUrl || `${window.location.origin}/auth/microsoft/callback`;

  const handleCopyUri = async () => {
    try {
      await navigator.clipboard.writeText(callbackUrl);
      setCopiedUri(true);
      window.setTimeout(() => setCopiedUri(false), 2000);
    } catch {
      // Clipboard may be unavailable
    }
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    onDropDataTransfer(e.dataTransfer);
  };

  const handlePasteSubmit = (e: FormEvent) => {
    e.preventDefault();
    if (!pastedText.trim()) return;
    onParsePastedText(pastedText);
    setPastedText('');
  };

  const handleAddRule = (e: FormEvent) => {
    e.preventDefault();
    if (!newDeptName.trim()) return;
    const splitCsv = (s: string) =>
      s
        .split(',')
        .map((v) => v.trim())
        .filter(Boolean);
    onAddSenderRule({
      category: newDeptName.trim(),
      domains: splitCsv(newDeptDomains),
      keywords: splitCsv(newDeptKeywords),
      accentHex: '#0F4C81',
    });
    setNewDeptName('');
    setNewDeptDomains('');
    setNewDeptKeywords('');
  };

  return (
    <div className="flex-1 overflow-y-auto p-6">
      <div className="mx-auto max-w-[1380px] space-y-6">
        {syncError && (
          <div className="rounded-md border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800">
            {syncError}
          </div>
        )}
        {syncNotice && (
          <div className="rounded-md border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-800">
            {syncNotice}
          </div>
        )}

        {/* Top 2-column row: Live Outlook Sync + File Import */}
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-2 items-stretch">
          {/* Microsoft Outlook Graph API Sync */}
          <section className="flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-6">
            <div className="space-y-4">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  1. Tarik Otomatis dari Microsoft Outlook
                </h2>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Hubungkan akun Outlook untuk mengambil email Hazard Observation Card secara otomatis dan melewati email lain di kotak masuk.
                </p>
              </div>

              {outlookUser ? (
                <div className="space-y-4 border-t border-slate-200 pt-4">
                  <div className="flex items-center justify-between gap-3">
                    <div className="min-w-0">
                      <p className="text-xs font-semibold text-emerald-700">Outlook Terhubung</p>
                      <p className="text-sm font-semibold text-slate-900 truncate">
                        {outlookUser.displayName}
                      </p>
                      <p className="font-mono text-xs text-slate-500 truncate">
                        {outlookUser.email}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={onDisconnectOutlook}
                      className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 shrink-0"
                    >
                      <LogOut className="h-3.5 w-3.5" />
                      Putuskan
                    </button>
                  </div>

                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label htmlFor="hoc-sync-folder" className="block text-xs font-medium text-slate-700">
                        Folder Outlook
                      </label>
                      <select
                        id="hoc-sync-folder"
                        value={folder}
                        onChange={(e) => setFolder(e.target.value as OutlookFolder)}
                        className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900"
                      >
                        <option value="inbox">Inbox (Kotak Masuk)</option>
                        <option value="archive">Arsip</option>
                        <option value="sentitems">Terkirim</option>
                        <option value="all">Semua Folder</option>
                      </select>
                    </div>

                    <div>
                      <label htmlFor="hoc-sync-top" className="block text-xs font-medium text-slate-700">
                        Scan Email Terbaru
                      </label>
                      <select
                        id="hoc-sync-top"
                        value={top}
                        onChange={(e) => setTop(Number(e.target.value))}
                        className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 font-mono text-xs tabular-nums text-slate-900"
                      >
                        <option value={50}>50 email terakhir</option>
                        <option value={100}>100 email terakhir</option>
                        <option value={150}>150 email terakhir</option>
                        <option value={250}>250 email terakhir</option>
                      </select>
                    </div>

                    <div>
                      <label htmlFor="hoc-sync-from" className="block text-xs font-medium text-slate-700">
                        Dari Tanggal
                      </label>
                      <input
                        id="hoc-sync-from"
                        type="date"
                        value={startDate}
                        onChange={(e) => setStartDate(e.target.value)}
                        className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 font-mono text-xs text-slate-900"
                      />
                    </div>

                    <div>
                      <label htmlFor="hoc-sync-to" className="block text-xs font-medium text-slate-700">
                        Sampai Tanggal
                      </label>
                      <input
                        id="hoc-sync-to"
                        type="date"
                        value={endDate}
                        onChange={(e) => setEndDate(e.target.value)}
                        className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 font-mono text-xs text-slate-900"
                      />
                    </div>
                  </div>
                </div>
              ) : (
                <div className="space-y-3 border-t border-slate-200 pt-4">
                  <p className="text-xs text-slate-600">
                    {configStatus?.configured
                      ? 'Kredensial Microsoft Entra ID aktif. Klik tombol di bawah untuk login Outlook dan menyaring email HOC secara otomatis.'
                      : 'Untuk sinkronisasi langsung, daftarkan Redirect URI ini di Azure Portal (App registrations) dan isi MICROSOFT_CLIENT_ID di Secrets:'}
                  </p>
                  <div className="rounded-md border border-slate-200 bg-slate-50 p-3 space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-medium text-slate-500">Redirect URI</span>
                      <button
                        type="button"
                        onClick={() => void handleCopyUri()}
                        className="inline-flex items-center gap-1 text-[11px] font-semibold text-sky-900 hover:text-sky-950"
                      >
                        {copiedUri ? <Check className="h-3 w-3" /> : <Copy className="h-3 w-3" />}
                        {copiedUri ? 'Disalin' : 'Salin'}
                      </button>
                    </div>
                    <p className="break-all font-mono text-xs text-slate-800 select-all">
                      {callbackUrl}
                    </p>
                  </div>
                </div>
              )}
            </div>

            <div className="mt-5 border-t border-slate-100 pt-4">
              {outlookUser ? (
                <button
                  type="button"
                  disabled={isSyncing}
                  onClick={() => onSyncOutlook({ folder, top, startDate, endDate })}
                  className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-sky-900 px-4 py-2.5 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-50"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isSyncing ? 'animate-spin' : ''}`} />
                  {isSyncing ? 'Memindai Email HOC...' : 'Sinkronkan Email HOC Sekarang'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={onConnectOutlook}
                  disabled={!configStatus?.configured}
                  className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-sky-900 px-4 py-2.5 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  <FolderSync className="h-3.5 w-3.5" />
                  {configStatus?.configured
                    ? 'Masuk dengan Microsoft Outlook'
                    : 'Set MICROSOFT_CLIENT_ID untuk Sync Otomatis'}
                </button>
              )}
            </div>
          </section>

          {/* Local Outlook File Import */}
          <section className="flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-6">
            <div className="space-y-4">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  2. Seret / Impor Email Outlook (.msg, .eml, .csv)
                </h2>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Seret langsung banyak email dari Microsoft Outlook (<span className="font-mono">.msg</span> /{' '}
                  <span className="font-mono">.eml</span>), satu folder penuh, atau file{' '}
                  <span className="font-mono">.csv</span> ekspor Outlook. Semua kolom HOC (Lokasi, Jenis Bahaya, Risiko, Tindakan) diekstrak otomatis.
                </p>
              </div>

              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  setIsDragging(true);
                }}
                onDragLeave={() => setIsDragging(false)}
                onDrop={handleDrop}
                className={`flex flex-col items-center justify-center rounded-md border-2 border-dashed px-6 py-9 text-center transition-colors ${
                  isDragging
                    ? 'border-sky-800 bg-sky-50/60'
                    : 'border-slate-300 bg-slate-50/60 hover:border-slate-400'
                }`}
              >
                <p className="text-sm font-medium text-slate-900">
                  Seret beberapa email HOC langsung dari Outlook ke sini
                </p>
                <p className="mt-1 text-xs text-slate-500">
                  Format: <span className="font-mono">.msg</span> (Classic Outlook),{' '}
                  <span className="font-mono">.eml</span> (New Outlook), folder email,{' '}
                  <span className="font-mono">.csv</span>, atau <span className="font-mono">.mbox</span>
                </p>
                <input
                  ref={fileInputRef}
                  type="file"
                  multiple
                  accept=".msg,.eml,.csv,.mbox,.txt"
                  onChange={(e) => {
                    if (e.target.files && e.target.files.length > 0) {
                      onImportFiles(e.target.files);
                      e.target.value = '';
                    }
                  }}
                  className="hidden"
                />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="mt-4 inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-800"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Pilih File Email HOC (.msg / .eml)
                </button>
              </div>
            </div>

            <div className="mt-5 flex items-center justify-between gap-3 border-t border-slate-100 pt-4">
              <span className="text-xs text-slate-500">Format header CSV standar HOC Outlook:</span>
              <button
                type="button"
                onClick={downloadHocCsvTemplate}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-sky-900 hover:text-sky-950 whitespace-nowrap"
              >
                <Download className="h-3.5 w-3.5" />
                Unduh Template CSV HOC
              </button>
            </div>
          </section>
        </div>

        {/* Bottom 2-column row: Quick Paste HOC Email + Filter & Department Rules */}
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
          {/* Quick Paste Email HOC */}
          <form
            onSubmit={handlePasteSubmit}
            className="flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-6 space-y-4"
          >
            <div className="space-y-3">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  3. Tempel Teks Email HOC Langsung
                </h2>
                <p className="mt-1 text-xs text-slate-600">
                  Salin isi email Hazard Observation Card dari Outlook lalu tempel di bawah (pisahkan beberapa email dengan garis <span className="font-mono">---</span>).
                </p>
              </div>

              <textarea
                rows={8}
                value={pastedText}
                onChange={(e) => setPastedText(e.target.value)}
                placeholder={`Contoh isi email HOC dari Outlook:\nFrom: Budi Santoso <budi@perusahaan.co.id>\nSubject: Hazard Observation Card - Workshop B\nDepartemen: Maintenance\nLokasi: Workshop B Jalur Forklift\nJenis Bahaya: Kondisi Tidak Aman (KTA)\nTingkat Risiko: Tinggi\nDeskripsi Bahaya: Kabel power mesin las terkelupas di area basah.\nTindakan Perbaikan: Memasang barikade dan mematikan MCB panel.\nPIC: Tim Elektrik`}
                className="w-full rounded-md border border-slate-300 bg-white p-3 font-mono text-xs leading-relaxed text-slate-900 placeholder:font-sans placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div className="flex justify-end">
              <button
                type="submit"
                disabled={!pastedText.trim()}
                className="inline-flex items-center gap-1.5 rounded-md bg-sky-900 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-45"
              >
                <ClipboardPaste className="h-3.5 w-3.5" />
                Ekstrak ke Tabel HOC
              </button>
            </div>
          </form>

          {/* HOC Filter Keywords & Sender Department Mapping */}
          <section className="rounded-lg border border-slate-200 bg-white p-6 space-y-5">
            <div className="space-y-3">
              <h2 className="text-base font-semibold text-slate-900">
                Filter Otomatis &amp; Kategori Pengirim
              </h2>

              <label className="flex items-center gap-2.5 text-xs font-medium text-slate-800 cursor-pointer">
                <input
                  type="checkbox"
                  checked={onlyHocEmails}
                  onChange={(e) => onToggleOnlyHocEmails(e.target.checked)}
                  className="h-4 w-4 rounded border-slate-300 text-sky-900"
                />
                Hanya ambil email yang terdeteksi sebagai Hazard Observation Card (lewati email biasa)
              </label>

              <div>
                <label htmlFor="hoc-keywords" className="block text-xs font-medium text-slate-600">
                  Kata Kunci Deteksi Email HOC (pisahkan koma)
                </label>
                <div className="mt-1.5 flex gap-2">
                  <input
                    id="hoc-keywords"
                    type="text"
                    value={keywordsInput}
                    onChange={(e) => setKeywordsInput(e.target.value)}
                    className="flex-1 rounded-md border border-slate-300 px-3 py-1.5 font-mono text-xs text-slate-800 focus:border-sky-800 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateHocKeywords(
                        keywordsInput
                          .split(',')
                          .map((s) => s.trim())
                          .filter(Boolean)
                      )
                    }
                    className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                  >
                    Simpan
                  </button>
                </div>
              </div>
            </div>

            <div className="border-t border-slate-200 pt-4 space-y-3">
              <p className="text-xs font-semibold text-slate-800">
                Pemetaan Kategori Pengirim / Departemen ({senderRules.length})
              </p>

              <form onSubmit={handleAddRule} className="grid grid-cols-1 gap-2 sm:grid-cols-3">
                <input
                  type="text"
                  required
                  value={newDeptName}
                  onChange={(e) => setNewDeptName(e.target.value)}
                  placeholder="Nama Dept / Kontraktor"
                  className="rounded-md border border-slate-300 px-2.5 py-1.5 text-xs text-slate-900"
                />
                <input
                  type="text"
                  value={newDeptDomains}
                  onChange={(e) => setNewDeptDomains(e.target.value)}
                  placeholder="Domain (opsional)"
                  className="rounded-md border border-slate-300 px-2.5 py-1.5 font-mono text-xs text-slate-900"
                />
                <div className="flex gap-1.5">
                  <input
                    type="text"
                    value={newDeptKeywords}
                    onChange={(e) => setNewDeptKeywords(e.target.value)}
                    placeholder="Kata kunci"
                    className="min-w-0 flex-1 rounded-md border border-slate-300 px-2.5 py-1.5 text-xs text-slate-900"
                  />
                  <button
                    type="submit"
                    className="inline-flex items-center justify-center rounded-md bg-sky-900 px-2.5 py-1.5 text-white hover:bg-sky-950"
                    aria-label="Tambah kategori pengirim"
                  >
                    <Plus className="h-3.5 w-3.5" />
                  </button>
                </div>
              </form>

              <div className="max-h-40 overflow-y-auto divide-y divide-slate-100 rounded-md border border-slate-200">
                {senderRules.map((rule) => (
                  <div
                    key={rule.id}
                    className="flex items-center justify-between gap-3 px-3 py-2 text-xs"
                  >
                    <div className="min-w-0">
                      <span className="font-medium text-slate-900">{rule.category}</span>
                      <span className="ml-2 text-[11px] text-slate-500 truncate">
                        {[...rule.domains.map((d) => `@${d}`), ...rule.keywords.slice(0, 4)].join(
                          ', '
                        )}
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() => onDeleteSenderRule(rule.id)}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-700"
                      aria-label={`Hapus ${rule.category}`}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
