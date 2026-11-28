import {
  Check,
  Copy,
  Download,
  FolderSync,
  LogOut,
  Mail,
  RefreshCw,
  Upload,
} from 'lucide-react';
import { DragEvent, useRef, useState } from 'react';
import { OutlookConfigStatus, OutlookFolder, OutlookUser } from '../types/email';
import { downloadOutlookCsvTemplate } from '../utils/emailParser';

interface OutlookConnectViewProps {
  configStatus: OutlookConfigStatus | null;
  outlookUser: OutlookUser | null;
  isSyncing: boolean;
  syncError: string | null;
  syncNotice: string | null;
  onConnectOutlook: () => void;
  onDisconnectOutlook: () => void;
  onSyncOutlook: (params: {
    folder: OutlookFolder;
    top: number;
    startDate: string;
    endDate: string;
  }) => void;
  onImportFiles: (files: FileList | File[]) => void;
}

export function OutlookConnectView({
  configStatus,
  outlookUser,
  isSyncing,
  syncError,
  syncNotice,
  onConnectOutlook,
  onDisconnectOutlook,
  onSyncOutlook,
  onImportFiles,
}: OutlookConnectViewProps) {
  const [folder, setFolder] = useState<OutlookFolder>('inbox');
  const [top, setTop] = useState<number>(100);
  const [startDate, setStartDate] = useState<string>('');
  const [endDate, setEndDate] = useState<string>('');
  const [copiedUri, setCopiedUri] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const callbackUrl =
    configStatus?.callbackUrl || `${window.location.origin}/auth/microsoft/callback`;

  const handleCopyUri = async () => {
    try {
      await navigator.clipboard.writeText(callbackUrl);
      setCopiedUri(true);
      window.setTimeout(() => setCopiedUri(false), 2000);
    } catch {
      // Clipboard API may be restricted in some contexts
    }
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      onImportFiles(e.dataTransfer.files);
    }
  };

  return (
    <div className="flex-1 overflow-y-auto p-6">
      <div className="mx-auto max-w-5xl space-y-6">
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

        <div className="grid grid-cols-1 gap-6 lg:grid-cols-2 items-stretch">
          {/* Card 1: Direct Microsoft Outlook Graph API OAuth Sync */}
          <section className="flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-6">
            <div className="space-y-4">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="text-base font-semibold text-slate-900">
                    Sinkronisasi Langsung Microsoft Outlook
                  </h2>
                  <p className="mt-1 text-xs leading-relaxed text-slate-600">
                    Tarik email langsung dari kotak masuk Microsoft 365 / Outlook.com melalui Microsoft Graph API (izin baca saja <span className="font-mono">Mail.Read</span>).
                  </p>
                </div>
                <Mail className="h-5 w-5 text-sky-900 shrink-0" />
              </div>

              {outlookUser ? (
                <div className="space-y-4 border-t border-slate-200 pt-4">
                  <div className="flex items-center justify-between gap-3">
                    <div className="min-w-0">
                      <p className="text-xs font-medium text-emerald-700">Terhubung ke Outlook</p>
                      <p className="mt-0.5 text-sm font-semibold text-slate-900 truncate">
                        {outlookUser.displayName}
                      </p>
                      <p className="text-xs font-mono text-slate-500 truncate">
                        {outlookUser.email}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={onDisconnectOutlook}
                      className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors shrink-0"
                    >
                      <LogOut className="h-3.5 w-3.5" />
                      Putuskan
                    </button>
                  </div>

                  <div className="grid grid-cols-2 gap-3 pt-1">
                    <div>
                      <label htmlFor="sync-folder" className="block text-xs font-medium text-slate-700">
                        Folder Outlook
                      </label>
                      <select
                        id="sync-folder"
                        value={folder}
                        onChange={(e) => setFolder(e.target.value as OutlookFolder)}
                        className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
                      >
                        <option value="inbox">Inbox (Kotak Masuk)</option>
                        <option value="sentitems">Terkirim (Sent Items)</option>
                        <option value="archive">Arsip (Archive)</option>
                        <option value="all">Semua Folder</option>
                      </select>
                    </div>

                    <div>
                      <label htmlFor="sync-limit" className="block text-xs font-medium text-slate-700">
                        Jumlah Maksimal
                      </label>
                      <select
                        id="sync-limit"
                        value={top}
                        onChange={(e) => setTop(Number(e.target.value))}
                        className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs font-mono tabular-nums text-slate-900 focus:border-sky-800 focus:outline-none"
                      >
                        <option value={50}>50 email terbaru</option>
                        <option value={100}>100 email terbaru</option>
                        <option value={200}>200 email terbaru</option>
                        <option value={250}>250 email terbaru</option>
                      </select>
                    </div>

                    <div>
                      <label htmlFor="sync-start" className="block text-xs font-medium text-slate-700">
                        Dari Tanggal (Opsional)
                      </label>
                      <input
                        id="sync-start"
                        type="date"
                        value={startDate}
                        onChange={(e) => setStartDate(e.target.value)}
                        className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-slate-900 focus:border-sky-800 focus:outline-none"
                      />
                    </div>

                    <div>
                      <label htmlFor="sync-end" className="block text-xs font-medium text-slate-700">
                        Sampai Tanggal (Opsional)
                      </label>
                      <input
                        id="sync-end"
                        type="date"
                        value={endDate}
                        onChange={(e) => setEndDate(e.target.value)}
                        className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-slate-900 focus:border-sky-800 focus:outline-none"
                      />
                    </div>
                  </div>
                </div>
              ) : (
                <div className="space-y-4 border-t border-slate-200 pt-4">
                  <div className="space-y-2 text-xs text-slate-600">
                    <p className="font-semibold text-slate-800">
                      Status Konfigurasi Microsoft Entra ID:
                    </p>
                    <p>
                      {configStatus?.configured
                        ? 'Kredensial aplikasi Microsoft sudah aktif. Klik tombol di bawah untuk login dan menyinkronkan kotak masuk Outlook Anda.'
                        : 'Tambahkan MICROSOFT_CLIENT_ID (dan MICROSOFT_CLIENT_SECRET jika aplikasi Web) pada menu Secrets, lalu daftarkan Redirect URI berikut di Azure Portal:'}
                    </p>
                  </div>

                  <div className="rounded-md border border-slate-200 bg-slate-50 p-3 space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-medium text-slate-500">
                        Redirect URI (Azure App Registration)
                      </span>
                      <button
                        type="button"
                        onClick={() => void handleCopyUri()}
                        className="inline-flex items-center gap-1 text-[11px] font-medium text-sky-800 hover:text-sky-950"
                      >
                        {copiedUri ? <Check className="h-3 w-3" /> : <Copy className="h-3 w-3" />}
                        {copiedUri ? 'Disalin' : 'Salin URI'}
                      </button>
                    </div>
                    <p className="break-all font-mono text-xs text-slate-800 select-all">
                      {callbackUrl}
                    </p>
                  </div>

                  <ol className="list-decimal list-inside space-y-1 text-xs text-slate-600">
                    <li>
                      Buka <span className="font-mono text-slate-800">portal.azure.com</span> → App registrations → New registration.
                    </li>
                    <li>
                      Tambahkan Redirect URI (Web) di atas dan aktifkan izin delegated <span className="font-mono text-slate-800">User.Read</span> &amp; <span className="font-mono text-slate-800">Mail.Read</span>.
                    </li>
                    <li>
                      Masukkan <span className="font-mono text-slate-800">MICROSOFT_CLIENT_ID</span> dan <span className="font-mono text-slate-800">MICROSOFT_CLIENT_SECRET</span> ke Secrets aplikasi.
                    </li>
                  </ol>
                </div>
              )}
            </div>

            <div className="mt-6 pt-4 border-t border-slate-100">
              {outlookUser ? (
                <button
                  type="button"
                  disabled={isSyncing}
                  onClick={() => onSyncOutlook({ folder, top, startDate, endDate })}
                  className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-sky-900 px-4 py-2.5 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-50 transition-colors"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isSyncing ? 'animate-spin' : ''}`} />
                  {isSyncing ? 'Menarik Email Outlook...' : 'Sinkronkan Email ke Tabel Rekap'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={onConnectOutlook}
                  disabled={!configStatus?.configured}
                  className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-sky-900 px-4 py-2.5 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-45 disabled:cursor-not-allowed transition-colors"
                >
                  <FolderSync className="h-3.5 w-3.5" />
                  {configStatus?.configured
                    ? 'Masuk dengan Microsoft Outlook'
                    : 'Lengkapi MICROSOFT_CLIENT_ID untuk OAuth Langsung'}
                </button>
              )}
            </div>
          </section>

          {/* Card 2: Instant Local Outlook File Importer (.eml / .csv / .mbox) */}
          <section className="flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-6">
            <div className="space-y-4">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="text-base font-semibold text-slate-900">
                    Impor Langsung File Outlook (.eml, .csv, .mbox)
                  </h2>
                  <p className="mt-1 text-xs leading-relaxed text-slate-600">
                    Tanpa perlu konfigurasi Azure, Anda dapat langsung memilih ratusan file <span className="font-mono">.eml</span> dari Outlook atau file <span className="font-mono">.csv</span> hasil ekspor folder Outlook. Semua diproses otomatis di browser.
                  </p>
                </div>
                <Upload className="h-5 w-5 text-emerald-700 shrink-0" />
              </div>

              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  setIsDragging(true);
                }}
                onDragLeave={() => setIsDragging(false)}
                onDrop={handleDrop}
                className={`flex flex-col items-center justify-center rounded-md border-2 border-dashed px-6 py-10 text-center transition-colors ${
                  isDragging
                    ? 'border-sky-800 bg-sky-50/60'
                    : 'border-slate-300 bg-slate-50/60 hover:border-slate-400'
                }`}
              >
                <p className="text-sm font-medium text-slate-900">
                  Seret &amp; lepaskan file email Outlook di sini
                </p>
                <p className="mt-1 text-xs text-slate-500">
                  Mendukung multi-file <span className="font-mono">.eml</span>, ekspor folder <span className="font-mono">.csv</span> Outlook, dan arsip <span className="font-mono">.mbox</span>
                </p>

                <input
                  ref={fileInputRef}
                  type="file"
                  multiple
                  accept=".eml,.csv,.mbox,.txt"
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
                  className="mt-4 inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-100 transition-colors"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Pilih File dari Komputer
                </button>
              </div>

              <div className="space-y-1.5 text-xs text-slate-600">
                <p className="font-semibold text-slate-800">Cara cepat ekspor dari Microsoft Outlook:</p>
                <ul className="list-disc list-inside space-y-1">
                  <li>
                    <strong>Outlook Desktop (CSV):</strong> File → Open &amp; Export → Import/Export → Export to a file → Comma Separated Values (CSV) → pilih Inbox.
                  </li>
                  <li>
                    <strong>Outlook Web / New Outlook (.eml):</strong> Pilih email → Unduh (.eml), lalu pilih banyak file sekaligus saat mengimpor di sini.
                  </li>
                </ul>
              </div>
            </div>

            <div className="mt-6 flex items-center justify-between gap-3 border-t border-slate-100 pt-4">
              <span className="text-xs text-slate-500">Butuh contoh struktur header CSV Outlook?</span>
              <button
                type="button"
                onClick={downloadOutlookCsvTemplate}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-sky-900 hover:text-sky-950 whitespace-nowrap"
              >
                <Download className="h-3.5 w-3.5" />
                Unduh Template CSV
              </button>
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
