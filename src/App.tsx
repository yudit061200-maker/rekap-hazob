import { FileSpreadsheet, Upload, X } from 'lucide-react';
import { DragEvent, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { HocDetailDrawer } from './components/HocDetailDrawer';
import { HocExportModal } from './components/HocExportModal';
import { HocSourcesView } from './components/HocSourcesView';
import { HocSummaryView } from './components/HocSummaryView';
import { HocSortOrder, HocTableView } from './components/HocTableView';
import {
  ActiveHocTab,
  HocRecord,
  HocStatus,
  OutlookConfigStatus,
  OutlookFolder,
  OutlookUser,
  SenderCategoryRule,
} from './types/hoc';
import {
  collectDroppedFiles,
  DEFAULT_HOC_FILTER_KEYWORDS,
  DEFAULT_SENDER_CATEGORY,
  DEFAULT_SENDER_CATEGORY_RULES,
  detectHocEmail,
  extractHocFromEmail,
  parseDirectOutlookDragPayload,
  parsePastedHocEmail,
  parseUploadedHocFiles,
} from './utils/hocParser';

interface GraphMessageItem {
  id: string;
  receivedAt: string;
  senderName: string;
  senderEmail: string;
  subject: string;
  bodyText: string;
  hasAttachments: boolean;
}

const RISK_WEIGHT = { Tinggi: 3, Sedang: 2, Rendah: 1 };

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveHocTab>('register');

  // Core HOC state
  const [records, setRecords] = useState<HocRecord[]>([]);
  const [senderRules, setSenderRules] = useState<SenderCategoryRule[]>(
    DEFAULT_SENDER_CATEGORY_RULES
  );
  const [hocKeywords, setHocKeywords] = useState<string[]>(DEFAULT_HOC_FILTER_KEYWORDS);
  const [onlyHocEmails, setOnlyHocEmails] = useState<boolean>(true);

  // Global drag-and-drop overlay state
  const [isWindowDragging, setIsWindowDragging] = useState(false);
  const [importProgress, setImportProgress] = useState<{ processed: number; total: number } | null>(
    null
  );
  const dragDepthRef = useRef(0);

  // Outlook OAuth session (held strictly in React memory)
  const [sessionToken, setSessionToken] = useState<string | null>(null);
  const [outlookUser, setOutlookUser] = useState<OutlookUser | null>(null);
  const [configStatus, setConfigStatus] = useState<OutlookConfigStatus | null>(null);
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncError, setSyncError] = useState<string | null>(null);
  const [syncNotice, setSyncNotice] = useState<string | null>(null);

  // Table filters
  const [searchQuery, setSearchQuery] = useState('');
  const [senderCategoryFilter, setSenderCategoryFilter] = useState('ALL');
  const [hazardTypeFilter, setHazardTypeFilter] = useState('ALL');
  const [riskFilter, setRiskFilter] = useState('ALL');
  const [statusFilter, setStatusFilter] = useState('ALL');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [sortOrder, setSortOrder] = useState<HocSortOrder>('sender_category_then_date');
  const [groupBySenderCategory, setGroupBySenderCategory] = useState(true);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());

  // Modals & notifications
  const [activeDetailId, setActiveDetailId] = useState<string | null>(null);
  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [toast, setToast] = useState<{ type: 'info' | 'warning' | 'error'; text: string } | null>(
    null
  );

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const showToast = useCallback(
    (text: string, type: 'info' | 'warning' | 'error' = 'info') => {
      setToast({ text, type });
      window.setTimeout(() => {
        setToast((curr) => (curr?.text === text ? null : curr));
      }, 6500);
    },
    []
  );

  const mergeIncomingRecords = useCallback((incoming: HocRecord[]) => {
    let addedCount = 0;
    setRecords((prev) => {
      const map = new Map(prev.map((r) => [r.id, r]));
      for (const item of incoming) {
        if (!map.has(item.id)) {
          map.set(item.id, item);
          addedCount += 1;
        }
      }
      return Array.from(map.values());
    });
    return addedCount;
  }, []);

  useEffect(() => {
    fetch('/api/auth/microsoft/config')
      .then((res) => (res.ok ? res.json() : null))
      .then((data: OutlookConfigStatus | null) => {
        if (data) setConfigStatus(data);
      })
      .catch(() => {});
  }, []);

  const syncOutlookHoc = useCallback(
    async (
      token: string,
      params: { folder: OutlookFolder; top: number; startDate: string; endDate: string }
    ) => {
      setIsSyncing(true);
      setSyncError(null);
      setSyncNotice(null);
      try {
        const qs = new URLSearchParams({
          folder: params.folder,
          top: String(params.top),
        });
        if (params.startDate) qs.set('startDate', params.startDate);
        if (params.endDate) qs.set('endDate', params.endDate);

        const res = await fetch(`/api/outlook/messages?${qs.toString()}`, {
          headers: { Authorization: `Bearer ${token}` },
        });
        const data = (await res.json()) as { messages?: GraphMessageItem[]; error?: string };
        if (!res.ok) {
          throw new Error(data.error || 'Gagal membaca kotak masuk Microsoft Outlook.');
        }

        const fetchedRaw = data.messages || [];
        const extracted: HocRecord[] = [];
        let skippedNonHoc = 0;

        for (const msg of fetchedRaw) {
          const detection = detectHocEmail(msg.subject, msg.bodyText, hocKeywords);
          if (onlyHocEmails && !detection.isHoc) {
            skippedNonHoc += 1;
            continue;
          }
          extracted.push(
            extractHocFromEmail({
              id: `outlook-${msg.id}`,
              receivedAt: msg.receivedAt,
              senderName: msg.senderName,
              senderEmail: msg.senderEmail,
              subject: msg.subject,
              bodyText: msg.bodyText,
              hasAttachments: msg.hasAttachments,
              attachmentNames: [],
              source: 'outlook_api',
              senderRules,
              matchedHocKeyword: detection.matchedKeyword,
            })
          );
        }

        mergeIncomingRecords(extracted);

        const summaryText =
          skippedNonHoc > 0
            ? `${extracted.length} email Hazard Observation Card dimuat (${skippedNonHoc} email non-HOC dilewati otomatis).`
            : `${extracted.length} email Hazard Observation Card dimuat dari Microsoft Outlook.`;
        setSyncNotice(summaryText);
        showToast(summaryText, 'info');
        if (extracted.length > 0) setActiveTab('register');
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Gagal sinkronisasi Outlook.';
        setSyncError(msg);
        showToast(msg, 'error');
      } finally {
        setIsSyncing(false);
      }
    },
    [hocKeywords, onlyHocEmails, senderRules, mergeIncomingRecords, showToast]
  );

  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      const origin = event.origin;
      const trusted =
        origin === window.location.origin ||
        origin.endsWith('.run.app') ||
        origin.includes('localhost');
      if (!trusted) return;

      const payload = event.data as {
        type?: string;
        sessionToken?: string;
        user?: OutlookUser;
        error?: string;
      } | null;

      if (!payload || typeof payload !== 'object') return;

      if (payload.type === 'OAUTH_AUTH_SUCCESS' && payload.sessionToken) {
        setSessionToken(payload.sessionToken);
        if (payload.user) setOutlookUser(payload.user);
        setSyncError(null);
        void syncOutlookHoc(payload.sessionToken, {
          folder: 'inbox',
          top: 150,
          startDate: '',
          endDate: '',
        });
      } else if (payload.type === 'OAUTH_AUTH_ERROR') {
        const msg = payload.error || 'Otorisasi Microsoft Outlook dibatalkan.';
        setSyncError(msg);
        showToast(msg, 'error');
      }
    };

    window.addEventListener('message', handleMessage);
    return () => window.removeEventListener('message', handleMessage);
  }, [syncOutlookHoc, showToast]);

  const handleConnectOutlook = async () => {
    setSyncError(null);
    try {
      const res = await fetch('/api/auth/microsoft/url');
      const data = (await res.json()) as { url?: string; error?: string };
      if (!res.ok || !data.url) {
        throw new Error(data.error || 'Gagal mendapatkan URL otorisasi Microsoft.');
      }
      const popup = window.open(data.url, 'outlook_hoc_oauth', 'width=600,height=720');
      if (!popup) {
        setSyncError('Popup diblokir browser. Izinkan popup lalu coba kembali.');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menghubungkan Outlook.';
      setSyncError(msg);
      showToast(msg, 'error');
    }
  };

  const handleDisconnectOutlook = async () => {
    if (sessionToken) {
      await fetch('/api/auth/microsoft/logout', {
        method: 'POST',
        headers: { Authorization: `Bearer ${sessionToken}` },
      }).catch(() => {});
    }
    setSessionToken(null);
    setOutlookUser(null);
    setSyncNotice('Koneksi akun Microsoft Outlook diputuskan.');
  };

  const handleImportFiles = useCallback(
    async (files: FileList | File[]) => {
      const fileArray = Array.from(files);
      if (fileArray.length === 0) return;

      setSyncError(null);
      setImportProgress({ processed: 0, total: fileArray.length });

      try {
        // For deliberate user file drag/select, import all dropped Outlook emails immediately without dropping typos
        const { records: parsed, errors } = await parseUploadedHocFiles(
          fileArray,
          senderRules,
          hocKeywords,
          false,
          (processed, total) => setImportProgress({ processed, total })
        );

        if (parsed.length > 0) {
          mergeIncomingRecords(parsed);
          const msg = `${parsed.length} email HOC Outlook berhasil diekstrak ke tabel.`;
          setSyncNotice(msg);
          showToast(msg, 'info');
          setActiveTab('register');
        }

        if (errors.length > 0) {
          const errMsg =
            errors.length > 1
              ? `${errors[0]} (+${errors.length - 1} file lain dilewati)`
              : errors[0];
          setSyncError(errMsg);
          showToast(errMsg, 'error');
        }
      } finally {
        setImportProgress(null);
      }
    },
    [senderRules, hocKeywords, mergeIncomingRecords, showToast]
  );

  // Unified handler for dropping Outlook emails (.msg, .eml, folders, or direct Classic Outlook drag)
  const handleDataTransferDrop = useCallback(
    async (dataTransfer: DataTransfer) => {
      const droppedFiles = await collectDroppedFiles(dataTransfer);
      if (droppedFiles.length > 0) {
        await handleImportFiles(droppedFiles);
        return;
      }

      // Fallback when dragging directly from Classic Outlook Windows straight into Chrome/Edge
      const directResult = parseDirectOutlookDragPayload(dataTransfer, senderRules, hocKeywords);
      if (directResult.records.length > 0) {
        mergeIncomingRecords(directResult.records);
        setActiveTab('register');
        if (directResult.isHeaderOnlyDrag) {
          const notice = `${directResult.records.length} email ditangkap dari seret langsung Classic Outlook (hanya judul & pengirim). Untuk mengekstrak isi deskripsi bahaya & tindakan perbaikan secara penuh, seret email ke folder Desktop dulu lalu jatuhkan file .msg-nya ke sini.`;
          setSyncNotice(notice);
          showToast(notice, 'warning');
        } else {
          const notice = `${directResult.records.length} email HOC berhasil diekstrak dari teks yang diseret.`;
          setSyncNotice(notice);
          showToast(notice, 'info');
        }
        return;
      }

      showToast(
        'Tidak ada file email Outlook (.msg / .eml) yang terbaca dari tarikan tersebut. Jika menggunakan Classic Outlook Windows, seret email ke folder Desktop dulu lalu jatuhkan file .msg ke layar ini.',
        'warning'
      );
    },
    [handleImportFiles, senderRules, hocKeywords, mergeIncomingRecords, showToast]
  );

  // Global window-level drag & drop handlers
  const handleRootDragEnter = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    dragDepthRef.current += 1;
    setIsWindowDragging(true);
  };

  const handleRootDragOver = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'copy';
  };

  const handleRootDragLeave = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    dragDepthRef.current = Math.max(0, dragDepthRef.current - 1);
    if (dragDepthRef.current === 0) {
      setIsWindowDragging(false);
    }
  };

  const handleRootDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    dragDepthRef.current = 0;
    setIsWindowDragging(false);
    void handleDataTransferDrop(e.dataTransfer);
  };

  const handleParsePastedText = (rawText: string) => {
    const parsed = parsePastedHocEmail(rawText, senderRules, hocKeywords);
    if (parsed.length === 0) return;
    mergeIncomingRecords(parsed);
    const msg = `${parsed.length} email HOC berhasil diekstrak dari teks yang ditempel.`;
    setSyncNotice(msg);
    showToast(msg, 'info');
    setActiveTab('register');
  };

  const senderCategories = useMemo(() => {
    const set = new Set<string>();
    for (const r of senderRules) set.add(r.category);
    for (const rec of records) set.add(rec.senderCategory);
    set.add(DEFAULT_SENDER_CATEGORY);
    return Array.from(set);
  }, [senderRules, records]);

  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const fromTs = dateFrom ? new Date(`${dateFrom}T00:00:00`).getTime() : null;
    const toTs = dateTo ? new Date(`${dateTo}T23:59:59.999`).getTime() : null;

    const filtered = records.filter((rec) => {
      if (senderCategoryFilter !== 'ALL' && rec.senderCategory !== senderCategoryFilter) {
        return false;
      }
      if (hazardTypeFilter !== 'ALL' && rec.hazardType !== hazardTypeFilter) return false;
      if (riskFilter !== 'ALL' && rec.riskLevel !== riskFilter) return false;
      if (statusFilter !== 'ALL' && rec.status !== statusFilter) return false;

      const ts = new Date(rec.receivedAt).getTime();
      if (fromTs !== null && !Number.isNaN(ts) && ts < fromTs) return false;
      if (toTs !== null && !Number.isNaN(ts) && ts > toTs) return false;

      if (q) {
        const hay =
          `${rec.reporterName} ${rec.reporterEmail} ${rec.senderCategory} ${rec.location} ${rec.hazardType} ${rec.hazardDescription} ${rec.correctiveAction} ${rec.pic} ${rec.subject}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    return filtered.sort((a, b) => {
      if (sortOrder === 'sender_category_then_date') {
        const cmp = a.senderCategory.localeCompare(b.senderCategory, 'id');
        if (cmp !== 0) return cmp;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortOrder === 'risk_desc') {
        const diff = RISK_WEIGHT[b.riskLevel] - RISK_WEIGHT[a.riskLevel];
        if (diff !== 0) return diff;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortOrder === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });
  }, [
    records,
    searchQuery,
    senderCategoryFilter,
    hazardTypeFilter,
    riskFilter,
    statusFilter,
    dateFrom,
    dateTo,
    sortOrder,
  ]);

  const handleUpdateRecord = (id: string, patch: Partial<HocRecord>) => {
    setRecords((prev) => prev.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  };

  const handleResetFilters = () => {
    setSearchQuery('');
    setSenderCategoryFilter('ALL');
    setHazardTypeFilter('ALL');
    setRiskFilter('ALL');
    setStatusFilter('ALL');
    setDateFrom('');
    setDateTo('');
  };

  const handleToggleSelectRow = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handleToggleSelectAllVisible = () => {
    const allSelected =
      filteredRecords.length > 0 && filteredRecords.every((r) => selectedIds.has(r.id));
    if (allSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const r of filteredRecords) next.delete(r.id);
        return next;
      });
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const r of filteredRecords) next.add(r.id);
        return next;
      });
    }
  };

  const handleBulkUpdateStatus = (status: HocStatus) => {
    setRecords((prev) => prev.map((r) => (selectedIds.has(r.id) ? { ...r, status } : r)));
    showToast(`Status ${selectedIds.size} HOC diperbarui menjadi ${status}.`, 'info');
    setSelectedIds(new Set());
  };

  const handleBulkUpdateSenderCategory = (senderCategory: string) => {
    setRecords((prev) =>
      prev.map((r) => (selectedIds.has(r.id) ? { ...r, senderCategory } : r))
    );
    showToast(`Kategori pengirim diperbarui untuk ${selectedIds.size} HOC.`, 'info');
    setSelectedIds(new Set());
  };

  const handleBulkDeleteSelected = () => {
    const count = selectedIds.size;
    setRecords((prev) => prev.filter((r) => !selectedIds.has(r.id)));
    setSelectedIds(new Set());
    showToast(`${count} HOC dihapus dari tabel rekap.`, 'info');
  };

  const activeDetailRecord = useMemo(
    () => records.find((r) => r.id === activeDetailId) || null,
    [records, activeDetailId]
  );

  return (
    <div
      onDragEnter={handleRootDragEnter}
      onDragOver={handleRootDragOver}
      onDragLeave={handleRootDragLeave}
      onDrop={handleRootDrop}
      className="relative flex h-screen w-full flex-col overflow-hidden bg-slate-50 text-slate-900"
    >
      {/* Full-window drag-and-drop overlay when dragging emails from Outlook */}
      {isWindowDragging && (
        <div className="pointer-events-none fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-6 backdrop-blur-[2px]">
          <div className="w-full max-w-xl rounded-xl border-2 border-dashed border-sky-700 bg-white px-8 py-12 text-center shadow-2xl">
            <div className="mx-auto flex h-14 w-14 items-center justify-center rounded-xl bg-sky-50 text-sky-900">
              <Upload className="h-7 w-7" />
            </div>
            <p className="mt-4 text-lg font-bold text-slate-900">
              Lepaskan Email Outlook di Sini
            </p>
            <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
              Mendukung seret banyak email sekaligus (<span className="font-mono">.msg</span>,{' '}
              <span className="font-mono">.eml</span>, <span className="font-mono">.csv</span>,{' '}
              <span className="font-mono">.mbox</span>) atau satu folder berisi email HOC dari Microsoft Outlook.
            </p>
          </div>
        </div>
      )}

      <input
        ref={fileInputRef}
        type="file"
        multiple
        accept=".msg,.eml,.csv,.mbox,.txt"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            void handleImportFiles(e.target.files);
            e.target.value = '';
          }
        }}
        className="hidden"
      />

      {/* Clean 3-Zone Top Bar */}
      <header className="flex h-14 shrink-0 items-center justify-between gap-8 border-b border-slate-200 bg-white px-6">
        <button
          type="button"
          onClick={() => setActiveTab('register')}
          className="flex items-center gap-2.5 text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
        >
          <svg viewBox="0 0 24 24" className="h-6 w-6 shrink-0" aria-hidden="true">
            <path d="M12 2L22 20H2L12 2Z" fill="#B45309" />
            <rect x="11" y="8.5" width="2" height="5.5" rx="0.5" fill="#FFFFFF" />
            <rect x="11" y="15.5" width="2" height="2" rx="0.5" fill="#FFFFFF" />
          </svg>
          <span>Rekap HOC Outlook</span>
        </button>

        <nav className="flex items-center gap-6 text-xs font-medium" aria-label="Navigasi utama">
          <button
            type="button"
            onClick={() => setActiveTab('register')}
            className={`py-4 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'register'
                ? 'border-sky-900 font-semibold text-slate-900'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Tabel Rekap HOC
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('summary')}
            className={`py-4 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'summary'
                ? 'border-sky-900 font-semibold text-slate-900'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Ringkasan Risiko
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('sources')}
            className={`py-4 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'sources'
                ? 'border-sky-900 font-semibold text-slate-900'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Sumber Email Outlook
          </button>
        </nav>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="hidden sm:inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Upload className="h-3.5 w-3.5" />
            Impor .msg / .eml
          </button>
          <button
            type="button"
            onClick={() => setExportModalOpen(true)}
            disabled={records.length === 0}
            className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-45 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" />
            Ekspor Excel (.xlsx)
          </button>
        </div>
      </header>

      {/* Live batch import progress bar */}
      {importProgress && (
        <div className="flex items-center justify-between gap-4 border-b border-sky-200 bg-sky-50 px-6 py-2 text-xs font-medium text-sky-950">
          <span className="font-mono tabular-nums">
            Mengekstrak email Outlook: {importProgress.processed} / {importProgress.total} file...
          </span>
          <div className="h-1.5 w-48 overflow-hidden rounded-full bg-sky-200">
            <div
              className="h-full bg-sky-800 transition-all duration-150"
              style={{
                width: `${Math.round((importProgress.processed / Math.max(importProgress.total, 1)) * 100)}%`,
              }}
            />
          </div>
        </div>
      )}

      {/* Inline status notice */}
      {toast && (
        <div
          role="status"
          className={`flex items-center justify-between gap-4 border-b px-6 py-2 text-xs font-medium ${
            toast.type === 'error'
              ? 'border-red-200 bg-red-50 text-red-800'
              : toast.type === 'warning'
                ? 'border-amber-200 bg-amber-50 text-amber-900'
                : 'border-emerald-200 bg-emerald-50 text-emerald-800'
          }`}
        >
          <span>{toast.text}</span>
          <button
            type="button"
            onClick={() => setToast(null)}
            className="text-current opacity-70 hover:opacity-100 shrink-0"
            aria-label="Tutup pemberitahuan"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Active View */}
      {activeTab === 'register' && (
        <HocTableView
          records={filteredRecords}
          totalCount={records.length}
          senderRules={senderRules}
          senderCategories={senderCategories}
          searchQuery={searchQuery}
          senderCategoryFilter={senderCategoryFilter}
          hazardTypeFilter={hazardTypeFilter}
          riskFilter={riskFilter}
          statusFilter={statusFilter}
          dateFrom={dateFrom}
          dateTo={dateTo}
          sortOrder={sortOrder}
          groupBySenderCategory={groupBySenderCategory}
          isLoading={isSyncing}
          selectedIds={selectedIds}
          onSearchChange={setSearchQuery}
          onSenderCategoryFilterChange={setSenderCategoryFilter}
          onHazardTypeFilterChange={setHazardTypeFilter}
          onRiskFilterChange={setRiskFilter}
          onStatusFilterChange={setStatusFilter}
          onDateFromChange={setDateFrom}
          onDateToChange={setDateTo}
          onSortOrderChange={setSortOrder}
          onGroupBySenderCategoryChange={setGroupBySenderCategory}
          onResetFilters={handleResetFilters}
          onToggleSelectRow={handleToggleSelectRow}
          onToggleSelectAllVisible={handleToggleSelectAllVisible}
          onBulkUpdateStatus={handleBulkUpdateStatus}
          onBulkUpdateSenderCategory={handleBulkUpdateSenderCategory}
          onBulkDeleteSelected={handleBulkDeleteSelected}
          onUpdateRecord={handleUpdateRecord}
          onOpenDetail={(rec) => setActiveDetailId(rec.id)}
          onOpenExportModal={() => setExportModalOpen(true)}
          onTriggerFileImport={() => fileInputRef.current?.click()}
          onOpenSourcesTab={() => setActiveTab('sources')}
        />
      )}

      {activeTab === 'summary' && (
        <HocSummaryView
          records={records}
          senderRules={senderRules}
          onFilterBySenderCategory={(cat) => {
            setSenderCategoryFilter(cat);
            setActiveTab('register');
          }}
          onOpenSources={() => setActiveTab('sources')}
        />
      )}

      {activeTab === 'sources' && (
        <HocSourcesView
          configStatus={configStatus}
          outlookUser={outlookUser}
          isSyncing={isSyncing}
          syncError={syncError}
          syncNotice={syncNotice}
          onlyHocEmails={onlyHocEmails}
          hocKeywords={hocKeywords}
          senderRules={senderRules}
          onToggleOnlyHocEmails={setOnlyHocEmails}
          onUpdateHocKeywords={(kws) => {
            setHocKeywords(kws);
            showToast('Kata kunci deteksi email HOC disimpan.', 'info');
          }}
          onAddSenderRule={(rule) => {
            setSenderRules((prev) => [{ ...rule, id: `dept-${Date.now()}` }, ...prev]);
            showToast(`Kategori pengirim "${rule.category}" ditambahkan.`, 'info');
          }}
          onDeleteSenderRule={(id) => {
            setSenderRules((prev) => prev.filter((r) => r.id !== id));
          }}
          onConnectOutlook={() => void handleConnectOutlook()}
          onDisconnectOutlook={() => void handleDisconnectOutlook()}
          onSyncOutlook={(params) => {
            if (sessionToken) void syncOutlookHoc(sessionToken, params);
          }}
          onImportFiles={(files) => void handleImportFiles(files)}
          onDropDataTransfer={(dt) => void handleDataTransferDrop(dt)}
          onParsePastedText={handleParsePastedText}
        />
      )}

      {/* Subtle persistent drop-ready footer when table has data */}
      {activeTab === 'register' && records.length > 0 && (
        <div className="flex shrink-0 items-center justify-between gap-4 border-t border-slate-200 bg-slate-50 px-6 py-2 text-xs text-slate-600">
          <span>
            Seret beberapa email (<span className="font-mono">.msg</span> /{' '}
            <span className="font-mono">.eml</span>) atau folder langsung dari Outlook ke mana saja di layar ini untuk menambah baris HOC.
          </span>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="font-semibold text-sky-900 hover:text-sky-950 whitespace-nowrap"
          >
            + Tambah Email (.msg / .eml)
          </button>
        </div>
      )}

      <HocDetailDrawer
        record={activeDetailRecord}
        senderCategories={senderCategories}
        onClose={() => setActiveDetailId(null)}
        onUpdateRecord={handleUpdateRecord}
      />

      <HocExportModal
        open={exportModalOpen}
        allRecords={records}
        filteredRecords={filteredRecords}
        selectedIds={selectedIds}
        onClose={() => setExportModalOpen(false)}
      />
    </div>
  );
}
