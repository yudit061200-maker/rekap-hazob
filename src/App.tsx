import {
  BarChart3,
  FileSpreadsheet,
  FolderSync,
  LogOut,
  Menu,
  SlidersHorizontal,
  Table2,
  Upload,
  X,
} from 'lucide-react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CategoryRulesView } from './components/CategoryRulesView';
import { CategorySummaryView } from './components/CategorySummaryView';
import { EmailDetailDrawer } from './components/EmailDetailDrawer';
import { EmailRecapTable, TableSortOrder } from './components/EmailRecapTable';
import { ExportExcelModal } from './components/ExportExcelModal';
import { OutlookConnectView } from './components/OutlookConnectView';
import {
  ActiveNavSection,
  CategoryRule,
  EmailRecord,
  OutlookConfigStatus,
  OutlookFolder,
  OutlookUser,
} from './types/email';
import {
  buildAutoSummary,
  categorizeEmail,
  DEFAULT_CATEGORY_NAME,
  DEFAULT_CATEGORY_RULES,
  extractDomain,
  reapplyCategorization,
} from './utils/categorizer';
import { parseUploadedEmailFiles } from './utils/emailParser';

interface GraphMessageResponseItem {
  id: string;
  receivedAt: string;
  senderName: string;
  senderEmail: string;
  recipients: string;
  subject: string;
  bodyPreview: string;
  bodyText: string;
  hasAttachments: boolean;
  isRead: boolean;
  importance: 'high' | 'normal' | 'low';
  folder: string;
}

const SECTION_LABELS: Record<ActiveNavSection, string> = {
  table: 'Tabel Rekap Email',
  summary: 'Ringkasan Kategori',
  rules: 'Aturan Kategorisasi',
  outlook: 'Koneksi Outlook & Impor',
};

export default function App() {
  const [activeSection, setActiveSection] = useState<ActiveNavSection>('table');
  const [mobileSidebarOpen, setMobileSidebarOpen] = useState(false);

  // Core state: emails & sender categorization rules
  const [emails, setEmails] = useState<EmailRecord[]>([]);
  const [rules, setRules] = useState<CategoryRule[]>(DEFAULT_CATEGORY_RULES);

  // Outlook OAuth session (held strictly in React memory — never in localStorage)
  const [sessionToken, setSessionToken] = useState<string | null>(null);
  const [outlookUser, setOutlookUser] = useState<OutlookUser | null>(null);
  const [configStatus, setConfigStatus] = useState<OutlookConfigStatus | null>(null);
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncError, setSyncError] = useState<string | null>(null);
  const [syncNotice, setSyncNotice] = useState<string | null>(null);

  // Table filter & view controls
  const [selectedCategoryFilter, setSelectedCategoryFilter] = useState<string>('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [onlyUnread, setOnlyUnread] = useState(false);
  const [onlyWithAttachments, setOnlyWithAttachments] = useState(false);
  const [sortOrder, setSortOrder] = useState<TableSortOrder>('category_then_date');
  const [groupByCategory, setGroupByCategory] = useState(true);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());

  // Modals & drawers
  const [activeDetailEmailId, setActiveDetailEmailId] = useState<string | null>(null);
  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [toastMessage, setToastMessage] = useState<{ type: 'info' | 'error'; text: string } | null>(
    null
  );

  const globalFileInputRef = useRef<HTMLInputElement | null>(null);

  const showToast = useCallback((text: string, type: 'info' | 'error' = 'info') => {
    setToastMessage({ text, type });
    window.setTimeout(() => {
      setToastMessage((curr) => (curr?.text === text ? null : curr));
    }, 4500);
  }, []);

  // Load Microsoft OAuth configuration status on mount
  useEffect(() => {
    fetch('/api/auth/microsoft/config')
      .then((res) => (res.ok ? res.json() : null))
      .then((data: OutlookConfigStatus | null) => {
        if (data) setConfigStatus(data);
      })
      .catch(() => {
        // Ignore network errors on initial check
      });
  }, []);

  // Sync messages from Microsoft Graph API
  const syncOutlookMessages = useCallback(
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
        const data = (await res.json()) as {
          messages?: GraphMessageResponseItem[];
          error?: string;
        };
        if (!res.ok) {
          throw new Error(data.error || 'Gagal menarik email dari Microsoft Outlook.');
        }

        const fetched = (data.messages || []).map((msg): EmailRecord => {
          const cat = categorizeEmail(msg.senderEmail, msg.senderName, msg.subject, rules);
          return {
            id: `outlook-${msg.id}`,
            receivedAt: msg.receivedAt,
            senderName: msg.senderName,
            senderEmail: msg.senderEmail,
            senderDomain: extractDomain(msg.senderEmail),
            recipients: msg.recipients,
            subject: msg.subject,
            summary: buildAutoSummary(msg.bodyText, msg.bodyPreview),
            bodyText: msg.bodyText,
            category: cat.category,
            categoryAutoMatched: cat.autoMatched,
            matchedRuleLabel: cat.matchedRuleLabel,
            hasAttachments: msg.hasAttachments,
            attachmentNames: [],
            isRead: msg.isRead,
            importance: msg.importance,
            folder: msg.folder,
            source: 'outlook_api',
            notes: '',
          };
        });

        setEmails((prev) => {
          const existingMap = new Map(prev.map((e) => [e.id, e]));
          for (const item of fetched) {
            const existing = existingMap.get(item.id);
            if (existing) {
              existingMap.set(item.id, {
                ...item,
                notes: existing.notes,
                category: existing.categoryAutoMatched ? item.category : existing.category,
                categoryAutoMatched: existing.categoryAutoMatched,
              });
            } else {
              existingMap.set(item.id, item);
            }
          }
          return Array.from(existingMap.values());
        });

        const msgText = `Berhasil menyinkronkan ${fetched.length} email dari Microsoft Outlook.`;
        setSyncNotice(msgText);
        showToast(msgText, 'info');
        setActiveSection('table');
      } catch (err) {
        const errText = err instanceof Error ? err.message : 'Gagal sinkronisasi Outlook.';
        setSyncError(errText);
        showToast(errText, 'error');
      } finally {
        setIsSyncing(false);
      }
    },
    [rules, showToast]
  );

  // Listen for OAuth popup postMessage completion
  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      const origin = event.origin;
      const isTrustedOrigin =
        origin === window.location.origin ||
        origin.endsWith('.run.app') ||
        origin.includes('localhost');
      if (!isTrustedOrigin) return;

      const payload = event.data as {
        type?: string;
        sessionToken?: string;
        user?: OutlookUser;
        error?: string;
      } | null;

      if (!payload || typeof payload !== 'object') return;

      if (payload.type === 'OAUTH_AUTH_SUCCESS' && payload.sessionToken) {
        setSessionToken(payload.sessionToken);
        if (payload.user) {
          setOutlookUser(payload.user);
        }
        setSyncError(null);
        void syncOutlookMessages(payload.sessionToken, {
          folder: 'inbox',
          top: 100,
          startDate: '',
          endDate: '',
        });
      } else if (payload.type === 'OAUTH_AUTH_ERROR') {
        const errMsg = payload.error || 'Otorisasi Microsoft Outlook dibatalkan.';
        setSyncError(errMsg);
        showToast(errMsg, 'error');
      }
    };

    window.addEventListener('message', handleMessage);
    return () => window.removeEventListener('message', handleMessage);
  }, [syncOutlookMessages, showToast]);

  const handleConnectOutlook = async () => {
    setSyncError(null);
    try {
      const res = await fetch('/api/auth/microsoft/url');
      const data = (await res.json()) as { url?: string; error?: string };
      if (!res.ok || !data.url) {
        throw new Error(data.error || 'Gagal mendapatkan URL otorisasi Microsoft.');
      }

      const authPopup = window.open(data.url, 'outlook_oauth_popup', 'width=600,height=720');
      if (!authPopup) {
        setSyncError(
          'Jendela popup diblokir oleh browser. Izinkan popup untuk situs ini lalu coba kembali.'
        );
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menghubungkan Microsoft Outlook.';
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
    setSyncNotice('Koneksi Microsoft Outlook diputuskan.');
  };

  const handleImportFiles = async (files: FileList | File[]) => {
    const { records, errors } = await parseUploadedEmailFiles(files, rules);

    if (records.length > 0) {
      setEmails((prev) => {
        const existingMap = new Map(prev.map((e) => [e.id, e]));
        for (const item of records) {
          if (!existingMap.has(item.id)) {
            existingMap.set(item.id, item);
          }
        }
        return Array.from(existingMap.values());
      });
      const msg = `${records.length} email berhasil diimpor dan dikategorikan otomatis.`;
      setSyncNotice(msg);
      showToast(msg, 'info');
      setActiveSection('table');
    }

    if (errors.length > 0) {
      const errText = errors[0];
      setSyncError(errText);
      showToast(errText, 'error');
    }
  };

  // All available categories (from rules + existing emails + fallback)
  const allCategories = useMemo(() => {
    const set = new Set<string>();
    for (const r of rules) set.add(r.category);
    for (const e of emails) set.add(e.category);
    set.add(DEFAULT_CATEGORY_NAME);
    return Array.from(set);
  }, [rules, emails]);

  const categoryCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const e of emails) {
      counts.set(e.category, (counts.get(e.category) || 0) + 1);
    }
    return counts;
  }, [emails]);

  const accentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of rules) map.set(r.category, r.accentHex);
    return map;
  }, [rules]);

  // Filtered and sorted emails for table & export
  const filteredEmails = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const fromTs = dateFrom ? new Date(`${dateFrom}T00:00:00`).getTime() : null;
    const toTs = dateTo ? new Date(`${dateTo}T23:59:59.999`).getTime() : null;

    const filtered = emails.filter((e) => {
      if (selectedCategoryFilter !== 'ALL' && e.category !== selectedCategoryFilter) {
        return false;
      }
      if (onlyUnread && e.isRead) return false;
      if (onlyWithAttachments && !e.hasAttachments) return false;

      const ts = new Date(e.receivedAt).getTime();
      if (fromTs !== null && !Number.isNaN(ts) && ts < fromTs) return false;
      if (toTs !== null && !Number.isNaN(ts) && ts > toTs) return false;

      if (q) {
        const hay = `${e.senderName} ${e.senderEmail} ${e.subject} ${e.summary} ${e.category} ${e.notes}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    return filtered.sort((a, b) => {
      if (sortOrder === 'category_then_date') {
        const c = a.category.localeCompare(b.category, 'id');
        if (c !== 0) return c;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortOrder === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      if (sortOrder === 'sender_asc') {
        return a.senderName.localeCompare(b.senderName, 'id');
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });
  }, [
    emails,
    selectedCategoryFilter,
    onlyUnread,
    onlyWithAttachments,
    dateFrom,
    dateTo,
    searchQuery,
    sortOrder,
  ]);

  const handleQuickDateRange = (days: number | null) => {
    if (days === null) {
      setDateFrom('');
      setDateTo('');
      return;
    }
    const end = new Date();
    const start = new Date();
    start.setDate(end.getDate() - days);
    setDateFrom(start.toISOString().slice(0, 10));
    setDateTo(end.toISOString().slice(0, 10));
  };

  const handleResetFilters = () => {
    setSelectedCategoryFilter('ALL');
    setSearchQuery('');
    setDateFrom('');
    setDateTo('');
    setOnlyUnread(false);
    setOnlyWithAttachments(false);
  };

  const handleUpdateRowCategory = (id: string, category: string) => {
    setEmails((prev) =>
      prev.map((e) =>
        e.id === id
          ? { ...e, category, categoryAutoMatched: false, matchedRuleLabel: 'Diubah manual' }
          : e
      )
    );
  };

  const handleUpdateRowNotes = (id: string, notes: string) => {
    setEmails((prev) => prev.map((e) => (e.id === id ? { ...e, notes } : e)));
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
    const allVisibleSelected =
      filteredEmails.length > 0 && filteredEmails.every((e) => selectedIds.has(e.id));
    if (allVisibleSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const e of filteredEmails) next.delete(e.id);
        return next;
      });
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const e of filteredEmails) next.add(e.id);
        return next;
      });
    }
  };

  const handleBulkUpdateCategory = (category: string) => {
    setEmails((prev) =>
      prev.map((e) =>
        selectedIds.has(e.id)
          ? { ...e, category, categoryAutoMatched: false, matchedRuleLabel: 'Diubah massal' }
          : e
      )
    );
    showToast(`Kategori diperbarui untuk ${selectedIds.size} email terpilih.`, 'info');
    setSelectedIds(new Set());
  };

  const handleBulkDeleteSelected = () => {
    const count = selectedIds.size;
    setEmails((prev) => prev.filter((e) => !selectedIds.has(e.id)));
    setSelectedIds(new Set());
    showToast(`${count} email dihapus dari tabel rekap.`, 'info');
  };

  // Rule management handlers
  const handleAddRule = (rule: Omit<CategoryRule, 'id'>) => {
    const newRule: CategoryRule = {
      ...rule,
      id: `rule-${Date.now()}`,
    };
    setRules((prev) => [newRule, ...prev]);
    showToast(`Aturan kategori "${rule.category}" ditambahkan.`, 'info');
  };

  const handleUpdateRule = (id: string, patch: Partial<CategoryRule>) => {
    setRules((prev) => prev.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  };

  const handleDeleteRule = (id: string) => {
    setRules((prev) => prev.filter((r) => r.id !== id));
  };

  const handleResetDefaultRules = () => {
    setRules(DEFAULT_CATEGORY_RULES);
    showToast('Aturan kategorisasi dikembalikan ke pengaturan bawaan.', 'info');
  };

  const handleReapplyRules = (overwriteManual: boolean) => {
    setEmails((prev) => reapplyCategorization(prev, rules, overwriteManual));
  };

  const activeDetailEmail = useMemo(
    () => emails.find((e) => e.id === activeDetailEmailId) || null,
    [emails, activeDetailEmailId]
  );

  const navItems: Array<{ id: ActiveNavSection; label: string; icon: typeof Table2 }> = [
    { id: 'table', label: 'Tabel Rekap', icon: Table2 },
    { id: 'summary', label: 'Ringkasan Kategori', icon: BarChart3 },
    { id: 'rules', label: 'Aturan Kategori', icon: SlidersHorizontal },
    { id: 'outlook', label: 'Koneksi Outlook', icon: FolderSync },
  ];

  const sidebarContent = (
    <div className="flex h-full flex-col bg-white">
      {/* Brand header */}
      <div className="flex h-14 items-center justify-between border-b border-slate-200 px-5">
        <div className="flex items-center gap-2.5 min-w-0">
          <svg
            viewBox="0 0 24 24"
            className="h-6 w-6 shrink-0"
            aria-hidden="true"
          >
            <rect x="2" y="3" width="20" height="18" rx="3" fill="#0F4C81" />
            <path d="M2 8.5h20" stroke="#ffffff" strokeWidth="1.5" strokeOpacity="0.4" />
            <path d="M9 8.5v12.5" stroke="#ffffff" strokeWidth="1.5" strokeOpacity="0.4" />
            <rect x="13" y="12" width="6.5" height="6.5" rx="1" fill="#15803D" />
          </svg>
          <span className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
            RekapMail
          </span>
        </div>
        <button
          type="button"
          onClick={() => setMobileSidebarOpen(false)}
          className="rounded p-1.5 text-slate-500 hover:bg-slate-100 lg:hidden"
          aria-label="Tutup navigasi"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      {/* Primary workspace navigation */}
      <nav className="px-3 py-4 space-y-1" aria-label="Menu utama">
        {navItems.map((item) => {
          const Icon = item.icon;
          const isActive = activeSection === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => {
                setActiveSection(item.id);
                setMobileSidebarOpen(false);
              }}
              className={`flex w-full items-center gap-2.5 rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap ${
                isActive
                  ? 'bg-sky-50 text-sky-950 font-semibold'
                  : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
              }`}
            >
              <Icon className={`h-4 w-4 shrink-0 ${isActive ? 'text-sky-900' : 'text-slate-400'}`} />
              <span>{item.label}</span>
            </button>
          );
        })}
      </nav>

      {/* Quick category filter list */}
      <div className="flex-1 overflow-y-auto border-t border-slate-200 px-3 py-4">
        <p className="px-3 text-[11px] font-semibold text-slate-500">Kategori Pengirim</p>
        <div className="mt-2 space-y-0.5">
          <button
            type="button"
            onClick={() => {
              setSelectedCategoryFilter('ALL');
              setActiveSection('table');
              setMobileSidebarOpen(false);
            }}
            className={`flex w-full items-center justify-between gap-2 rounded-md px-3 py-1.5 text-xs transition-colors ${
              selectedCategoryFilter === 'ALL' && activeSection === 'table'
                ? 'bg-slate-100 font-semibold text-slate-900'
                : 'text-slate-600 hover:bg-slate-50 hover:text-slate-900'
            }`}
          >
            <span className="truncate">Semua Kategori</span>
            <span className="font-mono text-[11px] tabular-nums text-slate-500">
              {emails.length}
            </span>
          </button>

          {allCategories.map((cat) => {
            const count = categoryCounts.get(cat) || 0;
            const isActive = selectedCategoryFilter === cat && activeSection === 'table';
            const hex = accentMap.get(cat) || '#64748B';
            return (
              <button
                key={cat}
                type="button"
                onClick={() => {
                  setSelectedCategoryFilter(cat);
                  setActiveSection('table');
                  setMobileSidebarOpen(false);
                }}
                className={`flex w-full items-center justify-between gap-2 rounded-md px-3 py-1.5 text-xs transition-colors ${
                  isActive
                    ? 'bg-slate-100 font-semibold text-slate-900'
                    : 'text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                }`}
              >
                <span className="flex items-center gap-2 min-w-0">
                  <span
                    className="h-2.5 w-1 rounded-xs shrink-0"
                    style={{ backgroundColor: hex }}
                    aria-hidden="true"
                  />
                  <span className="truncate">{cat}</span>
                </span>
                <span className="font-mono text-[11px] tabular-nums text-slate-500">{count}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Outlook connection footer */}
      <div className="border-t border-slate-200 p-4">
        {outlookUser ? (
          <div className="space-y-2">
            <div className="min-w-0">
              <p className="text-[11px] font-medium text-emerald-700">Outlook Terhubung</p>
              <p className="truncate text-xs font-semibold text-slate-900">
                {outlookUser.displayName}
              </p>
              <p className="truncate font-mono text-[11px] text-slate-500">
                {outlookUser.email}
              </p>
            </div>
            <button
              type="button"
              onClick={() => void handleDisconnectOutlook()}
              className="inline-flex w-full items-center justify-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors"
            >
              <LogOut className="h-3.5 w-3.5" />
              Putuskan Akun
            </button>
          </div>
        ) : (
          <button
            type="button"
            onClick={() => {
              setActiveSection('outlook');
              setMobileSidebarOpen(false);
            }}
            className="inline-flex w-full items-center justify-center gap-2 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <FolderSync className="h-3.5 w-3.5 text-sky-900" />
            Hubungkan Outlook
          </button>
        )}
      </div>
    </div>
  );

  return (
    <div className="flex h-screen w-full overflow-hidden bg-slate-50 text-slate-900">
      {/* Hidden global file input for instant Outlook file import */}
      <input
        ref={globalFileInputRef}
        type="file"
        multiple
        accept=".eml,.csv,.mbox,.txt"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            void handleImportFiles(e.target.files);
            e.target.value = '';
          }
        }}
        className="hidden"
      />

      {/* Desktop fixed 256px sidebar */}
      <aside className="hidden w-64 shrink-0 border-r border-slate-200 lg:block">
        {sidebarContent}
      </aside>

      {/* Mobile slide-over sidebar */}
      {mobileSidebarOpen && (
        <div className="fixed inset-0 z-50 flex lg:hidden">
          <div
            className="fixed inset-0 bg-slate-900/35"
            onClick={() => setMobileSidebarOpen(false)}
            aria-hidden="true"
          />
          <aside className="relative z-10 w-64 max-w-[82vw] border-r border-slate-200 bg-white">
            {sidebarContent}
          </aside>
        </div>
      )}

      {/* Main workspace column */}
      <div className="flex flex-1 flex-col min-w-0 overflow-hidden">
        {/* Top bar: Breadcrumb on left, 2 clean actions on right */}
        <header className="flex h-14 shrink-0 items-center justify-between gap-4 border-b border-slate-200 bg-white px-4 sm:px-6">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileSidebarOpen(true)}
              className="rounded-md p-2 text-slate-600 hover:bg-slate-100 lg:hidden"
              aria-label="Buka menu navigasi"
            >
              <Menu className="h-4 w-4" />
            </button>

            <nav aria-label="Breadcrumb" className="flex items-center gap-2 text-sm min-w-0">
              <span className="font-semibold text-slate-500 whitespace-nowrap hidden sm:inline">
                RekapMail
              </span>
              <span className="text-slate-300 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <h1 className="font-semibold text-slate-900 truncate">
                {SECTION_LABELS[activeSection]}
              </h1>
              {activeSection === 'table' && selectedCategoryFilter !== 'ALL' && (
                <>
                  <span className="text-slate-300" aria-hidden="true">
                    /
                  </span>
                  <span className="text-slate-600 truncate">{selectedCategoryFilter}</span>
                </>
              )}
            </nav>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => globalFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Impor File</span>
            </button>

            <button
              type="button"
              onClick={() => setExportModalOpen(true)}
              disabled={emails.length === 0}
              className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-45 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              Ekspor Excel (.xlsx)
            </button>
          </div>
        </header>

        {/* Quiet inline notification banner */}
        {toastMessage && (
          <div
            role="status"
            className={`flex items-center justify-between gap-4 border-b px-6 py-2 text-xs font-medium ${
              toastMessage.type === 'error'
                ? 'border-red-200 bg-red-50 text-red-800'
                : 'border-emerald-200 bg-emerald-50 text-emerald-800'
            }`}
          >
            <span>{toastMessage.text}</span>
            <button
              type="button"
              onClick={() => setToastMessage(null)}
              className="text-current opacity-70 hover:opacity-100"
              aria-label="Tutup pemberitahuan"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Active workspace viewport */}
        {activeSection === 'table' && (
          <EmailRecapTable
            emails={filteredEmails}
            allEmailsCount={emails.length}
            rules={rules}
            categories={allCategories}
            selectedCategoryFilter={selectedCategoryFilter}
            searchQuery={searchQuery}
            dateFrom={dateFrom}
            dateTo={dateTo}
            onlyUnread={onlyUnread}
            onlyWithAttachments={onlyWithAttachments}
            sortOrder={sortOrder}
            groupByCategory={groupByCategory}
            isLoading={isSyncing}
            selectedIds={selectedIds}
            onSearchChange={setSearchQuery}
            onDateFromChange={setDateFrom}
            onDateToChange={setDateTo}
            onQuickDateRange={handleQuickDateRange}
            onToggleOnlyUnread={() => setOnlyUnread((v) => !v)}
            onToggleOnlyWithAttachments={() => setOnlyWithAttachments((v) => !v)}
            onSortOrderChange={setSortOrder}
            onGroupByCategoryChange={setGroupByCategory}
            onResetFilters={handleResetFilters}
            onToggleSelectRow={handleToggleSelectRow}
            onToggleSelectAllVisible={handleToggleSelectAllVisible}
            onBulkUpdateCategory={handleBulkUpdateCategory}
            onBulkDeleteSelected={handleBulkDeleteSelected}
            onUpdateRowCategory={handleUpdateRowCategory}
            onUpdateRowNotes={handleUpdateRowNotes}
            onOpenDetail={(email) => setActiveDetailEmailId(email.id)}
            onOpenExportModal={() => setExportModalOpen(true)}
            onTriggerFileImport={() => globalFileInputRef.current?.click()}
            onOpenConnectView={() => setActiveSection('outlook')}
          />
        )}

        {activeSection === 'summary' && (
          <CategorySummaryView
            emails={emails}
            rules={rules}
            onSelectCategoryFilter={(cat) => {
              setSelectedCategoryFilter(cat);
              setActiveSection('table');
            }}
            onOpenConnect={() => setActiveSection('outlook')}
          />
        )}

        {activeSection === 'rules' && (
          <CategoryRulesView
            rules={rules}
            emailCount={emails.length}
            onAddRule={handleAddRule}
            onUpdateRule={handleUpdateRule}
            onDeleteRule={handleDeleteRule}
            onResetDefaults={handleResetDefaultRules}
            onReapplyAll={handleReapplyRules}
          />
        )}

        {activeSection === 'outlook' && (
          <OutlookConnectView
            configStatus={configStatus}
            outlookUser={outlookUser}
            isSyncing={isSyncing}
            syncError={syncError}
            syncNotice={syncNotice}
            onConnectOutlook={() => void handleConnectOutlook()}
            onDisconnectOutlook={() => void handleDisconnectOutlook()}
            onSyncOutlook={(params) => {
              if (sessionToken) {
                void syncOutlookMessages(sessionToken, params);
              }
            }}
            onImportFiles={(files) => void handleImportFiles(files)}
          />
        )}
      </div>

      {/* Email detail slide-over drawer */}
      <EmailDetailDrawer
        email={activeDetailEmail}
        categories={allCategories}
        onClose={() => setActiveDetailEmailId(null)}
        onUpdateCategory={handleUpdateRowCategory}
        onUpdateNotes={handleUpdateRowNotes}
      />

      {/* Multi-sheet Excel export modal */}
      <ExportExcelModal
        open={exportModalOpen}
        allEmails={emails}
        filteredEmails={filteredEmails}
        selectedIds={selectedIds}
        onClose={() => setExportModalOpen(false)}
      />
    </div>
  );
}
