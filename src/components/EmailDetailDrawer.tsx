import { Paperclip, X } from 'lucide-react';
import { EmailRecord } from '../types/email';
import { formatFullDateTimeId } from '../utils/categorizer';

interface EmailDetailDrawerProps {
  email: EmailRecord | null;
  categories: string[];
  onClose: () => void;
  onUpdateCategory: (id: string, category: string) => void;
  onUpdateNotes: (id: string, notes: string) => void;
}

export function EmailDetailDrawer({
  email,
  categories,
  onClose,
  onUpdateCategory,
  onUpdateNotes,
}: EmailDetailDrawerProps) {
  if (!email) return null;

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/25">
      <div
        className="absolute inset-0"
        onClick={onClose}
        aria-hidden="true"
      />
      <aside
        role="dialog"
        aria-modal="true"
        aria-label="Detail email"
        className="relative z-10 flex h-full w-full max-w-xl flex-col bg-white border-l border-slate-200 shadow-xl"
      >
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div className="min-w-0">
            <p className="text-xs font-medium text-slate-500">
              {email.folder} · <span className="font-mono tabular-nums">{formatFullDateTimeId(email.receivedAt)}</span>
            </p>
            <h2 className="mt-1 text-base font-semibold text-slate-900 leading-snug break-words">
              {email.subject}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="shrink-0 rounded-md p-2 text-slate-500 hover:bg-slate-100 hover:text-slate-900 transition-colors"
            aria-label="Tutup panel detail"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-5 space-y-6">
          {/* Sender and classification metadata */}
          <div className="grid grid-cols-1 gap-3 border-b border-slate-200 pb-5 text-sm">
            <div className="flex items-baseline justify-between gap-4">
              <span className="text-xs font-medium text-slate-500 shrink-0">Pengirim</span>
              <div className="text-right min-w-0">
                <p className="font-medium text-slate-900 truncate">{email.senderName}</p>
                <p className="text-xs font-mono text-slate-500 truncate">{email.senderEmail || '-'}</p>
              </div>
            </div>

            {email.recipients && (
              <div className="flex items-baseline justify-between gap-4">
                <span className="text-xs font-medium text-slate-500 shrink-0">Penerima</span>
                <p className="text-xs font-mono text-slate-700 text-right break-all">{email.recipients}</p>
              </div>
            )}

            <div className="flex items-center justify-between gap-4 pt-1">
              <label htmlFor="drawer-category" className="text-xs font-medium text-slate-500 shrink-0">
                Kategori Pengirim
              </label>
              <div className="flex items-center gap-2">
                <select
                  id="drawer-category"
                  value={email.category}
                  onChange={(e) => onUpdateCategory(email.id, e.target.value)}
                  className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-sky-700 focus:outline-none focus:ring-2 focus:ring-sky-700/15"
                >
                  {categories.map((cat) => (
                    <option key={cat} value={cat}>
                      {cat}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div className="flex items-baseline justify-between gap-4">
              <span className="text-xs font-medium text-slate-500 shrink-0">Klasifikasi</span>
              <span className="text-xs text-slate-600">
                {email.categoryAutoMatched
                  ? `Otomatis (${email.matchedRuleLabel || 'Aturan sistem'})`
                  : 'Manual / Umum'}
              </span>
            </div>

            <div className="flex items-baseline justify-between gap-4">
              <span className="text-xs font-medium text-slate-500 shrink-0">Status & Prioritas</span>
              <span className="text-xs text-slate-700">
                {email.isRead ? 'Sudah Dibaca' : 'Belum Dibaca'} · Prioritas{' '}
                {email.importance === 'high' ? 'Tinggi' : email.importance === 'low' ? 'Rendah' : 'Normal'}
              </span>
            </div>
          </div>

          {/* Auto summary block */}
          <div>
            <h3 className="text-xs font-semibold text-slate-700">Ringkasan Otomatis (Kolom Excel)</h3>
            <p className="mt-2 rounded-md border border-slate-200 bg-slate-50 px-3.5 py-3 text-sm leading-relaxed text-slate-800">
              {email.summary}
            </p>
          </div>

          {/* Editable notes for Excel */}
          <div>
            <label htmlFor="drawer-notes" className="block text-xs font-semibold text-slate-700">
              Catatan Tindak Lanjut (Ikut Diekspor ke Excel)
            </label>
            <textarea
              id="drawer-notes"
              rows={2}
              value={email.notes}
              onChange={(e) => onUpdateNotes(email.id, e.target.value)}
              placeholder="Tambahkan catatan status, PIC, atau tindak lanjut..."
              className="mt-2 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-sky-700 focus:outline-none focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          {/* Attachments */}
          {email.hasAttachments && (
            <div>
              <h3 className="text-xs font-semibold text-slate-700">Lampiran</h3>
              <div className="mt-2 space-y-1.5">
                {email.attachmentNames.length > 0 ? (
                  email.attachmentNames.map((name, idx) => (
                    <div
                      key={`${name}-${idx}`}
                      className="flex items-center gap-2 rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-700"
                    >
                      <Paperclip className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                      <span className="truncate">{name}</span>
                    </div>
                  ))
                ) : (
                  <p className="text-xs text-slate-600">
                    Email ini memiliki lampiran di Microsoft Outlook.
                  </p>
                )}
              </div>
            </div>
          )}

          {/* Full sanitized plain-text email body */}
          <div>
            <h3 className="text-xs font-semibold text-slate-700">Isi Email Lengkap (Teks Aman)</h3>
            <div className="mt-2 rounded-md border border-slate-200 bg-white p-4 text-sm leading-relaxed text-slate-700 whitespace-pre-wrap break-words font-normal">
              {email.bodyText || email.summary}
            </div>
          </div>
        </div>
      </aside>
    </div>
  );
}
