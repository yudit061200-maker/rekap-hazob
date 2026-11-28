import { Paperclip, X } from 'lucide-react';
import { HazardType, HocRecord, HocStatus, RiskLevel } from '../types/hoc';
import { formatDateId, formatTimeId, HAZARD_TYPES, HOC_STATUSES, RISK_LEVELS } from '../utils/hocParser';

interface HocDetailDrawerProps {
  record: HocRecord | null;
  senderCategories: string[];
  onClose: () => void;
  onUpdateRecord: (id: string, patch: Partial<HocRecord>) => void;
}

export function HocDetailDrawer({
  record,
  senderCategories,
  onClose,
  onUpdateRecord,
}: HocDetailDrawerProps) {
  if (!record) return null;

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/25">
      <div className="absolute inset-0" onClick={onClose} aria-hidden="true" />
      <aside
        role="dialog"
        aria-modal="true"
        aria-label="Detail Hazard Observation Card"
        className="relative z-10 flex h-full w-full max-w-2xl flex-col border-l border-slate-200 bg-white shadow-xl"
      >
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div className="min-w-0">
            <p className="text-xs text-slate-500">
              Masuk{' '}
              <span className="font-mono tabular-nums text-slate-700">
                {formatDateId(record.receivedAt)} {formatTimeId(record.receivedAt)}
              </span>
              {' · '}
              {record.reporterName}
              {record.reporterEmail ? ` (${record.reporterEmail})` : ''}
            </p>
            <h2 className="mt-1 text-base font-semibold text-slate-900 break-words">
              {record.subject}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="shrink-0 rounded-md p-2 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
            aria-label="Tutup panel detail HOC"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-5 space-y-6">
          {/* Structured HOC Fields (Editable directly for Excel accuracy) */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 border-b border-slate-200 pb-6">
            <div>
              <label htmlFor="hoc-sender-cat" className="block text-xs font-medium text-slate-600">
                Kategori Pengirim / Departemen
              </label>
              <select
                id="hoc-sender-cat"
                value={record.senderCategory}
                onChange={(e) => onUpdateRecord(record.id, { senderCategory: e.target.value })}
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs font-medium text-slate-900 focus:border-sky-800 focus:outline-none"
              >
                {senderCategories.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="hoc-location" className="block text-xs font-medium text-slate-600">
                Lokasi / Area Temuan
              </label>
              <input
                id="hoc-location"
                type="text"
                value={record.location}
                onChange={(e) => onUpdateRecord(record.id, { location: e.target.value })}
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-2 text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="hoc-hazard-type" className="block text-xs font-medium text-slate-600">
                Jenis Bahaya
              </label>
              <select
                id="hoc-hazard-type"
                value={record.hazardType}
                onChange={(e) =>
                  onUpdateRecord(record.id, { hazardType: e.target.value as HazardType })
                }
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs font-medium text-slate-900 focus:border-sky-800 focus:outline-none"
              >
                {HAZARD_TYPES.map((type) => (
                  <option key={type} value={type}>
                    {type}
                  </option>
                ))}
              </select>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label htmlFor="hoc-risk" className="block text-xs font-medium text-slate-600">
                  Tingkat Risiko
                </label>
                <select
                  id="hoc-risk"
                  value={record.riskLevel}
                  onChange={(e) =>
                    onUpdateRecord(record.id, { riskLevel: e.target.value as RiskLevel })
                  }
                  className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs font-medium text-slate-900 focus:border-sky-800 focus:outline-none"
                >
                  {RISK_LEVELS.map((lvl) => (
                    <option key={lvl} value={lvl}>
                      {lvl}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label htmlFor="hoc-status" className="block text-xs font-medium text-slate-600">
                  Status
                </label>
                <select
                  id="hoc-status"
                  value={record.status}
                  onChange={(e) =>
                    onUpdateRecord(record.id, { status: e.target.value as HocStatus })
                  }
                  className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs font-medium text-slate-900 focus:border-sky-800 focus:outline-none"
                >
                  {HOC_STATUSES.map((st) => (
                    <option key={st} value={st}>
                      {st}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label htmlFor="hoc-pic" className="block text-xs font-medium text-slate-600">
                PIC / Penanggung Jawab
              </label>
              <input
                id="hoc-pic"
                type="text"
                value={record.pic}
                onChange={(e) => onUpdateRecord(record.id, { pic: e.target.value })}
                placeholder="Nama PIC atau departemen"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-2 text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="hoc-obs-date" className="block text-xs font-medium text-slate-600">
                Tanggal Observasi
              </label>
              <input
                id="hoc-obs-date"
                type="date"
                value={record.observationDate}
                onChange={(e) => onUpdateRecord(record.id, { observationDate: e.target.value })}
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-2 font-mono text-xs text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div className="sm:col-span-2">
              <label htmlFor="hoc-desc" className="block text-xs font-medium text-slate-600">
                Deskripsi Temuan Bahaya (Kolom Excel)
              </label>
              <textarea
                id="hoc-desc"
                rows={3}
                value={record.hazardDescription}
                onChange={(e) => onUpdateRecord(record.id, { hazardDescription: e.target.value })}
                className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>

            <div className="sm:col-span-2">
              <label htmlFor="hoc-action" className="block text-xs font-medium text-slate-600">
                Tindakan Perbaikan / Rekomendasi (Kolom Excel)
              </label>
              <textarea
                id="hoc-action"
                rows={2}
                value={record.correctiveAction}
                onChange={(e) => onUpdateRecord(record.id, { correctiveAction: e.target.value })}
                className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-sky-800 focus:outline-none"
              />
            </div>
          </div>

          {record.hasAttachments && (
            <div>
              <h3 className="text-xs font-semibold text-slate-700">Foto / Lampiran Email</h3>
              <div className="mt-2 space-y-1.5">
                {record.attachmentNames.length > 0 ? (
                  record.attachmentNames.map((name, i) => (
                    <div
                      key={`${name}-${i}`}
                      className="flex items-center gap-2 rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-700"
                    >
                      <Paperclip className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                      <span className="truncate">{name}</span>
                    </div>
                  ))
                ) : (
                  <p className="text-xs text-slate-600">
                    Email HOC ini menyertakan lampiran foto/dokumen di Outlook.
                  </p>
                )}
              </div>
            </div>
          )}

          <div>
            <h3 className="text-xs font-semibold text-slate-700">
              Isi Email Outlook Asli (Teks Aman)
            </h3>
            <div className="mt-2 rounded-md border border-slate-200 bg-slate-50 p-4 text-xs leading-relaxed text-slate-700 whitespace-pre-wrap break-words">
              {record.rawEmailBody || record.hazardDescription}
            </div>
          </div>
        </div>
      </aside>
    </div>
  );
}
