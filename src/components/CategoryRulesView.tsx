import { Plus, RefreshCw, RotateCcw, Trash2 } from 'lucide-react';
import { FormEvent, useState } from 'react';
import { CategoryRule } from '../types/email';

interface CategoryRulesViewProps {
  rules: CategoryRule[];
  emailCount: number;
  onAddRule: (rule: Omit<CategoryRule, 'id'>) => void;
  onUpdateRule: (id: string, patch: Partial<CategoryRule>) => void;
  onDeleteRule: (id: string) => void;
  onResetDefaults: () => void;
  onReapplyAll: (overwriteManual: boolean) => void;
}

const ACCENT_CHOICES = [
  '#0F4C81',
  '#15803D',
  '#B45309',
  '#4338CA',
  '#9F1239',
  '#0369A1',
  '#0F766E',
  '#64748B',
];

export function CategoryRulesView({
  rules,
  emailCount,
  onAddRule,
  onUpdateRule,
  onDeleteRule,
  onResetDefaults,
  onReapplyAll,
}: CategoryRulesViewProps) {
  const [category, setCategory] = useState('');
  const [description, setDescription] = useState('');
  const [domainsText, setDomainsText] = useState('');
  const [senderKeywordsText, setSenderKeywordsText] = useState('');
  const [subjectKeywordsText, setSubjectKeywordsText] = useState('');
  const [priority, setPriority] = useState(80);
  const [accentHex, setAccentHex] = useState(ACCENT_CHOICES[0]);
  const [overwriteManual, setOverwriteManual] = useState(false);
  const [reappliedNotice, setReappliedNotice] = useState<string | null>(null);

  const splitList = (raw: string): string[] =>
    raw
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);

  const handleSubmit = (e: FormEvent) => {
    e.preventDefault();
    const trimmedCat = category.trim();
    if (!trimmedCat) return;

    onAddRule({
      category: trimmedCat,
      description: description.trim() || 'Aturan kategori pengirim kustom.',
      domains: splitList(domainsText),
      senderKeywords: splitList(senderKeywordsText),
      subjectKeywords: splitList(subjectKeywordsText),
      priority,
      accentHex,
    });

    setCategory('');
    setDescription('');
    setDomainsText('');
    setSenderKeywordsText('');
    setSubjectKeywordsText('');
    setPriority(80);
  };

  const handleReapply = () => {
    onReapplyAll(overwriteManual);
    setReappliedNotice(
      `Aturan berhasil diterapkan ulang ke ${emailCount} email yang dimuat.`
    );
    window.setTimeout(() => setReappliedNotice(null), 4000);
  };

  return (
    <div className="flex-1 overflow-y-auto p-6 space-y-6">
      {/* Header action bar */}
      <section className="flex flex-col gap-4 rounded-lg border border-slate-200 bg-white p-5 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h2 className="text-sm font-semibold text-slate-900">
            Mesin Kategorisasi Pengirim Otomatis
          </h2>
          <p className="mt-1 text-xs text-slate-600 max-w-2xl">
            Setiap email Outlook yang masuk diklasifikasikan otomatis berdasarkan domain pengirim, kata kunci nama/alamat pengirim, lalu kata kunci subjek. Sesuaikan domain kantor, bank, atau klien Anda di sini.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <label className="inline-flex items-center gap-2 text-xs text-slate-600 mr-2 cursor-pointer">
            <input
              type="checkbox"
              checked={overwriteManual}
              onChange={(e) => setOverwriteManual(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-sky-800"
            />
            Timpa pilihan manual
          </label>
          <button
            type="button"
            onClick={handleReapply}
            disabled={emailCount === 0}
            className="inline-flex items-center gap-1.5 rounded-md bg-sky-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-sky-950 disabled:opacity-45 transition-colors whitespace-nowrap"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            Terapkan Ulang ({emailCount})
          </button>
          <button
            type="button"
            onClick={onResetDefaults}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            Reset Bawaan
          </button>
        </div>
      </section>

      {reappliedNotice && (
        <div className="rounded-md border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-medium text-emerald-800">
          {reappliedNotice}
        </div>
      )}

      {/* Add new category rule form */}
      <form
        onSubmit={handleSubmit}
        className="rounded-lg border border-slate-200 bg-white p-5 space-y-4"
      >
        <h3 className="text-sm font-semibold text-slate-900">Tambah Aturan Kategori Baru</h3>
        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          <div>
            <label htmlFor="rule-cat-name" className="block text-xs font-medium text-slate-700">
              Nama Kategori Pengirim
            </label>
            <input
              id="rule-cat-name"
              type="text"
              required
              value={category}
              onChange={(e) => setCategory(e.target.value)}
              placeholder="Contoh: Bank & Pajak"
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>

          <div>
            <label htmlFor="rule-domains" className="block text-xs font-medium text-slate-700">
              Domain Pengirim (pisahkan koma)
            </label>
            <input
              id="rule-domains"
              type="text"
              value={domainsText}
              onChange={(e) => setDomainsText(e.target.value)}
              placeholder="contoh: bca.co.id, klienutama.com"
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono text-slate-900 placeholder:font-sans placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>

          <div>
            <label htmlFor="rule-sender-kw" className="block text-xs font-medium text-slate-700">
              Kata Kunci Pengirim (pisahkan koma)
            </label>
            <input
              id="rule-sender-kw"
              type="text"
              value={senderKeywordsText}
              onChange={(e) => setSenderKeywordsText(e.target.value)}
              placeholder="contoh: billing, finance, noreply"
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>

          <div className="md:col-span-2">
            <label htmlFor="rule-subject-kw" className="block text-xs font-medium text-slate-700">
              Kata Kunci Subjek Email (pisahkan koma)
            </label>
            <input
              id="rule-subject-kw"
              type="text"
              value={subjectKeywordsText}
              onChange={(e) => setSubjectKeywordsText(e.target.value)}
              placeholder="contoh: invoice, tagihan, kwitansi, penawaran"
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>

          <div>
            <label htmlFor="rule-desc" className="block text-xs font-medium text-slate-700">
              Keterangan Singkat
            </label>
            <input
              id="rule-desc"
              type="text"
              value={description}
              onChange={(e) => setDescription(e.target.value)}
              placeholder="Deskripsi singkat kategori"
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-sky-800 focus:outline-none"
            />
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-4 border-t border-slate-100 pt-3">
          <div className="flex items-center gap-4">
            <div className="flex items-center gap-2">
              <span className="text-xs font-medium text-slate-600">Warna Penanda:</span>
              <div className="flex items-center gap-1.5">
                {ACCENT_CHOICES.map((hex) => (
                  <button
                    key={hex}
                    type="button"
                    onClick={() => setAccentHex(hex)}
                    aria-label={`Pilih warna ${hex}`}
                    className={`h-5 w-5 rounded-sm transition-transform ${
                      accentHex === hex ? 'ring-2 ring-slate-900 ring-offset-1 scale-105' : ''
                    }`}
                    style={{ backgroundColor: hex }}
                  />
                ))}
              </div>
            </div>

            <div className="flex items-center gap-2">
              <label htmlFor="rule-priority" className="text-xs font-medium text-slate-600">
                Prioritas:
              </label>
              <input
                id="rule-priority"
                type="number"
                min={1}
                max={200}
                value={priority}
                onChange={(e) => setPriority(Number(e.target.value) || 50)}
                className="w-16 rounded-md border border-slate-300 px-2 py-1 text-xs font-mono tabular-nums text-slate-900"
              />
            </div>
          </div>

          <button
            type="submit"
            className="inline-flex items-center gap-1.5 rounded-md bg-sky-900 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-950 transition-colors whitespace-nowrap"
          >
            <Plus className="h-3.5 w-3.5" />
            Simpan Aturan
          </button>
        </div>
      </form>

      {/* Existing rules table */}
      <section className="rounded-lg border border-slate-200 bg-white overflow-hidden">
        <div className="border-b border-slate-200 px-5 py-3.5">
          <h3 className="text-sm font-semibold text-slate-900">
            Daftar Aturan Aktif (<span className="font-mono tabular-nums">{rules.length}</span>)
          </h3>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 font-semibold text-slate-600">
                <th className="px-5 py-2.5 w-48">Kategori</th>
                <th className="px-4 py-2.5">Domain Pengirim</th>
                <th className="px-4 py-2.5">Kata Kunci Pengirim</th>
                <th className="px-4 py-2.5">Kata Kunci Subjek</th>
                <th className="px-4 py-2.5 text-right w-20">Prioritas</th>
                <th className="px-5 py-2.5 text-right w-16">Hapus</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {[...rules]
                .sort((a, b) => b.priority - a.priority)
                .map((rule) => (
                  <tr key={rule.id} className="align-top hover:bg-slate-50/60">
                    <td className="px-5 py-3">
                      <div className="flex items-center gap-2">
                        <span
                          className="h-3 w-1 rounded-xs shrink-0"
                          style={{ backgroundColor: rule.accentHex }}
                          aria-hidden="true"
                        />
                        <span className="font-semibold text-slate-900">{rule.category}</span>
                      </div>
                      <p className="mt-1 text-[11px] text-slate-500 leading-snug">
                        {rule.description}
                      </p>
                    </td>
                    <td className="px-4 py-3">
                      <input
                        type="text"
                        value={rule.domains.join(', ')}
                        onChange={(e) =>
                          onUpdateRule(rule.id, { domains: splitList(e.target.value) })
                        }
                        placeholder="domain.co.id"
                        className="w-full rounded border border-transparent bg-transparent px-2 py-1 font-mono text-xs text-slate-700 hover:border-slate-200 focus:border-sky-700 focus:bg-white focus:outline-none"
                      />
                    </td>
                    <td className="px-4 py-3">
                      <input
                        type="text"
                        value={rule.senderKeywords.join(', ')}
                        onChange={(e) =>
                          onUpdateRule(rule.id, { senderKeywords: splitList(e.target.value) })
                        }
                        placeholder="billing, finance"
                        className="w-full rounded border border-transparent bg-transparent px-2 py-1 text-xs text-slate-700 hover:border-slate-200 focus:border-sky-700 focus:bg-white focus:outline-none"
                      />
                    </td>
                    <td className="px-4 py-3">
                      <input
                        type="text"
                        value={rule.subjectKeywords.join(', ')}
                        onChange={(e) =>
                          onUpdateRule(rule.id, { subjectKeywords: splitList(e.target.value) })
                        }
                        placeholder="invoice, tagihan"
                        className="w-full rounded border border-transparent bg-transparent px-2 py-1 text-xs text-slate-700 hover:border-slate-200 focus:border-sky-700 focus:bg-white focus:outline-none"
                      />
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-700">
                      {rule.priority}
                    </td>
                    <td className="px-5 py-3 text-right">
                      <button
                        type="button"
                        onClick={() => onDeleteRule(rule.id)}
                        className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-700 transition-colors"
                        aria-label={`Hapus aturan ${rule.category}`}
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
