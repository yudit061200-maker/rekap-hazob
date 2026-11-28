import { CategoryRule, EmailRecord } from '../types/email';

export const DEFAULT_CATEGORY_NAME = 'Umum & Lainnya';

export const DEFAULT_CATEGORY_RULES: CategoryRule[] = [
  {
    id: 'rule-finance',
    category: 'Keuangan & Tagihan',
    description: 'Invoice, faktur pajak, mutasi bank, reimbursement, dan konfirmasi pembayaran.',
    domains: ['bca.co.id', 'mandiri.co.id', 'bni.co.id', 'bri.co.id', 'xendit.co', 'midtrans.com', 'pajak.go.id', 'djp.go.id', 'stripe.com', 'paypal.com'],
    senderKeywords: ['finance', 'billing', 'invoice', 'accounting', 'keuangan', 'pajak', 'tax', 'treasury', 'ar@', 'ap@', 'payment'],
    subjectKeywords: ['invoice', 'tagihan', 'faktur', 'pembayaran', 'payment', 'kwitansi', 'receipt', 'reimbursement', 'transfer', 'biaya', 'billing', 'pajak', 'npwp', 'spt'],
    priority: 100,
    accentHex: '#0F4C81',
  },
  {
    id: 'rule-client',
    category: 'Klien & Penjualan',
    description: 'Permintaan penawaran, order pelanggan, follow-up prospek, dan diskusi proyek klien.',
    domains: [],
    senderKeywords: ['sales', 'client', 'customer', 'crm', 'account', 'bd@', 'business', 'commercial', 'marketing'],
    subjectKeywords: ['penawaran', 'quotation', 'proposal', 'order', 'pesanan', 'po ', 'purchase order', 'klien', 'client', 'proyek', 'project', 'kerjasama', 'deal', 'kontrak kerja'],
    priority: 90,
    accentHex: '#15803D',
  },
  {
    id: 'rule-vendor',
    category: 'Vendor & Pengadaan',
    description: 'Supplier, pengiriman barang, logistik, penawaran vendor, dan pengadaan operasional.',
    domains: ['jne.co.id', 'jnt.co.id', 'sicepat.com', 'dhl.com', 'fedex.com', 'anteraja.id'],
    senderKeywords: ['vendor', 'supplier', 'procurement', 'pengadaan', 'purchasing', 'logistics', 'logistik', 'warehouse', 'shipping', 'gudang'],
    subjectKeywords: ['pengiriman', 'delivery', 'surat jalan', 'resi', 'vendor', 'supplier', 'pengadaan', 'stok', 'barang', 'shipment', 'rfq', 'tender'],
    priority: 85,
    accentHex: '#B45309',
  },
  {
    id: 'rule-hr',
    category: 'HR & Internal Tim',
    description: 'Pengumuman kantor, pengajuan cuti, rekrutmen, jadwal pelatihan, dan koordinasi internal.',
    domains: ['linkedin.com', 'jobstreet.com', 'kalibrr.com', 'glints.com', 'talenta.co', 'mekari.com'],
    senderKeywords: ['hr@', 'hrd', 'people', 'talent', 'recruit', 'payroll', 'hc@', 'human', 'karyawan', 'internal'],
    subjectKeywords: ['cuti', 'leave', 'absensi', 'payroll', 'slip gaji', 'rekrutmen', 'interview', 'wawancara', 'onboarding', 'pengumuman', 'internal', 'memo', 'kpi', 'evaluasi'],
    priority: 80,
    accentHex: '#4338CA',
  },
  {
    id: 'rule-legal',
    category: 'Manajemen & Legal',
    description: 'Korespondensi direksi, perjanjian hukum, NDA, audit, kepatuhan, dan undangan rapat.',
    domains: [],
    senderKeywords: ['legal', 'direksi', 'director', 'ceo', 'cfo', 'coo', 'vp@', 'audit', 'compliance', 'sekretaris', 'corpsec', 'board'],
    subjectKeywords: ['kontrak', 'perjanjian', 'mou', 'nda', 'legal', 'audit', 'compliance', 'rapat', 'meeting', 'undangan', 'notulen', 'minutes', 'direksi', 'approval', 'persetujuan'],
    priority: 75,
    accentHex: '#9F1239',
  },
  {
    id: 'rule-ops',
    category: 'Operasional & IT',
    description: 'Tiket dukungan teknis, notifikasi sistem, keamanan akun, server, dan layanan cloud.',
    domains: ['microsoft.com', 'azure.com', 'github.com', 'atlassian.com', 'aws.amazon.com', 'cloudflare.com', 'google.com', 'zoom.us', 'slack.com'],
    senderKeywords: ['support', 'helpdesk', 'it@', 'admin', 'sysadmin', 'security', 'alert', 'notification', 'service', 'ops@', 'devops', 'ticket'],
    subjectKeywords: ['ticket', 'tiket', 'incident', 'gangguan', 'maintenance', 'pemeliharaan', 'security', 'keamanan', 'verify', 'verifikasi', 'password', 'login', 'server', 'backup', 'laporan harian'],
    priority: 70,
    accentHex: '#0369A1',
  },
  {
    id: 'rule-newsletter',
    category: 'Newsletter & Promosi',
    description: 'Buletin berkala, promo pemasaran, digest otomatis, dan email massal non-prioritas.',
    domains: ['substack.com', 'mailchimp.com', 'sendgrid.net', 'hubspotemail.net'],
    senderKeywords: ['newsletter', 'digest', 'promo', 'noreply', 'no-reply', 'donotreply', 'news@', 'updates@', 'campaign'],
    subjectKeywords: ['newsletter', 'promo', 'diskon', 'discount', 'webinar', 'event', 'weekly digest', 'bulanan', 'unsubscribe', 'penawaran spesial'],
    priority: 50,
    accentHex: '#64748B',
  },
];

export function extractDomain(email: string): string {
  const cleaned = (email || '').trim().toLowerCase();
  const atIdx = cleaned.lastIndexOf('@');
  if (atIdx === -1) return '';
  return cleaned.slice(atIdx + 1).replace(/[>\s]/g, '');
}

export function cleanPlainText(input: string): string {
  if (!input) return '';
  let text = input
    // Remove style and script tags completely
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    // Convert block-level breaks into newlines
    .replace(/<(br|\/p|\/div|\/li|\/tr|\/h[1-6])[^>]*>/gi, '\n')
    // Strip remaining HTML tags safely
    .replace(/<[^>]+>/g, ' ')
    // Decode common HTML entities
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/&#x27;/gi, "'");

  // Strip quoted reply threads after standard separators so summary focuses on the new message
  const replyMarkers = [
    /\n\s*From:\s+.+/i,
    /\n\s*Dari:\s+.+/i,
    /\n\s*On\s+.+wrote:/i,
    /\n\s*Pada\s+.+menulis:/i,
    /\n\s*-{3,}\s*Original Message\s*-{3,}/i,
    /\n\s*_{5,}/,
  ];
  for (const marker of replyMarkers) {
    const idx = text.search(marker);
    if (idx > 60) {
      text = text.slice(0, idx);
    }
  }

  return text
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function buildAutoSummary(bodyText: string, fallbackPreview = ''): string {
  const source = cleanPlainText(bodyText || fallbackPreview);
  if (!source) return 'Tidak ada ringkasan teks pada isi email.';

  const lines = source
    .split('\n')
    .map((line) => line.trim())
    .filter((line) => {
      if (!line) return false;
      // Skip common boilerplate greetings so the summary surfaces actual content immediately
      if (/^(halo|hai|hi|hello|dear|yth\.?|selamat\s+(pagi|siang|sore|malam)|assalamu'?alaikum)[,\s!.:-]*$/i.test(line)) {
        return false;
      }
      return true;
    });

  const joined = (lines.length > 0 ? lines.join(' — ') : source)
    .replace(/\s+/g, ' ')
    .trim();

  if (joined.length <= 220) return joined;
  return `${joined.slice(0, 217).trimEnd()}...`;
}

export function categorizeEmail(
  senderEmail: string,
  senderName: string,
  subject: string,
  rules: CategoryRule[]
): { category: string; autoMatched: boolean; matchedRuleLabel?: string } {
  const emailLower = (senderEmail || '').toLowerCase();
  const domain = extractDomain(emailLower);
  const senderCombined = `${senderName || ''} ${emailLower}`.toLowerCase();
  const subjectLower = (subject || '').toLowerCase();

  const sortedRules = [...rules].sort((a, b) => b.priority - a.priority);

  // Pass 1: Exact or suffix domain match (highest confidence for sender category)
  for (const rule of sortedRules) {
    for (const d of rule.domains) {
      const cleanDomain = d.trim().toLowerCase().replace(/^@/, '');
      if (!cleanDomain) continue;
      if (domain === cleanDomain || domain.endsWith(`.${cleanDomain}`)) {
        return {
          category: rule.category,
          autoMatched: true,
          matchedRuleLabel: `Domain @${cleanDomain}`,
        };
      }
    }
  }

  // Pass 2: Sender name / email address keyword match
  for (const rule of sortedRules) {
    for (const kw of rule.senderKeywords) {
      const cleanKw = kw.trim().toLowerCase();
      if (!cleanKw) continue;
      if (senderCombined.includes(cleanKw)) {
        return {
          category: rule.category,
          autoMatched: true,
          matchedRuleLabel: `Pengirim "${cleanKw}"`,
        };
      }
    }
  }

  // Pass 3: Subject keyword match
  for (const rule of sortedRules) {
    for (const kw of rule.subjectKeywords) {
      const cleanKw = kw.trim().toLowerCase();
      if (!cleanKw) continue;
      if (subjectLower.includes(cleanKw)) {
        return {
          category: rule.category,
          autoMatched: true,
          matchedRuleLabel: `Subjek "${cleanKw}"`,
        };
      }
    }
  }

  return {
    category: DEFAULT_CATEGORY_NAME,
    autoMatched: false,
  };
}

export function reapplyCategorization(
  emails: EmailRecord[],
  rules: CategoryRule[],
  overwriteManual = false
): EmailRecord[] {
  return emails.map((email) => {
    if (!overwriteManual && !email.categoryAutoMatched && email.category !== DEFAULT_CATEGORY_NAME) {
      return email;
    }
    const result = categorizeEmail(email.senderEmail, email.senderName, email.subject, rules);
    return {
      ...email,
      category: result.category,
      categoryAutoMatched: result.autoMatched,
      matchedRuleLabel: result.matchedRuleLabel,
    };
  });
}

export function sanitizeSpreadsheetCell(value: string): string {
  const str = String(value ?? '');
  if (/^[=+\-@\t\r]/.test(str)) {
    return `'${str}`;
  }
  return str;
}

export function formatDateId(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '-';
  return new Intl.DateTimeFormat('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  }).format(date);
}

export function formatTimeId(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '--:--';
  return new Intl.DateTimeFormat('id-ID', {
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  }).format(date);
}

export function formatFullDateTimeId(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '-';
  return new Intl.DateTimeFormat('id-ID', {
    weekday: 'short',
    day: '2-digit',
    month: 'long',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  }).format(date);
}
