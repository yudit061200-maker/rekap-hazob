import MsgReader, { FieldsData } from '@kenjiuno/msgreader';
import {
  HazardType,
  HocRecord,
  HocSource,
  HocStatus,
  RiskLevel,
  SenderCategoryRule,
} from '../types/hoc';

export const HAZARD_TYPES: HazardType[] = [
  'Kondisi Tidak Aman (KTA)',
  'Tindakan Tidak Aman (TTA)',
  'Near Miss',
  'APD / PPE',
  'Housekeeping',
  'Kelistrikan',
  'Bekerja di Ketinggian',
  'Peralatan & Alat Berat',
  'Lingkungan',
  'Lainnya',
];

export const RISK_LEVELS: RiskLevel[] = ['Tinggi', 'Sedang', 'Rendah'];
export const HOC_STATUSES: HocStatus[] = ['Open', 'In Progress', 'Closed'];

export const DEFAULT_SENDER_CATEGORY = 'Umum / Lainnya';

export const DEFAULT_HOC_FILTER_KEYWORDS: string[] = [
  'hazard',
  'hoc',
  'observation card',
  'safety observation',
  'observasi bahaya',
  'kartu observasi',
  'temuan bahaya',
  'kta',
  'tta',
  'unsafe condition',
  'unsafe action',
  'unsafe act',
  'kondisi tidak aman',
  'tindakan tidak aman',
  'near miss',
  'hampir celaka',
  'laporan k3',
  'temuan k3',
];

export const DEFAULT_SENDER_CATEGORY_RULES: SenderCategoryRule[] = [
  {
    id: 'dept-hse',
    category: 'HSE / SHE',
    domains: [],
    keywords: ['hse', 'she', 'k3', 'safety', 'ohs', 'environment', 'lingkungan'],
    accentHex: '#15803D',
  },
  {
    id: 'dept-ops',
    category: 'Produksi & Operasi',
    domains: [],
    keywords: [
      'produksi',
      'production',
      'operasi',
      'operation',
      'plant',
      'pit',
      'mining',
      'line',
      'shift',
      'operator',
    ],
    accentHex: '#0F4C81',
  },
  {
    id: 'dept-maint',
    category: 'Maintenance & Engineering',
    domains: [],
    keywords: [
      'maintenance',
      'teknik',
      'engineering',
      'mekanik',
      'elektrik',
      'electrical',
      'workshop',
      'utility',
      'reliability',
    ],
    accentHex: '#B45309',
  },
  {
    id: 'dept-log',
    category: 'Gudang & Logistik',
    domains: [],
    keywords: [
      'warehouse',
      'gudang',
      'logistik',
      'logistics',
      'supply',
      'transport',
      'armada',
      'fleet',
      'pengiriman',
    ],
    accentHex: '#0369A1',
  },
  {
    id: 'dept-contractor',
    category: 'Kontraktor / Vendor',
    domains: [],
    keywords: ['kontraktor', 'contractor', 'subkon', 'vendor', 'mitra', 'partner', 'eksternal'],
    accentHex: '#7C3AED',
  },
  {
    id: 'dept-ga',
    category: 'GA & Fasilitas',
    domains: [],
    keywords: ['general affair', 'ga@', 'facility', 'fasilitas', 'security', 'keamanan', 'kantor', 'office', 'hr'],
    accentHex: '#475569',
  },
];

export function cleanPlainText(input: string): string {
  if (!input) return '';
  return input
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<(br|\/p|\/div|\/li|\/tr|\/h[1-6])[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/&#x27;/gi, "'")
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function detectHocEmail(
  subject: string,
  bodyText: string,
  keywords: string[]
): { isHoc: boolean; matchedKeyword?: string } {
  const combined = `${subject}\n${bodyText.slice(0, 1200)}`.toLowerCase();
  for (const rawKw of keywords) {
    const kw = rawKw.trim().toLowerCase();
    if (!kw) continue;
    if (kw.length <= 3) {
      const re = new RegExp(`\\b${kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i');
      if (re.test(combined)) {
        return { isHoc: true, matchedKeyword: kw.toUpperCase() };
      }
    } else if (combined.includes(kw)) {
      return { isHoc: true, matchedKeyword: rawKw.trim() };
    }
  }
  return { isHoc: false };
}

function extractLabeledField(text: string, labels: string[]): string {
  const lines = text.split('\n');
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) continue;
    for (const label of labels) {
      const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(`^(?:[-*•]\\s*)?${escaped}\\s*[:=-]\\s*(.*)$`, 'i');
      const match = line.match(regex);
      if (match) {
        const inlineVal = (match[1] || '').trim();
        if (inlineVal) return inlineVal;
        const nextLine = (lines[i + 1] || '').trim();
        if (nextLine && !/^[A-Za-z\s/()]+:\s*/.test(nextLine)) {
          return nextLine;
        }
      }
    }
  }
  return '';
}

function extractMultilineSection(text: string, labels: string[]): string {
  const lines = text.split('\n');
  const stopPattern =
    /^(?:[-*•]\s*)?(lokasi|location|area|site|tempat|departemen|department|divisi|perusahaan|kontraktor|pelapor|observer|nama|tanggal|date|jenis bahaya|kategori bahaya|hazard type|tingkat risiko|risk level|risiko|tindakan|rekomendasi|corrective|immediate|pic|penanggung jawab|status|lampiran|terima kasih|regards|salam)\s*[:=-]/i;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    for (const label of labels) {
      const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(`^(?:[-*•]\\s*)?${escaped}\\s*[:=-]\\s*(.*)$`, 'i');
      const match = line.match(regex);
      if (match) {
        const collected: string[] = [];
        if (match[1]?.trim()) collected.push(match[1].trim());
        for (let j = i + 1; j < Math.min(i + 6, lines.length); j++) {
          const candidate = lines[j].trim();
          if (!candidate) {
            if (collected.length > 0) break;
            continue;
          }
          if (stopPattern.test(candidate)) break;
          collected.push(candidate);
        }
        return collected.join(' ').trim();
      }
    }
  }
  return '';
}

export function classifySenderCategory(
  explicitDept: string,
  senderName: string,
  senderEmail: string,
  subject: string,
  rules: SenderCategoryRule[]
): string {
  const domain = (senderEmail.split('@')[1] || '').toLowerCase();
  const hay = `${explicitDept} ${senderName} ${senderEmail} ${subject}`.toLowerCase();

  for (const rule of rules) {
    for (const d of rule.domains) {
      const cleanD = d.trim().toLowerCase().replace(/^@/, '');
      if (cleanD && (domain === cleanD || domain.endsWith(`.${cleanD}`))) {
        return rule.category;
      }
    }
  }

  for (const rule of rules) {
    for (const kw of rule.keywords) {
      const cleanKw = kw.trim().toLowerCase();
      if (cleanKw && hay.includes(cleanKw)) {
        return rule.category;
      }
    }
  }

  if (explicitDept.trim()) {
    return explicitDept.trim();
  }

  return DEFAULT_SENDER_CATEGORY;
}

export function inferHazardType(rawField: string, subject: string, bodyText: string): HazardType {
  const hay = `${rawField} ${subject} ${bodyText.slice(0, 800)}`.toLowerCase();

  if (/\bnear\s*miss\b|hampir\s*celaka|nyaris/.test(hay)) return 'Near Miss';
  if (/listrik|kelistrikan|electrical|kabel\s*terkelupas|panel\s*listrik|korslet|grounding|loto/.test(hay)) {
    return 'Kelistrikan';
  }
  if (/ketinggian|working\s*at\s*height|scaffolding|perancah|body\s*harness|tangga|atap/.test(hay)) {
    return 'Bekerja di Ketinggian';
  }
  if (/\bapd\b|\bppe\b|helm|sepatu\s*safety|sarung\s*tangan|kacamata\s*safety|masker|earplug/.test(hay)) {
    return 'APD / PPE';
  }
  if (/housekeeping|berserakan|tumpahan\s*air|sampah|berantakan|licin|jalur\s*terhalang/.test(hay)) {
    return 'Housekeeping';
  }
  if (/tumpahan\s*oli|limbah|b3|pencemaran|lingkungan|environment|spill|kebocoran\s*bahan/.test(hay)) {
    return 'Lingkungan';
  }
  if (/alat\s*berat|forklift|crane|excavator|kendaraan|mesin|guarding|pelindung\s*mesin|lifting/.test(hay)) {
    return 'Peralatan & Alat Berat';
  }
  if (/\btta\b|unsafe\s*act|unsafe\s*action|tindakan\s*tidak\s*aman|perilaku\s*tidak\s*aman/.test(hay)) {
    return 'Tindakan Tidak Aman (TTA)';
  }
  if (/\bkta\b|unsafe\s*condition|kondisi\s*tidak\s*aman/.test(hay)) {
    return 'Kondisi Tidak Aman (KTA)';
  }

  return 'Kondisi Tidak Aman (KTA)';
}

export function inferRiskLevel(rawField: string, subject: string, bodyText: string): RiskLevel {
  const raw = rawField.toLowerCase();
  if (/tinggi|high|kritis|critical|ekstrem|extreme|merah|red|major/.test(raw)) return 'Tinggi';
  if (/rendah|low|minor|hijau|green/.test(raw)) return 'Rendah';
  if (/sedang|medium|moderate|kuning|amber|yellow/.test(raw)) return 'Sedang';

  const combined = `${subject} ${bodyText.slice(0, 800)}`.toLowerCase();
  if (
    /tinggi|high\s*risk|kritis|critical|kebakaran|ledakan|tersengat|listrik\s*terbuka|jatuh\s*dari\s*ketinggian|tanpa\s*harness|near\s*miss|fatal/.test(
      combined
    )
  ) {
    return 'Tinggi';
  }
  if (/rendah|low\s*risk|minor|ringan|housekeeping/.test(combined)) {
    return 'Rendah';
  }
  return 'Sedang';
}

export function inferStatus(rawField: string, bodyText: string): HocStatus {
  const combined = `${rawField} ${bodyText.slice(0, 600)}`.toLowerCase();
  if (/\bclosed\b|selesai|sudah\s*diperbaiki|tuntas|done/.test(combined)) return 'Closed';
  if (/in\s*progress|proses|sedang\s*ditindaklanjuti|on\s*progress/.test(combined)) {
    return 'In Progress';
  }
  return 'Open';
}

function normalizeObservationDate(rawDate: string, fallbackIso: string): string {
  if (rawDate) {
    const idMatch = rawDate.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
    if (idMatch) {
      const dd = idMatch[1].padStart(2, '0');
      const mm = idMatch[2].padStart(2, '0');
      const yyyy = idMatch[3];
      return `${yyyy}-${mm}-${dd}`;
    }
    const parsed = new Date(rawDate);
    if (!Number.isNaN(parsed.getTime())) {
      return parsed.toISOString().slice(0, 10);
    }
  }
  const fb = new Date(fallbackIso);
  return Number.isNaN(fb.getTime())
    ? new Date().toISOString().slice(0, 10)
    : fb.toISOString().slice(0, 10);
}

function buildFallbackDescription(bodyText: string, subject: string): string {
  const lines = bodyText
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => {
      if (!l) return false;
      if (/^(halo|hai|hi|dear|yth|selamat\s+(pagi|siang|sore|malam)|regards|terima kasih)/i.test(l)) {
        return false;
      }
      return true;
    });
  const text = (lines.join(' — ') || subject).replace(/\s+/g, ' ').trim();
  return text.length > 260 ? `${text.slice(0, 257).trimEnd()}...` : text;
}

export function extractHocFromEmail(params: {
  id: string;
  receivedAt: string;
  senderName: string;
  senderEmail: string;
  subject: string;
  bodyText: string;
  hasAttachments: boolean;
  attachmentNames: string[];
  source: HocSource;
  senderRules: SenderCategoryRule[];
  explicitDeptHint?: string;
  matchedHocKeyword?: string;
}): HocRecord {
  const cleanBody = cleanPlainText(params.bodyText);

  const explicitReporter = extractLabeledField(cleanBody, [
    'Nama Pelapor',
    'Pelapor',
    'Observer',
    'Observer Name',
    'Dilaporkan Oleh',
    'Reported By',
    'Submitted By',
    'Nama',
  ]);
  const explicitDept =
    extractLabeledField(cleanBody, [
      'Departemen',
      'Department',
      'Divisi',
      'Division',
      'Kategori Pengirim',
      'Perusahaan',
      'Kontraktor',
      'Contractor',
      'Company',
      'Unit Kerja',
      'Section',
      'Bagian',
    ]) ||
    params.explicitDeptHint ||
    '';
  const explicitLocation = extractLabeledField(cleanBody, [
    'Lokasi Temuan',
    'Lokasi Bahaya',
    'Lokasi',
    'Location',
    'Area Temuan',
    'Area',
    'Site',
    'Tempat',
    'Work Area',
  ]);
  const explicitObsDate = extractLabeledField(cleanBody, [
    'Tanggal Observasi',
    'Tanggal Temuan',
    'Tanggal Kejadian',
    'Observation Date',
    'Date of Observation',
    'Tanggal',
  ]);
  const explicitHazardType = extractLabeledField(cleanBody, [
    'Jenis Bahaya',
    'Kategori Bahaya',
    'Tipe Bahaya',
    'Tipe Temuan',
    'Hazard Type',
    'Hazard Category',
    'Observation Type',
    'Klasifikasi',
  ]);
  const explicitRisk = extractLabeledField(cleanBody, [
    'Tingkat Risiko',
    'Risk Level',
    'Level Risiko',
    'Potensi Risiko',
    'Risiko',
    'Severity',
    'Prioritas',
  ]);
  const explicitDescription = extractMultilineSection(cleanBody, [
    'Deskripsi Bahaya',
    'Deskripsi Temuan',
    'Uraian Bahaya',
    'Uraian Temuan',
    'Temuan Bahaya',
    'Hazard Description',
    'Description',
    'Detail Temuan',
    'Kondisi / Tindakan',
    'Observasi',
    'Temuan',
  ]);
  const explicitAction = extractMultilineSection(cleanBody, [
    'Tindakan Perbaikan',
    'Tindakan Langsung',
    'Tindakan Sementara',
    'Rekomendasi Perbaikan',
    'Rekomendasi',
    'Immediate Action',
    'Corrective Action',
    'Action Taken',
    'Saran Perbaikan',
    'Tindak Lanjut',
  ]);
  const explicitPic = extractLabeledField(cleanBody, [
    'PIC',
    'Penanggung Jawab',
    'Action Owner',
    'Assigned To',
    'Ditujukan Kepada',
  ]);
  const explicitStatus = extractLabeledField(cleanBody, ['Status', 'Status Tindak Lanjut']);

  const reporterName = explicitReporter || params.senderName || 'Pelapor Tidak Diketahui';
  const senderCategory = classifySenderCategory(
    explicitDept,
    reporterName,
    params.senderEmail,
    params.subject,
    params.senderRules
  );

  return {
    id: params.id,
    receivedAt: params.receivedAt,
    observationDate: normalizeObservationDate(explicitObsDate, params.receivedAt),
    senderCategory,
    reporterName,
    reporterEmail: params.senderEmail,
    subject: params.subject || '(Tanpa Subjek)',
    location: explicitLocation || '-',
    hazardType: inferHazardType(explicitHazardType, params.subject, cleanBody),
    riskLevel: inferRiskLevel(explicitRisk, params.subject, cleanBody),
    hazardDescription: explicitDescription || buildFallbackDescription(cleanBody, params.subject),
    correctiveAction: explicitAction || '-',
    pic: explicitPic || '-',
    status: inferStatus(explicitStatus, cleanBody),
    hasAttachments: params.hasAttachments,
    attachmentNames: params.attachmentNames,
    rawEmailBody: cleanBody,
    source: params.source,
    matchedHocKeyword: params.matchedHocKeyword,
  };
}

// --- Native Microsoft Outlook .MSG (CFBF/OLE2) Parser ---

function extractRawEmailFromMsgFields(
  fields: FieldsData,
  fileName: string,
  fallbackTimestampMs: number
) {
  const headersMap = fields.headers ? parseMimeHeaders(fields.headers) : {};
  const headerFrom = headersMap['from'] ? parseAddress(headersMap['from']) : null;

  const candidateEmail =
    fields.senderSmtpAddress ||
    fields.sentRepresentingSmtpAddress ||
    fields.creatorSMTPAddress ||
    (fields.senderEmail && fields.senderEmail.includes('@') ? fields.senderEmail : '') ||
    headerFrom?.email ||
    '';

  const senderName =
    fields.senderName ||
    headerFrom?.name ||
    (candidateEmail ? candidateEmail.split('@')[0] : 'Pelapor Outlook');

  const subject =
    fields.subject ||
    fields.normalizedSubject ||
    (headersMap['subject'] ? decodeRfc2047Header(headersMap['subject']) : '') ||
    fileName.replace(/\.msg$/i, '') ||
    '(Tanpa Subjek)';

  const rawDateCandidate =
    fields.messageDeliveryTime ||
    fields.clientSubmitTime ||
    fields.creationTime ||
    headersMap['date'] ||
    '';
  const parsedDate = rawDateCandidate ? new Date(rawDateCandidate) : new Date(fallbackTimestampMs);
  const receivedAt = Number.isNaN(parsedDate.getTime())
    ? new Date(fallbackTimestampMs).toISOString()
    : parsedDate.toISOString();

  let htmlDecoded = '';
  if (fields.bodyHtml) {
    htmlDecoded = fields.bodyHtml;
  } else if (fields.html && fields.html.length > 0) {
    try {
      htmlDecoded = new TextDecoder('utf-8', { fatal: false }).decode(fields.html);
    } catch {
      htmlDecoded = '';
    }
  }

  const bodyText = cleanPlainText(fields.body || htmlDecoded || fields.preview || '');

  const visibleAttachments = (fields.attachments || []).filter(
    (att) => !att.attachmentHidden && !att.innerMsgContent
  );
  const attachmentNames = visibleAttachments
    .map((att) => att.fileName || att.fileNameShort || att.name || '')
    .filter(Boolean);

  const idSeed = fields.messageId || `${fileName}-${receivedAt}-${candidateEmail}-${subject}`;

  return {
    id: `msg-${hashString(idSeed)}`,
    receivedAt,
    senderName,
    senderEmail: candidateEmail,
    subject,
    bodyText,
    hasAttachments: attachmentNames.length > 0,
    attachmentNames,
    explicitDeptHint: fields.departmentName || fields.companyName || '',
  };
}

async function parseMsgFile(
  file: File,
  senderRules: SenderCategoryRule[],
  hocKeywords: string[],
  onlyHocEmails: boolean
): Promise<{ records: HocRecord[]; skippedNonHoc: number }> {
  const buffer = await file.arrayBuffer();
  const reader = new MsgReader(buffer);
  const data = reader.getFileData();

  if (data.error) {
    throw new Error(data.error);
  }

  const records: HocRecord[] = [];
  let skippedNonHoc = 0;

  // Check if this .msg is a container email carrying multiple embedded .msg HOC emails as attachments
  const embeddedMsgs = (data.attachments || []).filter(
    (att) => att.innerMsgContent && att.innerMsgContentFields
  );

  if (embeddedMsgs.length > 0 && !(data.body && data.body.trim().length > 80)) {
    for (let i = 0; i < embeddedMsgs.length; i++) {
      const inner = embeddedMsgs[i].innerMsgContentFields!;
      const raw = extractRawEmailFromMsgFields(
        inner,
        embeddedMsgs[i].fileName || `${file.name}-lampiran-${i + 1}.msg`,
        file.lastModified || Date.now()
      );
      const detection = detectHocEmail(raw.subject, raw.bodyText, hocKeywords);
      if (onlyHocEmails && !detection.isHoc) {
        skippedNonHoc += 1;
        continue;
      }
      records.push(
        extractHocFromEmail({
          ...raw,
          source: 'msg_file',
          senderRules,
          matchedHocKeyword: detection.matchedKeyword || 'Outlook .msg',
        })
      );
    }
    return { records, skippedNonHoc };
  }

  const raw = extractRawEmailFromMsgFields(data, file.name, file.lastModified || Date.now());
  const detection = detectHocEmail(raw.subject, raw.bodyText, hocKeywords);
  if (onlyHocEmails && !detection.isHoc) {
    return { records: [], skippedNonHoc: 1 };
  }

  records.push(
    extractHocFromEmail({
      ...raw,
      source: 'msg_file',
      senderRules,
      matchedHocKeyword: detection.matchedKeyword || 'Outlook .msg',
    })
  );

  return { records, skippedNonHoc };
}

// --- MIME / EML / MBOX / CSV / Direct Outlook Drag Parsing ---

function decodeQuotedPrintable(input: string): string {
  const cleaned = input.replace(/=\r?\n/g, '');
  const bytes: number[] = [];
  for (let i = 0; i < cleaned.length; i++) {
    if (cleaned[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(cleaned.slice(i + 1, i + 3))) {
      bytes.push(parseInt(cleaned.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(cleaned.charCodeAt(i) & 0xff);
    }
  }
  try {
    return new TextDecoder('utf-8', { fatal: false }).decode(new Uint8Array(bytes));
  } catch {
    return cleaned;
  }
}

function decodeBase64Utf8(input: string): string {
  const stripped = input.replace(/\s+/g, '');
  try {
    const binary = atob(stripped);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  } catch {
    return input;
  }
}

function decodeRfc2047Header(headerValue: string): string {
  if (!headerValue) return '';
  return headerValue.replace(/=\?([^?]+)\?([BQ])\?([^?]+)\?=/gi, (_m, _c, encoding, encodedText) => {
    const enc = String(encoding).toUpperCase();
    if (enc === 'B') return decodeBase64Utf8(encodedText);
    if (enc === 'Q') return decodeQuotedPrintable(encodedText.replace(/_/g, ' '));
    return encodedText;
  });
}

function parseAddress(raw: string): { name: string; email: string } {
  const decoded = decodeRfc2047Header(raw || '').trim();
  const angleMatch = decoded.match(/^(?:"?([^"<]*?)"?\s*)?<([^>\s]+@[^>\s]+)>/);
  if (angleMatch) {
    const email = angleMatch[2].trim();
    const name = (angleMatch[1] || '').trim() || email.split('@')[0];
    return { name, email };
  }
  const bareMatch = decoded.match(/([^\s,<>]+@[^\s,<>]+)/);
  if (bareMatch) {
    const email = bareMatch[1].trim();
    const name = decoded.replace(email, '').replace(/[()"<>]/g, '').trim() || email.split('@')[0];
    return { name, email };
  }
  return { name: decoded || 'Pelapor', email: '' };
}

function parseMimeHeaders(headerBlock: string): Record<string, string> {
  const unfolded = headerBlock.replace(/\r?\n[ \t]+/g, ' ');
  const headers: Record<string, string> = {};
  for (const line of unfolded.split(/\r?\n/)) {
    const colonIdx = line.indexOf(':');
    if (colonIdx <= 0) continue;
    const key = line.slice(0, colonIdx).trim().toLowerCase();
    const val = line.slice(colonIdx + 1).trim();
    if (!headers[key]) headers[key] = val;
  }
  return headers;
}

function decodePartBody(body: string, encoding: string): string {
  if (encoding.includes('quoted-printable')) return decodeQuotedPrintable(body);
  if (encoding.includes('base64')) return decodeBase64Utf8(body);
  return body;
}

function extractMimeParts(
  headers: Record<string, string>,
  rawBody: string
): { plainText: string; htmlText: string; attachmentNames: string[] } {
  const contentType = headers['content-type'] || 'text/plain';
  const encoding = (headers['content-transfer-encoding'] || '').toLowerCase();
  const boundaryMatch = contentType.match(/boundary="?([^";\s]+)"?/i);

  if (boundaryMatch) {
    const boundary = boundaryMatch[1];
    const parts = rawBody.split(
      new RegExp(`--${boundary.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?:--)?`)
    );
    let plainText = '';
    let htmlText = '';
    const attachmentNames: string[] = [];

    for (const part of parts.slice(1)) {
      const trimmed = part.replace(/^\r?\n/, '');
      if (!trimmed || trimmed.startsWith('--')) continue;
      const splitIdx = trimmed.search(/\r?\n\r?\n/);
      if (splitIdx === -1) continue;
      const partHeaders = parseMimeHeaders(trimmed.slice(0, splitIdx));
      const partBody = trimmed.slice(splitIdx).replace(/^\r?\n\r?\n/, '');
      const partType = (partHeaders['content-type'] || '').toLowerCase();
      const disposition = partHeaders['content-disposition'] || '';

      const filenameMatch =
        disposition.match(/filename="?([^";\r\n]+)"?/i) ||
        partType.match(/name="?([^";\r\n]+)"?/i);

      if (disposition.toLowerCase().includes('attachment') || (filenameMatch && !partType.includes('text/'))) {
        if (filenameMatch) attachmentNames.push(decodeRfc2047Header(filenameMatch[1].trim()));
        continue;
      }

      if (partType.includes('multipart/')) {
        const nested = extractMimeParts(partHeaders, partBody);
        if (!plainText && nested.plainText) plainText = nested.plainText;
        if (!htmlText && nested.htmlText) htmlText = nested.htmlText;
        attachmentNames.push(...nested.attachmentNames);
      } else if (partType.includes('text/plain') && !plainText) {
        plainText = decodePartBody(
          partBody,
          (partHeaders['content-transfer-encoding'] || '').toLowerCase()
        );
      } else if (partType.includes('text/html') && !htmlText) {
        htmlText = decodePartBody(
          partBody,
          (partHeaders['content-transfer-encoding'] || '').toLowerCase()
        );
      }
    }

    return { plainText, htmlText, attachmentNames };
  }

  const decoded = decodePartBody(rawBody, encoding);
  if (contentType.toLowerCase().includes('text/html')) {
    return { plainText: '', htmlText: decoded, attachmentNames: [] };
  }
  return { plainText: decoded, htmlText: '', attachmentNames: [] };
}

function hashString(str: string): string {
  let hash = 2166136261;
  for (let i = 0; i < str.length; i++) {
    hash ^= str.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

function parseRawEmlToRawEmail(rawText: string, fileName: string) {
  const splitIdx = rawText.search(/\r?\n\r?\n/);
  const headerPart = splitIdx === -1 ? rawText : rawText.slice(0, splitIdx);
  const bodyPart = splitIdx === -1 ? '' : rawText.slice(splitIdx).replace(/^\r?\n\r?\n/, '');
  const headers = parseMimeHeaders(headerPart);

  const from = parseAddress(headers['from'] || '');
  const subject = decodeRfc2047Header(headers['subject'] || '(Tanpa Subjek)');
  const parsedDate = headers['date'] ? new Date(headers['date']) : new Date();
  const receivedAt = Number.isNaN(parsedDate.getTime())
    ? new Date().toISOString()
    : parsedDate.toISOString();

  const extracted = extractMimeParts(headers, bodyPart);
  const bodyText = cleanPlainText(extracted.plainText || extracted.htmlText);
  const idSeed = headers['message-id'] || `${fileName}-${receivedAt}-${subject}`;

  return {
    id: `eml-${hashString(idSeed)}`,
    receivedAt,
    senderName: from.name,
    senderEmail: from.email,
    subject,
    bodyText,
    hasAttachments: extracted.attachmentNames.length > 0,
    attachmentNames: extracted.attachmentNames,
  };
}

function parseCsvRows(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  const normalized = text.replace(/^\uFEFF/, '');
  const firstLine = normalized.split(/\r?\n/)[0] || '';
  const useSemicolon = firstLine.includes(';') && !firstLine.includes(',');

  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i];
    const next = normalized[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if ((!useSemicolon && ch === ',') || (useSemicolon && ch === ';')) {
        row.push(field.trim());
        field = '';
      } else if (ch === '\r' && next === '\n') {
        row.push(field.trim());
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else if (ch === '\n') {
        row.push(field.trim());
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field.trim());
    rows.push(row);
  }
  return rows.filter((r) => r.some((cell) => cell.trim() !== ''));
}

// Recursively collect files when user drops multiple Outlook files OR a whole folder
export async function collectDroppedFiles(dataTransfer: DataTransfer): Promise<File[]> {
  const files: File[] = [];

  const readEntry = async (entry: FileSystemEntry): Promise<void> => {
    if (entry.isFile) {
      const fileEntry = entry as FileSystemFileEntry;
      await new Promise<void>((resolve) => {
        fileEntry.file(
          (f) => {
            files.push(f);
            resolve();
          },
          () => resolve()
        );
      });
    } else if (entry.isDirectory) {
      const dirEntry = entry as FileSystemDirectoryEntry;
      const dirReader = dirEntry.createReader();
      await new Promise<void>((resolve) => {
        const readBatch = () => {
          dirReader.readEntries(
            async (entries) => {
              if (entries.length === 0) {
                resolve();
                return;
              }
              for (const child of entries) {
                await readEntry(child);
              }
              readBatch();
            },
            () => resolve()
          );
        };
        readBatch();
      });
    }
  };

  if (dataTransfer.items && dataTransfer.items.length > 0) {
    const entries: FileSystemEntry[] = [];
    for (let i = 0; i < dataTransfer.items.length; i++) {
      const item = dataTransfer.items[i];
      if (item.kind !== 'file') continue;
      const entry =
        typeof item.webkitGetAsEntry === 'function' ? item.webkitGetAsEntry() : null;
      if (entry) {
        entries.push(entry);
      } else {
        const directFile = item.getAsFile();
        if (directFile) files.push(directFile);
      }
    }
    for (const entry of entries) {
      await readEntry(entry);
    }
  }

  if (files.length === 0 && dataTransfer.files && dataTransfer.files.length > 0) {
    return Array.from(dataTransfer.files);
  }

  return files;
}

// Handle direct Classic Outlook Desktop drag-to-browser when Windows OLE drops tab-separated headers
export function parseDirectOutlookDragPayload(
  dataTransfer: DataTransfer,
  senderRules: SenderCategoryRule[],
  hocKeywords: string[]
): { records: HocRecord[]; isHeaderOnlyDrag: boolean } {
  const plainText = (dataTransfer.getData('text/plain') || '').trim();
  const htmlText = (dataTransfer.getData('text/html') || '').trim();
  const combinedText = plainText || cleanPlainText(htmlText);

  if (!combinedText) {
    return { records: [], isHeaderOnlyDrag: false };
  }

  const lines = combinedText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  // Classic Outlook desktop drag produces TSV: "From\tSubject\tReceived\tSize\tCategories"
  if (lines.length >= 2 && lines[0].includes('\t')) {
    const headers = lines[0].split('\t').map((h) => h.trim().toLowerCase());
    const fromIdx = headers.findIndex((h) => h === 'from' || h === 'dari' || h.includes('sender'));
    const subjectIdx = headers.findIndex((h) => h === 'subject' || h === 'subjek');
    const receivedIdx = headers.findIndex(
      (h) => h === 'received' || h === 'diterima' || h === 'date' || h === 'tanggal' || h === 'sent'
    );
    const catIdx = headers.findIndex((h) => h === 'categories' || h === 'kategori');

    if (fromIdx !== -1 || subjectIdx !== -1) {
      const records: HocRecord[] = [];
      for (let i = 1; i < lines.length; i++) {
        const cols = lines[i].split('\t');
        const rawFrom = fromIdx >= 0 ? cols[fromIdx] || '' : '';
        const parsedFrom = parseAddress(rawFrom);
        const subject = (subjectIdx >= 0 ? cols[subjectIdx] : cols[0]) || '(Tanpa Subjek)';
        const rawDate = receivedIdx >= 0 ? cols[receivedIdx] || '' : '';
        const parsedDate = rawDate ? new Date(rawDate) : new Date();
        const receivedAt = Number.isNaN(parsedDate.getTime())
          ? new Date().toISOString()
          : parsedDate.toISOString();
        const deptHint = catIdx >= 0 ? cols[catIdx] || '' : '';

        records.push(
          extractHocFromEmail({
            id: `drag-${hashString(`${receivedAt}-${parsedFrom.name}-${subject}-${i}`)}`,
            receivedAt,
            senderName: parsedFrom.name,
            senderEmail: parsedFrom.email,
            subject,
            bodyText: subject,
            hasAttachments: false,
            attachmentNames: [],
            source: 'outlook_drag',
            senderRules,
            explicitDeptHint: deptHint,
            matchedHocKeyword: 'Seret Langsung Outlook',
          })
        );
      }

      if (records.length > 0) {
        return { records, isHeaderOnlyDrag: true };
      }
    }
  }

  // Otherwise treat dropped text as full email content
  const pasted = parsePastedHocEmail(combinedText, senderRules, hocKeywords);
  return { records: pasted, isHeaderOnlyDrag: false };
}

export async function parseUploadedHocFiles(
  files: FileList | File[],
  senderRules: SenderCategoryRule[],
  hocKeywords: string[],
  onlyHocEmails: boolean,
  onProgress?: (processed: number, total: number) => void
): Promise<{ records: HocRecord[]; skippedNonHoc: number; errors: string[] }> {
  const fileList = Array.from(files);
  const records: HocRecord[] = [];
  const errors: string[] = [];
  let skippedNonHoc = 0;

  for (let idx = 0; idx < fileList.length; idx++) {
    const file = fileList[idx];
    onProgress?.(idx + 1, fileList.length);

    try {
      const ext = file.name.toLowerCase().split('.').pop() || '';

      if (ext === 'msg') {
        const parsed = await parseMsgFile(file, senderRules, hocKeywords, onlyHocEmails);
        records.push(...parsed.records);
        skippedNonHoc += parsed.skippedNonHoc;
      } else if (ext === 'eml' || ext === 'txt') {
        const text = await file.text();
        const raw = parseRawEmlToRawEmail(text, file.name);
        const detection = detectHocEmail(raw.subject, raw.bodyText, hocKeywords);
        if (onlyHocEmails && !detection.isHoc) {
          skippedNonHoc += 1;
          continue;
        }
        records.push(
          extractHocFromEmail({
            ...raw,
            source: 'eml_file',
            senderRules,
            matchedHocKeyword: detection.matchedKeyword || 'Outlook .eml',
          })
        );
      } else if (ext === 'mbox') {
        const text = await file.text();
        const chunks = text.split(/\r?\n(?=From [^\r\n]+\r?\n)/);
        chunks.forEach((chunk, chunkIdx) => {
          const cleaned = chunk.replace(/^From [^\r\n]+\r?\n/, '').trim();
          if (!cleaned) return;
          const raw = parseRawEmlToRawEmail(cleaned, `${file.name}-${chunkIdx + 1}`);
          const detection = detectHocEmail(raw.subject, raw.bodyText, hocKeywords);
          if (onlyHocEmails && !detection.isHoc) {
            skippedNonHoc += 1;
            return;
          }
          records.push(
            extractHocFromEmail({
              ...raw,
              source: 'mbox_file',
              senderRules,
              matchedHocKeyword: detection.matchedKeyword || 'Arsip .mbox',
            })
          );
        });
      } else if (ext === 'csv') {
        const text = await file.text();
        const rows = parseCsvRows(text);
        if (rows.length < 2) {
          errors.push(`${file.name}: File CSV kosong atau tidak memiliki baris data.`);
          continue;
        }
        const headers = rows[0].map((h) => h.toLowerCase().trim());
        const findCol = (candidates: string[]) => {
          for (const c of candidates) {
            const foundIdx = headers.findIndex((h) => h === c || h.includes(c));
            if (foundIdx !== -1) return foundIdx;
          }
          return -1;
        };

        const subjectIdx = findCol(['subject', 'subjek', 'judul']);
        const bodyIdx = findCol(['body', 'isi', 'deskripsi', 'hazard description', 'temuan', 'message']);
        const fromNameIdx = findCol([
          'from: (name)',
          'from name',
          'nama pelapor',
          'pelapor',
          'observer',
          'sender name',
        ]);
        const fromAddrIdx = findCol([
          'from: (address)',
          'from address',
          'email pelapor',
          'email pengirim',
          'from',
        ]);
        const dateIdx = findCol(['received', 'tanggal masuk', 'date', 'tanggal', 'sent']);
        const deptIdx = findCol(['departemen', 'department', 'kategori pengirim', 'divisi', 'kontraktor']);
        const locIdx = findCol(['lokasi', 'location', 'area', 'site']);
        const typeIdx = findCol(['jenis bahaya', 'hazard type', 'kategori bahaya']);
        const riskIdx = findCol(['tingkat risiko', 'risk level', 'risiko']);
        const actionIdx = findCol(['tindakan', 'corrective action', 'rekomendasi']);
        const picIdx = findCol(['pic', 'penanggung jawab']);
        const statusIdx = findCol(['status']);

        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          const subject = (subjectIdx >= 0 ? r[subjectIdx] : '') || 'Hazard Observation Card';
          const rawBody = bodyIdx >= 0 ? r[bodyIdx] || '' : '';
          const rawFromAddr = fromAddrIdx >= 0 ? r[fromAddrIdx] || '' : '';
          const rawFromName = fromNameIdx >= 0 ? r[fromNameIdx] || '' : '';
          const parsedAddr = parseAddress(
            rawFromAddr.includes('@') ? rawFromAddr : `${rawFromName} <${rawFromAddr}>`
          );
          const senderName = rawFromName || parsedAddr.name;
          const senderEmail = parsedAddr.email || (rawFromAddr.includes('@') ? rawFromAddr : '');
          const rawDate = dateIdx >= 0 ? r[dateIdx] : '';
          const parsedDate = rawDate ? new Date(rawDate) : new Date();
          const receivedAt = Number.isNaN(parsedDate.getTime())
            ? new Date().toISOString()
            : parsedDate.toISOString();

          const syntheticLines: string[] = [];
          if (deptIdx >= 0 && r[deptIdx]) syntheticLines.push(`Departemen: ${r[deptIdx]}`);
          if (locIdx >= 0 && r[locIdx]) syntheticLines.push(`Lokasi: ${r[locIdx]}`);
          if (typeIdx >= 0 && r[typeIdx]) syntheticLines.push(`Jenis Bahaya: ${r[typeIdx]}`);
          if (riskIdx >= 0 && r[riskIdx]) syntheticLines.push(`Tingkat Risiko: ${r[riskIdx]}`);
          if (actionIdx >= 0 && r[actionIdx]) syntheticLines.push(`Tindakan Perbaikan: ${r[actionIdx]}`);
          if (picIdx >= 0 && r[picIdx]) syntheticLines.push(`PIC: ${r[picIdx]}`);
          if (statusIdx >= 0 && r[statusIdx]) syntheticLines.push(`Status: ${r[statusIdx]}`);
          const combinedBody = [...syntheticLines, rawBody].filter(Boolean).join('\n');

          const detection = detectHocEmail(subject, combinedBody, hocKeywords);
          if (onlyHocEmails && !detection.isHoc && locIdx === -1 && typeIdx === -1) {
            skippedNonHoc += 1;
            continue;
          }

          records.push(
            extractHocFromEmail({
              id: `csv-${hashString(`${file.name}-${i}-${receivedAt}-${senderEmail}-${subject}`)}`,
              receivedAt,
              senderName,
              senderEmail,
              subject,
              bodyText: combinedBody,
              hasAttachments: false,
              attachmentNames: [],
              source: 'csv_file',
              senderRules,
              matchedHocKeyword: detection.matchedKeyword || 'CSV HOC',
            })
          );
        }
      } else {
        errors.push(
          `${file.name}: Format .${ext} tidak didukung. Seret file .msg, .eml, .csv, atau .mbox dari Outlook.`
        );
      }
    } catch {
      errors.push(`${file.name}: Gagal membaca file email Outlook.`);
    }
  }

  return { records, skippedNonHoc, errors };
}

export function parsePastedHocEmail(
  rawText: string,
  senderRules: SenderCategoryRule[],
  hocKeywords: string[]
): HocRecord[] {
  const trimmed = rawText.trim();
  if (!trimmed) return [];

  const blocks = trimmed
    .split(/\r?\n\s*---+\s*\r?\n/)
    .map((b) => b.trim())
    .filter(Boolean);

  return blocks.map((block, index) => {
    const fromLine = extractLabeledField(block, ['From', 'Dari', 'Pengirim']);
    const subjectLine = extractLabeledField(block, ['Subject', 'Subjek']);
    const dateLine = extractLabeledField(block, ['Sent', 'Date', 'Dikirim', 'Tanggal Masuk']);
    const parsedFrom = parseAddress(fromLine);
    const parsedDate = dateLine ? new Date(dateLine) : new Date();
    const receivedAt = Number.isNaN(parsedDate.getTime())
      ? new Date().toISOString()
      : parsedDate.toISOString();

    const subject = subjectLine || 'Hazard Observation Card';
    const detection = detectHocEmail(subject, block, hocKeywords);

    return extractHocFromEmail({
      id: `paste-${hashString(`${Date.now()}-${index}-${block.slice(0, 120)}`)}`,
      receivedAt,
      senderName: fromLine ? parsedFrom.name : 'Pelapor Email',
      senderEmail: parsedFrom.email,
      subject,
      bodyText: block,
      hasAttachments: false,
      attachmentNames: [],
      source: 'pasted_email',
      senderRules,
      matchedHocKeyword: detection.matchedKeyword || 'Tempel Email',
    });
  });
}

export function downloadHocCsvTemplate(): void {
  const headers = [
    'Subject',
    'From: (Name)',
    'From: (Address)',
    'Received',
    'Departemen',
    'Lokasi',
    'Jenis Bahaya',
    'Tingkat Risiko',
    'Body',
    'Tindakan Perbaikan',
    'PIC',
    'Status',
  ];
  const csv = `\uFEFF${headers.join(',')}\n`;
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'template-rekap-hoc-outlook.csv';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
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
