import { CategoryRule, EmailRecord } from '../types/email';
import { buildAutoSummary, categorizeEmail, cleanPlainText, extractDomain } from './categorizer';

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
  return headerValue.replace(/=\?([^?]+)\?([BQ])\?([^?]+)\?=/gi, (_match, _charset, encoding, encodedText) => {
    const enc = String(encoding).toUpperCase();
    if (enc === 'B') {
      return decodeBase64Utf8(encodedText);
    }
    if (enc === 'Q') {
      return decodeQuotedPrintable(encodedText.replace(/_/g, ' '));
    }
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
  return { name: decoded || 'Pengirim Tidak Diketahui', email: '' };
}

function parseMimeHeaders(headerBlock: string): Record<string, string> {
  const unfolded = headerBlock.replace(/\r?\n[ \t]+/g, ' ');
  const headers: Record<string, string> = {};
  for (const line of unfolded.split(/\r?\n/)) {
    const colonIdx = line.indexOf(':');
    if (colonIdx <= 0) continue;
    const key = line.slice(0, colonIdx).trim().toLowerCase();
    const val = line.slice(colonIdx + 1).trim();
    if (!headers[key]) {
      headers[key] = val;
    }
  }
  return headers;
}

function extractBodyAndAttachments(
  headers: Record<string, string>,
  rawBody: string
): { plainText: string; htmlText: string; attachmentNames: string[] } {
  const contentType = headers['content-type'] || 'text/plain';
  const encoding = (headers['content-transfer-encoding'] || '').toLowerCase();
  const boundaryMatch = contentType.match(/boundary="?([^";\s]+)"?/i);

  if (boundaryMatch) {
    const boundary = boundaryMatch[1];
    const parts = rawBody.split(new RegExp(`--${boundary.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?:--)?`));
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
        if (filenameMatch) {
          attachmentNames.push(decodeRfc2047Header(filenameMatch[1].trim()));
        }
        continue;
      }

      if (partType.includes('multipart/')) {
        const nested = extractBodyAndAttachments(partHeaders, partBody);
        if (!plainText && nested.plainText) plainText = nested.plainText;
        if (!htmlText && nested.htmlText) htmlText = nested.htmlText;
        attachmentNames.push(...nested.attachmentNames);
      } else if (partType.includes('text/plain') && !plainText) {
        const partEnc = (partHeaders['content-transfer-encoding'] || '').toLowerCase();
        plainText = decodePartBody(partBody, partEnc);
      } else if (partType.includes('text/html') && !htmlText) {
        const partEnc = (partHeaders['content-transfer-encoding'] || '').toLowerCase();
        htmlText = decodePartBody(partBody, partEnc);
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

function decodePartBody(body: string, encoding: string): string {
  if (encoding.includes('quoted-printable')) {
    return decodeQuotedPrintable(body);
  }
  if (encoding.includes('base64')) {
    return decodeBase64Utf8(body);
  }
  return body;
}

export function parseEmlContent(
  rawText: string,
  fileName: string,
  rules: CategoryRule[],
  source: 'eml_file' | 'mbox_file' = 'eml_file'
): EmailRecord {
  const splitIdx = rawText.search(/\r?\n\r?\n/);
  const headerPart = splitIdx === -1 ? rawText : rawText.slice(0, splitIdx);
  const bodyPart = splitIdx === -1 ? '' : rawText.slice(splitIdx).replace(/^\r?\n\r?\n/, '');
  const headers = parseMimeHeaders(headerPart);

  const from = parseAddress(headers['from'] || '');
  const to = decodeRfc2047Header(headers['to'] || '');
  const subject = decodeRfc2047Header(headers['subject'] || '(Tanpa Subjek)');
  const parsedDate = headers['date'] ? new Date(headers['date']) : new Date();
  const receivedAt = Number.isNaN(parsedDate.getTime())
    ? new Date().toISOString()
    : parsedDate.toISOString();

  const extracted = extractBodyAndAttachments(headers, bodyPart);
  const bodyText = cleanPlainText(extracted.plainText || extracted.htmlText);
  const summary = buildAutoSummary(bodyText);
  const cat = categorizeEmail(from.email, from.name, subject, rules);
  const priorityHeader = (headers['importance'] || headers['x-priority'] || '').toLowerCase();
  const importance: 'high' | 'normal' | 'low' =
    priorityHeader.includes('high') || priorityHeader.startsWith('1')
      ? 'high'
      : priorityHeader.includes('low') || priorityHeader.startsWith('5')
        ? 'low'
        : 'normal';

  const idSeed = headers['message-id'] || `${fileName}-${receivedAt}-${subject}`;
  return {
    id: `local-${hashString(idSeed)}`,
    receivedAt,
    senderName: from.name,
    senderEmail: from.email,
    senderDomain: extractDomain(from.email),
    recipients: to,
    subject,
    summary,
    bodyText,
    category: cat.category,
    categoryAutoMatched: cat.autoMatched,
    matchedRuleLabel: cat.matchedRuleLabel,
    hasAttachments: extracted.attachmentNames.length > 0,
    attachmentNames: extracted.attachmentNames,
    isRead: true,
    importance,
    folder: 'Impor Outlook',
    source,
    notes: '',
  };
}

export function parseMboxContent(rawText: string, fileName: string, rules: CategoryRule[]): EmailRecord[] {
  const chunks = rawText.split(/\r?\n(?=From [^\r\n]+\r?\n)/);
  const records: EmailRecord[] = [];
  chunks.forEach((chunk, index) => {
    const cleaned = chunk.replace(/^From [^\r\n]+\r?\n/, '').trim();
    if (!cleaned) return;
    records.push(parseEmlContent(cleaned, `${fileName}-${index + 1}`, rules, 'mbox_file'));
  });
  return records;
}

function parseCsvRows(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  const normalized = text.replace(/^\uFEFF/, '');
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
      } else if (ch === ',' || ch === ';') {
        // Support comma or semicolon delimited Outlook CSV exports (common in Indonesian Excel locales)
        if (ch === ';' && !normalized.slice(0, normalized.indexOf('\n')).includes(';')) {
          field += ch;
        } else {
          row.push(field.trim());
          field = '';
        }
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

export function parseOutlookCsv(rawText: string, fileName: string, rules: CategoryRule[]): EmailRecord[] {
  const rows = parseCsvRows(rawText);
  if (rows.length < 2) return [];

  const headerRow = rows[0].map((h) => h.toLowerCase().trim());

  const findCol = (candidates: string[]): number => {
    for (const c of candidates) {
      const idx = headerRow.findIndex((h) => h === c || h.includes(c));
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const subjectIdx = findCol(['subject', 'subjek', 'judul']);
  const bodyIdx = findCol(['body', 'isi', 'ringkasan', 'content', 'preview', 'message']);
  const fromNameIdx = findCol(['from: (name)', 'from name', 'sender name', 'nama pengirim', 'pengirim']);
  const fromAddrIdx = findCol(['from: (address)', 'from address', 'sender email', 'email pengirim', 'from', 'dari']);
  const toIdx = findCol(['to: (address)', 'to: (name)', 'to', 'penerima']);
  const dateIdx = findCol(['received', 'date', 'tanggal', 'waktu', 'sent', 'receiveddatetime']);
  const importanceIdx = findCol(['importance', 'prioritas']);
  const folderIdx = findCol(['folder', 'kategori folder']);
  const notesIdx = findCol(['notes', 'catatan']);
  const categoryIdx = findCol(['categories', 'kategori']);

  const records: EmailRecord[] = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rawFromAddr = fromAddrIdx >= 0 ? r[fromAddrIdx] || '' : '';
    const rawFromName = fromNameIdx >= 0 ? r[fromNameIdx] || '' : '';
    const parsedFrom = parseAddress(rawFromAddr.includes('@') ? rawFromAddr : `${rawFromName} <${rawFromAddr}>`);
    const senderName = rawFromName || parsedFrom.name;
    const senderEmail = parsedFrom.email || (rawFromAddr.includes('@') ? rawFromAddr : '');
    const subject = (subjectIdx >= 0 ? r[subjectIdx] : '') || '(Tanpa Subjek)';
    const rawBody = bodyIdx >= 0 ? r[bodyIdx] || '' : '';
    const bodyText = cleanPlainText(rawBody);
    const summary = buildAutoSummary(bodyText);

    const rawDate = dateIdx >= 0 ? r[dateIdx] : '';
    const parsedDate = rawDate ? new Date(rawDate) : new Date();
    const receivedAt = Number.isNaN(parsedDate.getTime())
      ? new Date().toISOString()
      : parsedDate.toISOString();

    const csvCategory = categoryIdx >= 0 ? (r[categoryIdx] || '').trim() : '';
    const autoCat = categorizeEmail(senderEmail, senderName, subject, rules);
    const category = csvCategory || autoCat.category;

    const rawImp = importanceIdx >= 0 ? (r[importanceIdx] || '').toLowerCase() : '';
    const importance: 'high' | 'normal' | 'low' =
      rawImp.includes('high') || rawImp.includes('tinggi')
        ? 'high'
        : rawImp.includes('low') || rawImp.includes('rendah')
          ? 'low'
          : 'normal';

    records.push({
      id: `csv-${hashString(`${fileName}-${i}-${receivedAt}-${senderEmail}-${subject}`)}`,
      receivedAt,
      senderName,
      senderEmail,
      senderDomain: extractDomain(senderEmail),
      recipients: toIdx >= 0 ? r[toIdx] || '' : '',
      subject,
      summary,
      bodyText,
      category,
      categoryAutoMatched: !csvCategory && autoCat.autoMatched,
      matchedRuleLabel: csvCategory ? 'Kategori CSV Outlook' : autoCat.matchedRuleLabel,
      hasAttachments: false,
      attachmentNames: [],
      isRead: true,
      importance,
      folder: (folderIdx >= 0 && r[folderIdx]) || 'Impor CSV Outlook',
      source: 'csv_file',
      notes: notesIdx >= 0 ? r[notesIdx] || '' : '',
    });
  }

  return records;
}

export async function parseUploadedEmailFiles(
  files: FileList | File[],
  rules: CategoryRule[]
): Promise<{ records: EmailRecord[]; errors: string[] }> {
  const fileArray = Array.from(files);
  const records: EmailRecord[] = [];
  const errors: string[] = [];

  for (const file of fileArray) {
    try {
      const ext = file.name.toLowerCase().split('.').pop() || '';
      const text = await file.text();
      if (ext === 'eml' || ext === 'txt') {
        records.push(parseEmlContent(text, file.name, rules, 'eml_file'));
      } else if (ext === 'mbox') {
        const parsed = parseMboxContent(text, file.name, rules);
        if (parsed.length === 0) {
          errors.push(`${file.name}: Tidak ada pesan valid yang ditemukan di file MBOX.`);
        } else {
          records.push(...parsed);
        }
      } else if (ext === 'csv') {
        const parsed = parseOutlookCsv(text, file.name, rules);
        if (parsed.length === 0) {
          errors.push(`${file.name}: Tidak ada baris email yang terbaca. Pastikan memiliki header seperti From, Subject, Date, Body.`);
        } else {
          records.push(...parsed);
        }
      } else {
        errors.push(`${file.name}: Format .${ext} belum didukung. Gunakan file .eml, .csv (ekspor Outlook), atau .mbox.`);
      }
    } catch {
      errors.push(`${file.name}: Gagal membaca file.`);
    }
  }

  return { records, errors };
}

export function downloadOutlookCsvTemplate(): void {
  const headers = [
    'Subject',
    'Body',
    'From: (Name)',
    'From: (Address)',
    'To: (Address)',
    'Received',
    'Importance',
    'Folder',
  ];
  const csvContent = `\uFEFF${headers.join(',')}\n`;
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'template-impor-outlook.csv';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

function hashString(str: string): string {
  let hash = 2166136261;
  for (let i = 0; i < str.length; i++) {
    hash ^= str.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}
