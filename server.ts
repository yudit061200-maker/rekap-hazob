import crypto from 'crypto';
import dotenv from 'dotenv';
import ExcelJS from 'exceljs';
import express from 'express';
import path from 'path';
import { createServer as createViteServer } from 'vite';

dotenv.config();

const PORT = 3000;

interface OAuthStateEntry {
  codeVerifier: string;
  createdAt: number;
  redirectUri: string;
}

interface SessionEntry {
  accessToken: string;
  refreshToken?: string;
  expiresAt: number;
  user: {
    displayName: string;
    email: string;
  };
}

interface ExportEmailPayload {
  receivedAt: string;
  category: string;
  senderName: string;
  senderEmail: string;
  senderDomain: string;
  recipients: string;
  subject: string;
  summary: string;
  bodyText: string;
  hasAttachments: boolean;
  attachmentNames: string[];
  isRead: boolean;
  importance: string;
  folder: string;
  notes: string;
}

interface ExportExcelRequest {
  emails: ExportEmailPayload[];
  options: {
    fileName?: string;
    includeSummarySheet?: boolean;
    splitSheetByCategory?: boolean;
    includeNotesColumn?: boolean;
    includeFullBodyColumn?: boolean;
    sortBy?: 'category_then_date' | 'date_desc' | 'date_asc' | 'sender_asc';
  };
}

const oauthStates = new Map<string, OAuthStateEntry>();
const sessions = new Map<string, SessionEntry>();

const STATE_TTL_MS = 10 * 60 * 1000;
const ALLOWED_FOLDERS: Record<string, string> = {
  inbox: 'inbox',
  sentitems: 'sentitems',
  archive: 'archive',
  drafts: 'drafts',
  all: 'all',
};

function getAppBaseUrl(): string {
  const configured = (process.env.APP_URL || '').trim().replace(/\/+$/, '');
  if (configured && configured !== 'MY_APP_URL') {
    return configured;
  }
  return `http://localhost:${PORT}`;
}

function getCallbackUrl(): string {
  return `${getAppBaseUrl()}/auth/microsoft/callback`;
}

function getMicrosoftTenant(): string {
  const raw = (process.env.MICROSOFT_TENANT_ID || 'common').trim();
  return /^[a-zA-Z0-9.-]+$/.test(raw) ? raw : 'common';
}

function cleanupExpiredStates(): void {
  const now = Date.now();
  for (const [key, entry] of oauthStates.entries()) {
    if (now - entry.createdAt > STATE_TTL_MS) {
      oauthStates.delete(key);
    }
  }
}

function generatePkcePair(): { codeVerifier: string; codeChallenge: string } {
  const codeVerifier = crypto.randomBytes(32).toString('base64url');
  const codeChallenge = crypto.createHash('sha256').update(codeVerifier).digest('base64url');
  return { codeVerifier, codeChallenge };
}

function getBearerToken(req: express.Request): string | null {
  const auth = req.headers.authorization;
  if (!auth || !auth.startsWith('Bearer ')) return null;
  const token = auth.slice(7).trim();
  return token.length > 0 ? token : null;
}

function escapeHtmlText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function sanitizeExcelCell(value: unknown): string {
  const str = String(value ?? '');
  if (/^[=+\-@\t\r]/.test(str)) {
    return `'${str}`;
  }
  return str;
}

function stripHtmlToPlainText(html: string): string {
  if (!html) return '';
  return html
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
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

async function refreshSessionTokenIfNeeded(sessionId: string): Promise<SessionEntry | null> {
  const session = sessions.get(sessionId);
  if (!session) return null;

  if (Date.now() < session.expiresAt - 60_000) {
    return session;
  }

  if (!session.refreshToken || !process.env.MICROSOFT_CLIENT_ID) {
    sessions.delete(sessionId);
    return null;
  }

  const tenant = getMicrosoftTenant();
  const body = new URLSearchParams({
    client_id: process.env.MICROSOFT_CLIENT_ID,
    grant_type: 'refresh_token',
    refresh_token: session.refreshToken,
    scope: 'openid profile email User.Read Mail.Read offline_access',
  });
  if (process.env.MICROSOFT_CLIENT_SECRET) {
    body.set('client_secret', process.env.MICROSOFT_CLIENT_SECRET);
  }

  const tokenRes = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: body.toString(),
  });

  if (!tokenRes.ok) {
    sessions.delete(sessionId);
    return null;
  }

  const tokenData = (await tokenRes.json()) as {
    access_token?: string;
    refresh_token?: string;
    expires_in?: number;
  };
  if (!tokenData.access_token) {
    sessions.delete(sessionId);
    return null;
  }

  session.accessToken = tokenData.access_token;
  if (tokenData.refresh_token) {
    session.refreshToken = tokenData.refresh_token;
  }
  session.expiresAt = Date.now() + (tokenData.expires_in ?? 3600) * 1000;
  return session;
}

function makeUniqueSheetName(rawName: string, usedNames: Set<string>): string {
  const cleaned = (rawName || 'Kategori')
    .replace(/[\\/*?:[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31) || 'Kategori';

  if (!usedNames.has(cleaned.toLowerCase())) {
    usedNames.add(cleaned.toLowerCase());
    return cleaned;
  }

  let suffix = 2;
  while (suffix < 100) {
    const candidate = `${cleaned.slice(0, 28)} ${suffix}`;
    if (!usedNames.has(candidate.toLowerCase())) {
      usedNames.add(candidate.toLowerCase());
      return candidate;
    }
    suffix++;
  }
  const fallback = `Sheet ${usedNames.size + 1}`;
  usedNames.add(fallback.toLowerCase());
  return fallback;
}

function formatDateForExcel(iso: string): { dateStr: string; timeStr: string } {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) {
    return { dateStr: '-', timeStr: '-' };
  }
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  const hour = String(d.getHours()).padStart(2, '0');
  const minute = String(d.getMinutes()).padStart(2, '0');
  return {
    dateStr: `${year}-${month}-${day}`,
    timeStr: `${hour}:${minute}`,
  };
}

function populateEmailSheet(
  sheet: ExcelJS.Worksheet,
  rows: ExportEmailPayload[],
  includeNotes: boolean,
  includeFullBody: boolean
): void {
  const columns: Partial<ExcelJS.Column>[] = [
    { header: 'No', key: 'no', width: 6 },
    { header: 'Tanggal Masuk', key: 'date', width: 15 },
    { header: 'Jam', key: 'time', width: 9 },
    { header: 'Kategori Pengirim', key: 'category', width: 24 },
    { header: 'Nama Pengirim', key: 'senderName', width: 24 },
    { header: 'Email Pengirim', key: 'senderEmail', width: 30 },
    { header: 'Subjek Email', key: 'subject', width: 38 },
    { header: 'Ringkasan Isi Otomatis', key: 'summary', width: 52 },
    { header: 'Lampiran', key: 'attachments', width: 20 },
    { header: 'Status Baca', key: 'status', width: 15 },
    { header: 'Prioritas', key: 'importance', width: 12 },
    { header: 'Folder', key: 'folder', width: 16 },
  ];

  if (includeNotes) {
    columns.push({ header: 'Catatan Tindak Lanjut', key: 'notes', width: 28 });
  }
  if (includeFullBody) {
    columns.push({ header: 'Isi Lengkap (Teks)', key: 'bodyText', width: 64 });
  }

  sheet.columns = columns;
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: columns.length },
  };

  const headerRow = sheet.getRow(1);
  headerRow.height = 26;
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0F4C81' },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  rows.forEach((item, index) => {
    const { dateStr, timeStr } = formatDateForExcel(item.receivedAt);
    const attachmentLabel = item.hasAttachments
      ? item.attachmentNames?.length
        ? item.attachmentNames.join(', ')
        : 'Ada Lampiran'
      : '-';

    const rowData: Record<string, string | number> = {
      no: index + 1,
      date: dateStr,
      time: timeStr,
      category: sanitizeExcelCell(item.category),
      senderName: sanitizeExcelCell(item.senderName),
      senderEmail: sanitizeExcelCell(item.senderEmail),
      subject: sanitizeExcelCell(item.subject),
      summary: sanitizeExcelCell(item.summary),
      attachments: sanitizeExcelCell(attachmentLabel),
      status: item.isRead ? 'Sudah Dibaca' : 'Belum Dibaca',
      importance:
        item.importance === 'high'
          ? 'Tinggi'
          : item.importance === 'low'
            ? 'Rendah'
            : 'Normal',
      folder: sanitizeExcelCell(item.folder || 'Inbox'),
    };

    if (includeNotes) {
      rowData.notes = sanitizeExcelCell(item.notes || '');
    }
    if (includeFullBody) {
      rowData.bodyText = sanitizeExcelCell((item.bodyText || '').slice(0, 10000));
    }

    const row = sheet.addRow(rowData);
    row.height = 34;
    const isEven = index % 2 === 1;
    row.eachCell((cell, colNumber) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.alignment = {
        vertical: 'top',
        horizontal: colNumber === 1 ? 'right' : 'left',
        wrapText: true,
      };
      if (isEven) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF8FAFC' },
        };
      }
      cell.border = {
        bottom: { style: 'hair', color: { argb: 'FFE2E8F0' } },
      };
    });
  });
}

async function startServer(): Promise<void> {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '15mb' }));

  // 1. Microsoft OAuth configuration status
  app.get('/api/auth/microsoft/config', (_req, res) => {
    res.json({
      configured: Boolean(process.env.MICROSOFT_CLIENT_ID),
      callbackUrl: getCallbackUrl(),
      tenantId: getMicrosoftTenant(),
    });
  });

  // 2. Construct Microsoft OAuth authorization URL (popup opens Microsoft directly)
  app.get('/api/auth/microsoft/url', (_req, res) => {
    const clientId = (process.env.MICROSOFT_CLIENT_ID || '').trim();
    if (!clientId) {
      res.status(400).json({
        error: 'MICROSOFT_CLIENT_ID belum dikonfigurasi pada Secrets environment.',
        callbackUrl: getCallbackUrl(),
      });
      return;
    }

    cleanupExpiredStates();
    const state = crypto.randomBytes(24).toString('hex');
    const { codeVerifier, codeChallenge } = generatePkcePair();
    const redirectUri = getCallbackUrl();

    oauthStates.set(state, {
      codeVerifier,
      createdAt: Date.now(),
      redirectUri,
    });

    const tenant = getMicrosoftTenant();
    const params = new URLSearchParams({
      client_id: clientId,
      response_type: 'code',
      redirect_uri: redirectUri,
      response_mode: 'query',
      scope: 'openid profile email User.Read Mail.Read offline_access',
      state,
      code_challenge: codeChallenge,
      code_challenge_method: 'S256',
      prompt: 'select_account',
    });

    const authUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize?${params.toString()}`;
    res.json({ url: authUrl });
  });

  // 3. Microsoft OAuth Callback (handles both with and without trailing slash)
  const handleMicrosoftCallback = async (req: express.Request, res: express.Response): Promise<void> => {
    const code = typeof req.query.code === 'string' ? req.query.code : '';
    const state = typeof req.query.state === 'string' ? req.query.state : '';
    const oauthError = typeof req.query.error === 'string' ? req.query.error : '';
    const oauthErrorDesc =
      typeof req.query.error_description === 'string' ? req.query.error_description : '';

    const appOrigin = new URL(getAppBaseUrl()).origin;

    const sendPopupResult = (payload: Record<string, unknown>, message: string): void => {
      const safeJson = JSON.stringify(payload).replace(/</g, '\\u003c');
      const safeOrigin = JSON.stringify(appOrigin);
      res.setHeader('Content-Type', 'text/html; charset=utf-8');
      res.send(`<!doctype html>
<html lang="id">
  <head><meta charset="utf-8" /><title>Autentikasi Microsoft Outlook</title></head>
  <body style="font-family: system-ui, sans-serif; padding: 32px; color: #0f172a; background: #f8fafc;">
    <p>${escapeHtmlText(message)}</p>
    <script>
      (function () {
        var payload = ${safeJson};
        var targetOrigin = ${safeOrigin};
        if (window.opener) {
          window.opener.postMessage(payload, targetOrigin);
          window.close();
        }
      })();
    </script>
  </body>
</html>`);
    };

    if (oauthError) {
      sendPopupResult(
        { type: 'OAUTH_AUTH_ERROR', error: oauthErrorDesc || oauthError },
        'Autentikasi Microsoft dibatalkan atau gagal. Anda dapat menutup jendela ini.'
      );
      return;
    }

    if (!code || !state) {
      sendPopupResult(
        { type: 'OAUTH_AUTH_ERROR', error: 'Parameter autentikasi tidak lengkap.' },
        'Parameter callback tidak lengkap.'
      );
      return;
    }

    const storedState = oauthStates.get(state);
    oauthStates.delete(state);

    if (!storedState || Date.now() - storedState.createdAt > STATE_TTL_MS) {
      sendPopupResult(
        { type: 'OAUTH_AUTH_ERROR', error: 'Sesi otorisasi kadaluarsa. Silakan coba hubungkan ulang.' },
        'Sesi otorisasi telah berakhir. Silakan ulangi dari aplikasi.'
      );
      return;
    }

    const clientId = (process.env.MICROSOFT_CLIENT_ID || '').trim();
    if (!clientId) {
      sendPopupResult(
        { type: 'OAUTH_AUTH_ERROR', error: 'Konfigurasi MICROSOFT_CLIENT_ID tidak ditemukan.' },
        'Konfigurasi server belum lengkap.'
      );
      return;
    }

    try {
      const tenant = getMicrosoftTenant();
      const tokenBody = new URLSearchParams({
        client_id: clientId,
        grant_type: 'authorization_code',
        code,
        redirect_uri: storedState.redirectUri,
        code_verifier: storedState.codeVerifier,
        scope: 'openid profile email User.Read Mail.Read offline_access',
      });
      if (process.env.MICROSOFT_CLIENT_SECRET) {
        tokenBody.set('client_secret', process.env.MICROSOFT_CLIENT_SECRET);
      }

      const tokenRes = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: tokenBody.toString(),
      });

      const tokenData = (await tokenRes.json()) as {
        access_token?: string;
        refresh_token?: string;
        expires_in?: number;
        error?: string;
        error_description?: string;
      };

      if (!tokenRes.ok || !tokenData.access_token) {
        sendPopupResult(
          {
            type: 'OAUTH_AUTH_ERROR',
            error: tokenData.error_description || tokenData.error || 'Gagal menukar token Microsoft.',
          },
          'Gagal menukar token akses Microsoft Outlook.'
        );
        return;
      }

      const meRes = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName', {
        headers: { Authorization: `Bearer ${tokenData.access_token}` },
      });

      let displayName = 'Pengguna Outlook';
      let email = '';
      if (meRes.ok) {
        const meData = (await meRes.json()) as {
          displayName?: string;
          mail?: string;
          userPrincipalName?: string;
        };
        displayName = meData.displayName || displayName;
        email = meData.mail || meData.userPrincipalName || '';
      }

      const sessionToken = crypto.randomBytes(32).toString('hex');
      sessions.set(sessionToken, {
        accessToken: tokenData.access_token,
        refreshToken: tokenData.refresh_token,
        expiresAt: Date.now() + (tokenData.expires_in ?? 3600) * 1000,
        user: { displayName, email },
      });

      sendPopupResult(
        {
          type: 'OAUTH_AUTH_SUCCESS',
          sessionToken,
          user: { displayName, email },
        },
        'Berhasil terhubung ke Microsoft Outlook. Jendela ini akan tertutup otomatis.'
      );
    } catch {
      sendPopupResult(
        { type: 'OAUTH_AUTH_ERROR', error: 'Terjadi kesalahan jaringan saat menghubungi Microsoft.' },
        'Terjadi kesalahan saat menghubungkan Microsoft Outlook.'
      );
    }
  };

  app.get(['/auth/microsoft/callback', '/auth/microsoft/callback/'], (req, res) => {
    void handleMicrosoftCallback(req, res);
  });

  // 4. Authenticated user info
  app.get('/api/outlook/me', async (req, res) => {
    const token = getBearerToken(req);
    if (!token) {
      res.status(401).json({ error: 'Tidak terautentikasi.' });
      return;
    }
    const session = await refreshSessionTokenIfNeeded(token);
    if (!session) {
      res.status(401).json({ error: 'Sesi Outlook telah berakhir.' });
      return;
    }
    res.json({ user: session.user });
  });

  // 5. Logout session
  app.post('/api/auth/microsoft/logout', (req, res) => {
    const token = getBearerToken(req);
    if (token) {
      sessions.delete(token);
    }
    res.json({ ok: true });
  });

  // 6. Fetch Outlook emails via Microsoft Graph API
  app.get('/api/outlook/messages', async (req, res) => {
    const token = getBearerToken(req);
    if (!token) {
      res.status(401).json({ error: 'Silakan hubungkan akun Microsoft Outlook terlebih dahulu.' });
      return;
    }

    const session = await refreshSessionTokenIfNeeded(token);
    if (!session) {
      res.status(401).json({ error: 'Sesi Microsoft Outlook berakhir. Silakan hubungkan kembali.' });
      return;
    }

    const rawFolder = typeof req.query.folder === 'string' ? req.query.folder.toLowerCase() : 'inbox';
    const folder = ALLOWED_FOLDERS[rawFolder] || 'inbox';

    const rawTop = Number(req.query.top ?? 100);
    const limit = Number.isFinite(rawTop) ? Math.min(Math.max(Math.floor(rawTop), 10), 250) : 100;

    const startDate = typeof req.query.startDate === 'string' ? req.query.startDate.trim() : '';
    const endDate = typeof req.query.endDate === 'string' ? req.query.endDate.trim() : '';

    const filters: string[] = [];
    if (/^\d{4}-\d{2}-\d{2}$/.test(startDate)) {
      filters.push(`receivedDateTime ge ${startDate}T00:00:00Z`);
    }
    if (/^\d{4}-\d{2}-\d{2}$/.test(endDate)) {
      filters.push(`receivedDateTime le ${endDate}T23:59:59Z`);
    }

    const baseGraphPath =
      folder === 'all'
        ? 'https://graph.microsoft.com/v1.0/me/messages'
        : `https://graph.microsoft.com/v1.0/me/mailFolders/${folder}/messages`;

    const params = new URLSearchParams({
      $select:
        'id,subject,from,toRecipients,receivedDateTime,bodyPreview,body,hasAttachments,isRead,importance,parentFolderId',
      $orderby: 'receivedDateTime desc',
      $top: String(Math.min(limit, 100)),
    });
    if (filters.length > 0) {
      params.set('$filter', filters.join(' and '));
    }

    try {
      const collected: Array<Record<string, unknown>> = [];
      let nextUrl: string | null = `${baseGraphPath}?${params.toString()}`;

      while (nextUrl && collected.length < limit) {
        // Strict host check to prevent SSRF if nextLink is malformed
        const parsedNext = new URL(nextUrl);
        if (parsedNext.hostname !== 'graph.microsoft.com' || parsedNext.protocol !== 'https:') {
          break;
        }

        const graphRes = await fetch(nextUrl, {
          headers: {
            Authorization: `Bearer ${session.accessToken}`,
            Prefer: 'outlook.body-content-type="text"',
          },
        });

        if (!graphRes.ok) {
          const errJson = (await graphRes.json().catch(() => ({}))) as {
            error?: { message?: string };
          };
          res.status(graphRes.status).json({
            error: errJson.error?.message || 'Gagal mengambil email dari Microsoft Graph API.',
          });
          return;
        }

        const data = (await graphRes.json()) as {
          value?: Array<Record<string, unknown>>;
          '@odata.nextLink'?: string;
        };

        if (Array.isArray(data.value)) {
          collected.push(...data.value);
        }
        nextUrl = data['@odata.nextLink'] || null;
      }

      const folderLabelMap: Record<string, string> = {
        inbox: 'Inbox',
        sentitems: 'Terkirim',
        archive: 'Arsip',
        drafts: 'Draf',
        all: 'Semua Folder',
      };

      const normalized = collected.slice(0, limit).map((msg) => {
        const fromObj = (msg.from as { emailAddress?: { name?: string; address?: string } } | undefined)
          ?.emailAddress;
        const toList = Array.isArray(msg.toRecipients)
          ? (msg.toRecipients as Array<{ emailAddress?: { address?: string } }>)
              .map((r) => r.emailAddress?.address || '')
              .filter(Boolean)
              .join(', ')
          : '';
        const bodyObj = msg.body as { contentType?: string; content?: string } | undefined;
        const rawBody =
          bodyObj?.contentType?.toLowerCase() === 'html'
            ? stripHtmlToPlainText(bodyObj.content || '')
            : (bodyObj?.content || '');

        const importanceRaw = String(msg.importance || 'normal').toLowerCase();
        const importance: 'high' | 'normal' | 'low' =
          importanceRaw === 'high' ? 'high' : importanceRaw === 'low' ? 'low' : 'normal';

        return {
          id: String(msg.id || crypto.randomUUID()),
          receivedAt: String(msg.receivedDateTime || new Date().toISOString()),
          senderName: fromObj?.name || fromObj?.address || 'Pengirim Tidak Diketahui',
          senderEmail: fromObj?.address || '',
          recipients: toList,
          subject: String(msg.subject || '(Tanpa Subjek)'),
          bodyPreview: String(msg.bodyPreview || ''),
          bodyText: rawBody || String(msg.bodyPreview || ''),
          hasAttachments: Boolean(msg.hasAttachments),
          isRead: Boolean(msg.isRead),
          importance,
          folder: folderLabelMap[folder] || 'Inbox',
        };
      });

      res.json({ messages: normalized, totalFetched: normalized.length });
    } catch {
      res.status(500).json({ error: 'Terjadi kesalahan saat membaca kotak masuk Outlook.' });
    }
  });

  // 7. Generate real styled multi-sheet Excel (.xlsx) workbook via ExcelJS
  app.post('/api/export/excel', async (req, res) => {
    const payload = req.body as ExportExcelRequest | undefined;
    if (!payload || !Array.isArray(payload.emails) || payload.emails.length === 0) {
      res.status(400).json({ error: 'Tidak ada data email untuk diekspor ke Excel.' });
      return;
    }

    if (payload.emails.length > 5000) {
      res.status(400).json({ error: 'Maksimal 5.000 baris email per ekspor.' });
      return;
    }

    const opts = payload.options || {};
    const includeSummarySheet = opts.includeSummarySheet !== false;
    const splitSheetByCategory = Boolean(opts.splitSheetByCategory);
    const includeNotesColumn = opts.includeNotesColumn !== false;
    const includeFullBodyColumn = Boolean(opts.includeFullBodyColumn);
    const sortBy = opts.sortBy || 'category_then_date';

    const sorted = [...payload.emails].sort((a, b) => {
      if (sortBy === 'category_then_date') {
        const catCmp = (a.category || '').localeCompare(b.category || '', 'id');
        if (catCmp !== 0) return catCmp;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortBy === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      if (sortBy === 'sender_asc') {
        return (a.senderName || '').localeCompare(b.senderName || '', 'id');
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });

    try {
      const workbook = new ExcelJS.Workbook();
      workbook.creator = 'RekapMail';
      workbook.created = new Date();

      const usedSheetNames = new Set<string>();

      // Sheet 1: Master email recap table
      const mainSheetName = makeUniqueSheetName('Rekap Semua Email', usedSheetNames);
      const mainSheet = workbook.addWorksheet(mainSheetName);
      populateEmailSheet(mainSheet, sorted, includeNotesColumn, includeFullBodyColumn);

      // Sheet 2: Category summary table
      if (includeSummarySheet) {
        const summarySheetName = makeUniqueSheetName('Ringkasan Kategori', usedSheetNames);
        const summarySheet = workbook.addWorksheet(summarySheetName);
        summarySheet.columns = [
          { header: 'No', key: 'no', width: 6 },
          { header: 'Kategori Pengirim', key: 'category', width: 28 },
          { header: 'Jumlah Email', key: 'count', width: 15 },
          { header: 'Persentase', key: 'percent', width: 14 },
          { header: 'Belum Dibaca', key: 'unread', width: 15 },
          { header: 'Dengan Lampiran', key: 'attachments', width: 18 },
          { header: 'Email Masuk Terbaru', key: 'latest', width: 20 },
        ];
        summarySheet.views = [{ state: 'frozen', ySplit: 1 }];

        const sHeader = summarySheet.getRow(1);
        sHeader.height = 26;
        sHeader.eachCell((cell) => {
          cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FF15803D' },
          };
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        });

        const groupedMap = new Map<string, ExportEmailPayload[]>();
        for (const item of sorted) {
          const cat = item.category || 'Umum & Lainnya';
          const list = groupedMap.get(cat) || [];
          list.push(item);
          groupedMap.set(cat, list);
        }

        const groupedEntries = Array.from(groupedMap.entries()).sort((a, b) => b[1].length - a[1].length);
        groupedEntries.forEach(([category, list], idx) => {
          const unread = list.filter((e) => !e.isRead).length;
          const withAtt = list.filter((e) => e.hasAttachments).length;
          const latestTs = Math.max(...list.map((e) => new Date(e.receivedAt).getTime() || 0));
          const latest = latestTs > 0 ? formatDateForExcel(new Date(latestTs).toISOString()).dateStr : '-';
          const pct = `${((list.length / sorted.length) * 100).toFixed(1)}%`;

          const row = summarySheet.addRow({
            no: idx + 1,
            category: sanitizeExcelCell(category),
            count: list.length,
            percent: pct,
            unread,
            attachments: withAtt,
            latest,
          });
          row.height = 22;
          row.eachCell((cell, colNumber) => {
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
            cell.alignment = {
              vertical: 'middle',
              horizontal: colNumber === 2 ? 'left' : 'right',
            };
          });
        });

        // Total footer row
        const totalRow = summarySheet.addRow({
          no: '',
          category: 'TOTAL',
          count: sorted.length,
          percent: '100.0%',
          unread: sorted.filter((e) => !e.isRead).length,
          attachments: sorted.filter((e) => e.hasAttachments).length,
          latest: '-',
        });
        totalRow.height = 24;
        totalRow.eachCell((cell, colNumber) => {
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFF1F5F9' },
          };
          cell.alignment = {
            vertical: 'middle',
            horizontal: colNumber === 2 ? 'left' : 'right',
          };
        });
      }

      // Sheets 3+: Separate worksheet per sender category
      if (splitSheetByCategory) {
        const byCat = new Map<string, ExportEmailPayload[]>();
        for (const item of sorted) {
          const cat = item.category || 'Umum & Lainnya';
          const list = byCat.get(cat) || [];
          list.push(item);
          byCat.set(cat, list);
        }

        const catKeys = Array.from(byCat.keys()).sort((a, b) => a.localeCompare(b, 'id'));
        for (const cat of catKeys) {
          const list = byCat.get(cat) || [];
          const tabName = makeUniqueSheetName(cat, usedSheetNames);
          const tabSheet = workbook.addWorksheet(tabName);
          populateEmailSheet(tabSheet, list, includeNotesColumn, includeFullBodyColumn);
        }
      }

      const rawFileName = (opts.fileName || 'rekap-email-outlook').replace(/[^a-zA-Z0-9._-]/g, '-');
      const finalFileName = rawFileName.endsWith('.xlsx') ? rawFileName : `${rawFileName}.xlsx`;

      const buffer = await workbook.xlsx.writeBuffer();
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${finalFileName}"`);
      res.send(Buffer.from(buffer));
    } catch {
      res.status(500).json({ error: 'Gagal membuat file Excel (.xlsx).' });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`RekapMail server running on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
