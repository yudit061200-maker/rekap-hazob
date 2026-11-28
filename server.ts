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

interface ExportHocPayload {
  receivedAt: string;
  observationDate: string;
  senderCategory: string;
  reporterName: string;
  reporterEmail: string;
  subject: string;
  location: string;
  hazardType: string;
  riskLevel: 'Tinggi' | 'Sedang' | 'Rendah';
  hazardDescription: string;
  correctiveAction: string;
  pic: string;
  status: 'Open' | 'In Progress' | 'Closed';
  hasAttachments: boolean;
  attachmentNames: string[];
  rawEmailBody: string;
}

interface ExportHocRequest {
  records: ExportHocPayload[];
  options: {
    fileName?: string;
    includeSummarySheet?: boolean;
    splitSheetBySenderCategory?: boolean;
    includeRawBodyColumn?: boolean;
    sortBy?: 'sender_category_then_date' | 'date_desc' | 'date_asc' | 'risk_desc';
  };
}

const oauthStates = new Map<string, OAuthStateEntry>();
const sessions = new Map<string, SessionEntry>();

const STATE_TTL_MS = 10 * 60 * 1000;
const ALLOWED_FOLDERS: Record<string, string> = {
  inbox: 'inbox',
  sentitems: 'sentitems',
  archive: 'archive',
  all: 'all',
};

const RISK_ORDER: Record<string, number> = {
  Tinggi: 3,
  Sedang: 2,
  Rendah: 1,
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
  const cleaned =
    (rawName || 'Kategori')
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

function populateHocSheet(
  sheet: ExcelJS.Worksheet,
  rows: ExportHocPayload[],
  includeRawBody: boolean
): void {
  const columns: Partial<ExcelJS.Column>[] = [
    { header: 'No', key: 'no', width: 6 },
    { header: 'Tanggal Masuk', key: 'date', width: 14 },
    { header: 'Jam', key: 'time', width: 8 },
    { header: 'Kategori Pengirim / Dept', key: 'senderCategory', width: 24 },
    { header: 'Nama Pelapor', key: 'reporterName', width: 22 },
    { header: 'Email Pelapor', key: 'reporterEmail', width: 26 },
    { header: 'Lokasi Temuan', key: 'location', width: 22 },
    { header: 'Jenis Bahaya', key: 'hazardType', width: 24 },
    { header: 'Tingkat Risiko', key: 'riskLevel', width: 14 },
    { header: 'Deskripsi Temuan Bahaya', key: 'hazardDescription', width: 46 },
    { header: 'Tindakan Perbaikan', key: 'correctiveAction', width: 38 },
    { header: 'PIC', key: 'pic', width: 18 },
    { header: 'Status', key: 'status', width: 14 },
    { header: 'Lampiran', key: 'attachments', width: 18 },
  ];

  if (includeRawBody) {
    columns.push({ header: 'Isi Email Asli', key: 'rawEmailBody', width: 58 });
  }

  sheet.columns = columns;
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: columns.length },
  };

  const headerRow = sheet.getRow(1);
  headerRow.height = 28;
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
        : 'Ada Foto/Lampiran'
      : '-';

    const rowData: Record<string, string | number> = {
      no: index + 1,
      date: dateStr,
      time: timeStr,
      senderCategory: sanitizeExcelCell(item.senderCategory),
      reporterName: sanitizeExcelCell(item.reporterName),
      reporterEmail: sanitizeExcelCell(item.reporterEmail),
      location: sanitizeExcelCell(item.location),
      hazardType: sanitizeExcelCell(item.hazardType),
      riskLevel: sanitizeExcelCell(item.riskLevel),
      hazardDescription: sanitizeExcelCell(item.hazardDescription),
      correctiveAction: sanitizeExcelCell(item.correctiveAction),
      pic: sanitizeExcelCell(item.pic),
      status: sanitizeExcelCell(item.status),
      attachments: sanitizeExcelCell(attachmentLabel),
    };

    if (includeRawBody) {
      rowData.rawEmailBody = sanitizeExcelCell((item.rawEmailBody || '').slice(0, 8000));
    }

    const row = sheet.addRow(rowData);
    row.height = 36;
    const isEven = index % 2 === 1;

    row.eachCell((cell, colNumber) => {
      let textColor = 'FF0F172A';
      let isBold = false;
      if (colNumber === 9) {
        isBold = true;
        if (item.riskLevel === 'Tinggi') textColor = 'FFB91C1C';
        else if (item.riskLevel === 'Sedang') textColor = 'FFB45309';
        else textColor = 'FF15803D';
      } else if (colNumber === 13) {
        isBold = true;
        if (item.status === 'Closed') textColor = 'FF15803D';
        else if (item.status === 'In Progress') textColor = 'FF0369A1';
        else textColor = 'FFB91C1C';
      }

      cell.font = { name: 'Calibri', size: 10, bold: isBold, color: { argb: textColor } };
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

  app.get('/api/auth/microsoft/config', (_req, res) => {
    res.json({
      configured: Boolean(process.env.MICROSOFT_CLIENT_ID),
      callbackUrl: getCallbackUrl(),
      tenantId: getMicrosoftTenant(),
    });
  });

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

  const handleMicrosoftCallback = async (
    req: express.Request,
    res: express.Response
  ): Promise<void> => {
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
        { type: 'OAUTH_AUTH_ERROR', error: 'Sesi otorisasi berakhir. Silakan ulangi koneksi.' },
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

      const meRes = await fetch(
        'https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName',
        {
          headers: { Authorization: `Bearer ${tokenData.access_token}` },
        }
      );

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

  app.post('/api/auth/microsoft/logout', (req, res) => {
    const token = getBearerToken(req);
    if (token) sessions.delete(token);
    res.json({ ok: true });
  });

  // Fetch Outlook messages via Microsoft Graph API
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

    const rawTop = Number(req.query.top ?? 150);
    const limit = Number.isFinite(rawTop) ? Math.min(Math.max(Math.floor(rawTop), 10), 250) : 150;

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
      $select: 'id,subject,from,receivedDateTime,bodyPreview,body,hasAttachments',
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

      const normalized = collected.slice(0, limit).map((msg) => {
        const fromObj = (msg.from as { emailAddress?: { name?: string; address?: string } } | undefined)
          ?.emailAddress;
        const bodyObj = msg.body as { contentType?: string; content?: string } | undefined;
        const rawBody =
          bodyObj?.contentType?.toLowerCase() === 'html'
            ? stripHtmlToPlainText(bodyObj.content || '')
            : (bodyObj?.content || '');

        return {
          id: String(msg.id || crypto.randomUUID()),
          receivedAt: String(msg.receivedDateTime || new Date().toISOString()),
          senderName: fromObj?.name || fromObj?.address || 'Pelapor',
          senderEmail: fromObj?.address || '',
          subject: String(msg.subject || '(Tanpa Subjek)'),
          bodyText: rawBody || String(msg.bodyPreview || ''),
          hasAttachments: Boolean(msg.hasAttachments),
        };
      });

      res.json({ messages: normalized, totalFetched: normalized.length });
    } catch {
      res.status(500).json({ error: 'Terjadi kesalahan saat membaca kotak masuk Outlook.' });
    }
  });

  // Export official HSE Hazard Observation Card Excel (.xlsx) workbook
  app.post('/api/export/excel', async (req, res) => {
    const payload = req.body as ExportHocRequest | undefined;
    if (!payload || !Array.isArray(payload.records) || payload.records.length === 0) {
      res.status(400).json({ error: 'Tidak ada data Hazard Observation Card untuk diekspor.' });
      return;
    }

    if (payload.records.length > 5000) {
      res.status(400).json({ error: 'Maksimal 5.000 baris HOC per ekspor.' });
      return;
    }

    const opts = payload.options || {};
    const includeSummarySheet = opts.includeSummarySheet !== false;
    const splitSheetBySenderCategory = Boolean(opts.splitSheetBySenderCategory);
    const includeRawBodyColumn = Boolean(opts.includeRawBodyColumn);
    const sortBy = opts.sortBy || 'sender_category_then_date';

    const sorted = [...payload.records].sort((a, b) => {
      if (sortBy === 'sender_category_then_date') {
        const cmp = (a.senderCategory || '').localeCompare(b.senderCategory || '', 'id');
        if (cmp !== 0) return cmp;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortBy === 'risk_desc') {
        const rDiff = (RISK_ORDER[b.riskLevel] || 0) - (RISK_ORDER[a.riskLevel] || 0);
        if (rDiff !== 0) return rDiff;
        return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
      }
      if (sortBy === 'date_asc') {
        return new Date(a.receivedAt).getTime() - new Date(b.receivedAt).getTime();
      }
      return new Date(b.receivedAt).getTime() - new Date(a.receivedAt).getTime();
    });

    try {
      const workbook = new ExcelJS.Workbook();
      workbook.creator = 'Rekap HOC Outlook';
      workbook.created = new Date();
      const usedNames = new Set<string>();

      // Sheet 1: Master HOC Register
      const mainSheet = workbook.addWorksheet(makeUniqueSheetName('Rekap HOC', usedNames));
      populateHocSheet(mainSheet, sorted, includeRawBodyColumn);

      // Sheet 2: HSE Summary by Sender Category & Hazard Type
      if (includeSummarySheet) {
        const summarySheet = workbook.addWorksheet(
          makeUniqueSheetName('Ringkasan HOC', usedNames)
        );
        summarySheet.columns = [
          { header: 'No', key: 'no', width: 6 },
          { header: 'Kategori Pengirim / Departemen', key: 'category', width: 28 },
          { header: 'Total HOC', key: 'total', width: 13 },
          { header: 'Risiko Tinggi', key: 'high', width: 14 },
          { header: 'Risiko Sedang', key: 'medium', width: 14 },
          { header: 'Risiko Rendah', key: 'low', width: 14 },
          { header: 'Open', key: 'open', width: 11 },
          { header: 'In Progress', key: 'progress', width: 13 },
          { header: 'Closed', key: 'closed', width: 11 },
          { header: 'Masuk Terbaru', key: 'latest', width: 16 },
        ];
        summarySheet.views = [{ state: 'frozen', ySplit: 1 }];

        const header = summarySheet.getRow(1);
        header.height = 26;
        header.eachCell((cell) => {
          cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FF15803D' },
          };
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        });

        const bySenderCat = new Map<string, ExportHocPayload[]>();
        for (const item of sorted) {
          const cat = item.senderCategory || 'Umum / Lainnya';
          const list = bySenderCat.get(cat) || [];
          list.push(item);
          bySenderCat.set(cat, list);
        }

        const entries = Array.from(bySenderCat.entries()).sort((a, b) => b[1].length - a[1].length);
        entries.forEach(([cat, list], idx) => {
          const latestTs = Math.max(...list.map((r) => new Date(r.receivedAt).getTime() || 0));
          const latest =
            latestTs > 0 ? formatDateForExcel(new Date(latestTs).toISOString()).dateStr : '-';

          const row = summarySheet.addRow({
            no: idx + 1,
            category: sanitizeExcelCell(cat),
            total: list.length,
            high: list.filter((r) => r.riskLevel === 'Tinggi').length,
            medium: list.filter((r) => r.riskLevel === 'Sedang').length,
            low: list.filter((r) => r.riskLevel === 'Rendah').length,
            open: list.filter((r) => r.status === 'Open').length,
            progress: list.filter((r) => r.status === 'In Progress').length,
            closed: list.filter((r) => r.status === 'Closed').length,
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

        const totalRow = summarySheet.addRow({
          no: '',
          category: 'TOTAL',
          total: sorted.length,
          high: sorted.filter((r) => r.riskLevel === 'Tinggi').length,
          medium: sorted.filter((r) => r.riskLevel === 'Sedang').length,
          low: sorted.filter((r) => r.riskLevel === 'Rendah').length,
          open: sorted.filter((r) => r.status === 'Open').length,
          progress: sorted.filter((r) => r.status === 'In Progress').length,
          closed: sorted.filter((r) => r.status === 'Closed').length,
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

      // Optional separate tab per Sender Category / Department
      if (splitSheetBySenderCategory) {
        const grouped = new Map<string, ExportHocPayload[]>();
        for (const item of sorted) {
          const cat = item.senderCategory || 'Umum / Lainnya';
          const list = grouped.get(cat) || [];
          list.push(item);
          grouped.set(cat, list);
        }
        const sortedKeys = Array.from(grouped.keys()).sort((a, b) => a.localeCompare(b, 'id'));
        for (const cat of sortedKeys) {
          const tab = workbook.addWorksheet(makeUniqueSheetName(cat, usedNames));
          populateHocSheet(tab, grouped.get(cat) || [], includeRawBodyColumn);
        }
      }

      const rawName = (opts.fileName || 'rekap-hoc-outlook').replace(/[^a-zA-Z0-9._-]/g, '-');
      const finalFileName = rawName.endsWith('.xlsx') ? rawName : `${rawName}.xlsx`;

      const buffer = await workbook.xlsx.writeBuffer();
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${finalFileName}"`);
      res.send(Buffer.from(buffer));
    } catch {
      res.status(500).json({ error: 'Gagal membuat file Excel HOC (.xlsx).' });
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
    console.log(`Rekap HOC server running on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
