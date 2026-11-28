export type EmailSource = 'outlook_api' | 'eml_file' | 'csv_file' | 'mbox_file';

export type OutlookFolder = 'inbox' | 'sentitems' | 'archive' | 'drafts' | 'all';

export interface EmailRecord {
  id: string;
  receivedAt: string; // ISO 8601 timestamp
  senderName: string;
  senderEmail: string;
  senderDomain: string;
  recipients: string;
  subject: string;
  summary: string;
  bodyText: string;
  category: string;
  categoryAutoMatched: boolean;
  matchedRuleLabel?: string;
  hasAttachments: boolean;
  attachmentNames: string[];
  isRead: boolean;
  importance: 'high' | 'normal' | 'low';
  folder: string;
  source: EmailSource;
  notes: string;
}

export interface CategoryRule {
  id: string;
  category: string;
  description: string;
  domains: string[]; // e.g. ["bca.co.id", "pajak.go.id"]
  senderKeywords: string[]; // e.g. ["billing", "finance", "invoice"]
  subjectKeywords: string[]; // e.g. ["tagihan", "faktur", "pembayaran"]
  priority: number;
  accentHex: string;
}

export interface OutlookUser {
  displayName: string;
  email: string;
}

export interface OutlookConfigStatus {
  configured: boolean;
  callbackUrl: string;
  tenantId: string;
}

export interface ExportExcelOptions {
  fileName: string;
  includeSummarySheet: boolean;
  splitSheetByCategory: boolean;
  includeNotesColumn: boolean;
  includeFullBodyColumn: boolean;
  sortBy: 'category_then_date' | 'date_desc' | 'date_asc' | 'sender_asc';
}

export type ActiveNavSection = 'table' | 'summary' | 'rules' | 'outlook';
