export type HocSource =
  | 'outlook_api'
  | 'msg_file'
  | 'eml_file'
  | 'csv_file'
  | 'mbox_file'
  | 'outlook_drag'
  | 'pasted_email';

export type OutlookFolder = 'inbox' | 'sentitems' | 'archive' | 'all';

export type HazardType =
  | 'Kondisi Tidak Aman (KTA)'
  | 'Tindakan Tidak Aman (TTA)'
  | 'Near Miss'
  | 'APD / PPE'
  | 'Housekeeping'
  | 'Kelistrikan'
  | 'Bekerja di Ketinggian'
  | 'Peralatan & Alat Berat'
  | 'Lingkungan'
  | 'Lainnya';

export type RiskLevel = 'Tinggi' | 'Sedang' | 'Rendah';

export type HocStatus = 'Open' | 'In Progress' | 'Closed';

export interface HocRecord {
  id: string;
  receivedAt: string; // ISO 8601 email received date/time
  observationDate: string; // YYYY-MM-DD parsed or defaulted from receivedAt
  senderCategory: string; // Kategori pengirim / Departemen / Kontraktor
  reporterName: string; // Nama pelapor / pengirim
  reporterEmail: string;
  subject: string;
  location: string; // Lokasi / area temuan bahaya
  hazardType: HazardType;
  riskLevel: RiskLevel;
  hazardDescription: string; // Deskripsi temuan bahaya (otomatis diekstrak dari isi email)
  correctiveAction: string; // Tindakan perbaikan / rekomendasi langsung
  pic: string; // Penanggung jawab tindak lanjut
  status: HocStatus;
  hasAttachments: boolean;
  attachmentNames: string[];
  rawEmailBody: string;
  source: HocSource;
  matchedHocKeyword?: string;
}

export interface SenderCategoryRule {
  id: string;
  category: string; // e.g., "Produksi & Operasi", "Maintenance", "Kontraktor", "HSE / SHE"
  domains: string[];
  keywords: string[];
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

export interface HocExportOptions {
  fileName: string;
  includeSummarySheet: boolean;
  splitSheetBySenderCategory: boolean;
  includeRawBodyColumn: boolean;
  sortBy: 'sender_category_then_date' | 'date_desc' | 'date_asc' | 'risk_desc';
}

export type ActiveHocTab = 'register' | 'summary' | 'sources';
