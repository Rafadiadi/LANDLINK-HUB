export type ContactIssueKind = 'valid' | 'empty' | 'format';

export type WaRegistrationStatus = 'unchecked' | 'registered' | 'unregistered' | 'error';

export interface ParsedSheetTable {
  fileName: string;
  sheetNames: string[];
  activeSheet: string;
  headerRowIndex: number; // 0-based
  headers: string[];
  rows: Record<string, string>[];
}

export interface DetectedColumns {
  phoneCol: string | null;
  landlordCol: string | null;
  siteCol: string | null;
  pidCol: string | null;
  areaCol: string | null;
  regionalCol: string | null;
}

export interface CheckedContactRow {
  rowNumber: number; // 1-based Excel row
  rawPhone: string;
  normalizedPhone: string;
  landlordName: string;
  siteName: string;
  pid: string;
  regional: string;
  issueKind: ContactIssueKind;
  reason: string;
  waLink: string;
  rawRow: Record<string, string>;
}

export type ConflictCaseCode =
  | 'PHONE_SAMA_SEMUA_LAIN_BEDA'
  | 'PHONE_SAMA_LANDLORD_BEDA'
  | 'PHONE_SAMA_SITE_BEDA';

export type ConflictUrgency = 'TINGGI' | 'SEDANG' | 'INFO';

export interface PhoneConflictCase {
  kategoriKasus: string;
  kodeKasus: ConflictCaseCode;
  urgensi: ConflictUrgency;
  normalizedPhone: string;
  statusPhone: 'SAMA';
  statusLandlord: 'SAMA' | 'BEDA';
  statusSite: 'SAMA' | 'BEDA';
  baris1: number;
  baris2: number;
  phone1: string;
  phone2: string;
  landlord1: string;
  landlord2: string;
  site1: string;
  site2: string;
}

export interface ValidationReport {
  totalRows: number;
  validCount: number;
  formatAnomalyCount: number;
  emptyCount: number;
  rows: CheckedContactRow[];
  conflicts: PhoneConflictCase[];
}

export type DeliveryState = 'BELUM_DIKIRIM' | 'TERKIRIM' | 'GAGAL_NOMOR';

export interface BroadcastQueueItem {
  id: string;
  rowNumber: number;
  pid: string;
  siteName: string;
  landlordName: string;
  regional: string;
  normalizedPhone: string;
  rawPhone: string;
  validPhone: boolean;
  reason: string;
  extraVars: Record<string, string>;
  messageText: string;
  waUrl: string;
  waStatus?: WaRegistrationStatus;
  deliveryState: DeliveryState;
}
