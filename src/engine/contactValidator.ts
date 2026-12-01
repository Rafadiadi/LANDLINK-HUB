import * as XLSX from 'xlsx';

import {
  CheckedContactRow,
  ConflictCaseCode,
  ConflictUrgency,
  ContactIssueKind,
  DetectedColumns,
  ParsedSheetTable,
  PhoneConflictCase,
  ValidationReport,
  WaRegistrationStatus,
} from '../types';

export const MIN_PHONE_DIGITS = 9;
export const MAX_PHONE_DIGITS = 15;

const CONTACT_KEYWORDS = [
  'll contact number 1',
  'll contact number',
  'landlord contact number',
  'landlord contact',
  'contact number',
  'phone number',
  'phone',
  'nomor telpon',
  'nomor telepon',
  'no telpon',
  'no telepon',
  'no hp',
  'no. hp',
  'nomor hp',
  'handphone',
  'whatsapp',
  'wa',
];

const LANDLORD_KEYWORDS = [
  'new landlord name',
  'landlord name',
  'landlord',
  'nama landlord',
  'pemilik lahan',
  'nama pemilik',
  'customer name',
  'nama',
  'pic',
  'owner',
];

const SITE_KEYWORDS = [
  'site name',
  'sitename',
  'nama site',
  'site',
  'lokasi',
  'site_name',
];

const PID_KEYWORDS = [
  'project id reference',
  'project id',
  'pid',
  'site id',
];

const REGIONAL_KEYWORDS = ['region', 'regional', 'area'];

function normalizeWs(s: unknown): string {
  return String(s ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function stripNonAlnum(s: unknown): string {
  return String(s ?? '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

/**
 * Normalize Indonesian phone numbers to international format 628xxx (mirrors cek_phone_sama_beda_parameter.py)
 */
export function normalizePhoneId(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  let s = String(raw).trim();
  if (!s) return '';
  if (s.endsWith('.0')) s = s.slice(0, -2);
  s = s.replace(/(?:https?:\/\/)?wa\.me\//gi, '');
  let digits = s.replace(/\D/g, '');
  if (!digits) return '';
  if (digits.startsWith('08')) {
    digits = `628${digits.slice(2)}`;
  } else if (digits.startsWith('8')) {
    digits = `628${digits.slice(1)}`;
  } else if (digits.startsWith('0')) {
    digits = `62${digits.slice(1)}`;
  }
  return digits;
}

/**
 * Check single raw phone cell against Indonesian WhatsApp Blast validity rules (mirrors cek_landlord_contact.py)
 */
export function inspectPhoneCell(raw: unknown): {
  kind: ContactIssueKind;
  reason: string;
  normalized: string;
} {
  if (raw === null || raw === undefined) {
    return { kind: 'empty', reason: 'Kosong / null', normalized: '' };
  }
  let s = String(raw).trim();
  if (s.endsWith('.0')) s = s.slice(0, -2);
  if (!s || ['nan', 'none', '-', 'n/a', 'na'].includes(s.toLowerCase())) {
    return { kind: 'empty', reason: 'Kosong / null', normalized: '' };
  }

  if (/[,;/\n]/.test(s)) {
    const parts = s
      .split(/[,;/\n]/)
      .map((p) => p.trim())
      .filter(Boolean);
    if (parts.length > 1) {
      const m = s.match(/[,;/]/);
      const sep = m ? m[0] : 'newline';
      return {
        kind: 'format',
        reason: `Berisi beberapa nomor (pemisah: '${sep}')`,
        normalized: '',
      };
    }
    if (parts.length === 1) s = parts[0];
  }

  const digits = s.replace(/\D/g, '');
  if (!digits) {
    return { kind: 'format', reason: 'Tidak mengandung digit angka', normalized: '' };
  }
  if (digits.length < MIN_PHONE_DIGITS) {
    return {
      kind: 'format',
      reason: `Terlalu pendek (${digits.length} digit, min ${MIN_PHONE_DIGITS})`,
      normalized: normalizePhoneId(s),
    };
  }
  if (digits.length > MAX_PHONE_DIGITS) {
    return {
      kind: 'format',
      reason: `Terlalu panjang (${digits.length} digit, maks ${MAX_PHONE_DIGITS})`,
      normalized: normalizePhoneId(s),
    };
  }

  const valid =
    digits.startsWith('08') ||
    digits.startsWith('628') ||
    (digits.startsWith('62') && digits.length >= 11) ||
    (digits.startsWith('8') && digits.length >= 9);

  if (!valid) {
    return {
      kind: 'format',
      reason: `Bukan format nomor Indonesia (awalan: '${digits.slice(0, 5)}')`,
      normalized: normalizePhoneId(s),
    };
  }

  return {
    kind: 'valid',
    reason: 'Siap Broadcast (Valid)',
    normalized: normalizePhoneId(s),
  };
}

export function detectColumnsFromHeaders(headers: string[]): DetectedColumns {
  const findCol = (keywords: string[]): string | null => {
    for (const kw of keywords) {
      const exact = headers.find((h) => normalizeWs(h) === kw);
      if (exact) return exact;
    }
    for (const kw of keywords) {
      const normKw = stripNonAlnum(kw);
      const exactNorm = headers.find((h) => stripNonAlnum(h) === normKw);
      if (exactNorm) return exactNorm;
    }
    for (const kw of keywords) {
      const partial = headers.find((h) => normalizeWs(h).includes(kw));
      if (partial) return partial;
    }
    return null;
  };

  return {
    phoneCol: findCol(CONTACT_KEYWORDS),
    landlordCol: findCol(LANDLORD_KEYWORDS),
    siteCol: findCol(SITE_KEYWORDS),
    pidCol: findCol(PID_KEYWORDS),
    areaCol: findCol(['area']),
    regionalCol: findCol(REGIONAL_KEYWORDS),
  };
}

export function parseContactSheetFromBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  preferredSheet?: string,
): ParsedSheetTable {
  const wb = XLSX.read(buffer, { type: 'array', raw: false });
  const sheetNames = wb.SheetNames;
  const activeSheet =
    preferredSheet && sheetNames.includes(preferredSheet) ? preferredSheet : sheetNames[0];
  const ws = wb.Sheets[activeSheet];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });

  if (aoa.length === 0) {
    return { fileName, sheetNames, activeSheet, headerRowIndex: 0, headers: [], rows: [] };
  }

  // Scan top 10 rows to auto-detect header row (matching find_header_row)
  let headerRowIndex = 0;
  for (let r = 0; r < Math.min(10, aoa.length); r += 1) {
    const vals = (aoa[r] || []).map((v) => normalizeWs(v));
    const hasContact = CONTACT_KEYWORDS.some((kw) => vals.some((v) => v === kw || v.includes(kw)));
    const hasCore = vals.some((v) => v.includes('site name') || v.includes('project id') || v.includes('landlord'));
    if (hasContact || hasCore) {
      headerRowIndex = r;
      break;
    }
  }

  const rawHeaders = aoa[headerRowIndex] || [];
  const seen = new Map<string, number>();
  const headers = rawHeaders.map((h, idx) => {
    const base = String(h ?? '').trim() || `Kolom_${idx + 1}`;
    const c = seen.get(base) ?? 0;
    seen.set(base, c + 1);
    return c === 0 ? base : `${base} (${c + 1})`;
  });

  const rows: Record<string, string>[] = [];
  for (let r = headerRowIndex + 1; r < aoa.length; r += 1) {
    const rawRow = aoa[r] || [];
    const hasAny = rawRow.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasAny) continue;
    const obj: Record<string, string> = {};
    headers.forEach((h, cIdx) => {
      obj[h] = String(rawRow[cIdx] ?? '').trim();
    });
    rows.push(obj);
  }

  return { fileName, sheetNames, activeSheet, headerRowIndex, headers, rows };
}

/**
 * Evaluate contact format anomalies AND within-file phone duplicates with differing landlord/site parameters.
 */
export function runContactValidation(
  table: ParsedSheetTable,
  cols: DetectedColumns,
): ValidationReport {
  const checked: CheckedContactRow[] = table.rows.map((rawRow, idx) => {
    const rowNumber = table.headerRowIndex + 2 + idx;
    const rawPhone = cols.phoneCol ? rawRow[cols.phoneCol] ?? '' : '';
    const landlordName = cols.landlordCol ? rawRow[cols.landlordCol] ?? '' : '';
    const siteName = cols.siteCol ? rawRow[cols.siteCol] ?? '' : '';
    const pid = cols.pidCol ? rawRow[cols.pidCol] ?? '' : '';
    const regional = cols.regionalCol ? rawRow[cols.regionalCol] ?? '' : '';

    const check = inspectPhoneCell(rawPhone);
    return {
      rowNumber,
      rawPhone,
      normalizedPhone: check.normalized,
      landlordName,
      siteName,
      pid,
      regional,
      issueKind: check.kind,
      reason: check.reason,
      waLink: check.kind === 'valid' ? `https://wa.me/${check.normalized}` : '',
      rawRow,
    };
  });

  // Detect within-file duplicate phone numbers with different Landlord or Site
  const byPhone = new Map<string, CheckedContactRow[]>();
  for (const row of checked) {
    if (row.normalizedPhone.length >= 7) {
      const list = byPhone.get(row.normalizedPhone) || [];
      list.push(row);
      byPhone.set(row.normalizedPhone, list);
    }
  }

  const conflicts: PhoneConflictCase[] = [];
  for (const [phone, group] of byPhone.entries()) {
    if (group.length < 2) continue;
    for (let i = 0; i < group.length; i += 1) {
      for (let j = i + 1; j < group.length; j += 1) {
        const r1 = group[i];
        const r2 = group[j];
        const l1 = normalizeWs(r1.landlordName);
        const l2 = normalizeWs(r2.landlordName);
        const s1 = normalizeWs(r1.siteName);
        const s2 = normalizeWs(r2.siteName);

        const sameLandlord = Boolean(l1 && l2 && l1 === l2);
        const sameSite = Boolean(s1 && s2 && s1 === s2);
        if (sameLandlord && sameSite) continue;

        let kategoriKasus: string;
        let kodeKasus: ConflictCaseCode;
        let urgensi: ConflictUrgency;

        if (!sameLandlord && !sameSite) {
          kategoriKasus = 'Phone SAMA | Landlord BEDA | Site BEDA';
          kodeKasus = 'PHONE_SAMA_SEMUA_LAIN_BEDA';
          urgensi = 'TINGGI';
        } else if (!sameLandlord) {
          kategoriKasus = 'Phone SAMA | Landlord BEDA | Site Sama';
          kodeKasus = 'PHONE_SAMA_LANDLORD_BEDA';
          urgensi = 'SEDANG';
        } else {
          kategoriKasus = 'Phone SAMA | Landlord Sama | Site BEDA';
          kodeKasus = 'PHONE_SAMA_SITE_BEDA';
          urgensi = 'INFO';
        }

        conflicts.push({
          kategoriKasus,
          kodeKasus,
          urgensi,
          normalizedPhone: phone,
          statusPhone: 'SAMA',
          statusLandlord: sameLandlord ? 'SAMA' : 'BEDA',
          statusSite: sameSite ? 'SAMA' : 'BEDA',
          baris1: r1.rowNumber,
          baris2: r2.rowNumber,
          phone1: r1.rawPhone,
          phone2: r2.rawPhone,
          landlord1: r1.landlordName || '-',
          landlord2: r2.landlordName || '-',
          site1: r1.siteName || '-',
          site2: r2.siteName || '-',
        });
      }
    }
  }

  return {
    totalRows: checked.length,
    validCount: checked.filter((r) => r.issueKind === 'valid').length,
    formatAnomalyCount: checked.filter((r) => r.issueKind === 'format').length,
    emptyCount: checked.filter((r) => r.issueKind === 'empty').length,
    rows: checked,
    conflicts,
  };
}

/** Compare 2 separate Excel/CSV files for phone numbers matching across files with differing parameters */
export function compareTwoContactFiles(
  table1: ParsedSheetTable,
  cols1: DetectedColumns,
  table2: ParsedSheetTable,
  cols2: DetectedColumns,
): PhoneConflictCase[] {
  const map2 = new Map<string, { idx: number; rawPhone: string; landlord: string; site: string }[]>();
  table2.rows.forEach((r, i) => {
    const rawP = cols2.phoneCol ? r[cols2.phoneCol] ?? '' : '';
    const normP = normalizePhoneId(rawP);
    if (normP.length < 7) return;
    const arr = map2.get(normP) || [];
    arr.push({
      idx: table2.headerRowIndex + 2 + i,
      rawPhone: rawP,
      landlord: cols2.landlordCol ? r[cols2.landlordCol] ?? '' : '',
      site: cols2.siteCol ? r[cols2.siteCol] ?? '' : '',
    });
    map2.set(normP, arr);
  });

  const cases: PhoneConflictCase[] = [];
  table1.rows.forEach((r1, i1) => {
    const rawP1 = cols1.phoneCol ? r1[cols1.phoneCol] ?? '' : '';
    const normP1 = normalizePhoneId(rawP1);
    const list2 = map2.get(normP1);
    if (!normP1 || !list2) return;

    const lRaw1 = cols1.landlordCol ? r1[cols1.landlordCol] ?? '' : '';
    const sRaw1 = cols1.siteCol ? r1[cols1.siteCol] ?? '' : '';
    const l1 = normalizeWs(lRaw1);
    const s1 = normalizeWs(sRaw1);

    for (const r2 of list2) {
      const l2 = normalizeWs(r2.landlord);
      const s2 = normalizeWs(r2.site);
      const sameLandlord = Boolean(l1 && l2 && l1 === l2);
      const sameSite = Boolean(s1 && s2 && s1 === s2);
      if (sameLandlord && sameSite) continue;

      let kategoriKasus: string;
      let kodeKasus: ConflictCaseCode;
      let urgensi: ConflictUrgency;
      if (!sameLandlord && !sameSite) {
        kategoriKasus = 'Phone SAMA | Landlord BEDA | Site BEDA';
        kodeKasus = 'PHONE_SAMA_SEMUA_LAIN_BEDA';
        urgensi = 'TINGGI';
      } else if (!sameLandlord) {
        kategoriKasus = 'Phone SAMA | Landlord BEDA | Site Sama';
        kodeKasus = 'PHONE_SAMA_LANDLORD_BEDA';
        urgensi = 'SEDANG';
      } else {
        kategoriKasus = 'Phone SAMA | Landlord Sama | Site BEDA';
        kodeKasus = 'PHONE_SAMA_SITE_BEDA';
        urgensi = 'INFO';
      }

      cases.push({
        kategoriKasus,
        kodeKasus,
        urgensi,
        normalizedPhone: normP1,
        statusPhone: 'SAMA',
        statusLandlord: sameLandlord ? 'SAMA' : 'BEDA',
        statusSite: sameSite ? 'SAMA' : 'BEDA',
        baris1: table1.headerRowIndex + 2 + i1,
        baris2: r2.idx,
        phone1: rawP1,
        phone2: r2.rawPhone,
        landlord1: lRaw1 || '-',
        landlord2: r2.landlord || '-',
        site1: sRaw1 || '-',
        site2: r2.site || '-',
      });
    }
  });

  return cases;
}

function formatWaExportLabel(status: WaRegistrationStatus | undefined): string {
  if (status === 'registered') return 'Terdaftar WA';
  if (status === 'unregistered') return 'Tidak Terdaftar WA';
  if (status === 'error') return 'Gagal Dicek';
  return 'Belum Dicek';
}

export function buildValidationExcelWorkbook(
  table: ParsedSheetTable,
  report: ValidationReport,
  waStatusMap?: Record<string, WaRegistrationStatus>,
): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const baseHeaders = table.headers.length > 0 ? table.headers : ['No HP', 'Landlord', 'Site'];

  const makeRows = (subset: CheckedContactRow[], extraHeaders: string[], extraCols: (r: CheckedContactRow) => string[]) => {
    const hdr = [...baseHeaders, ...extraHeaders];
    const aoa: (string | number)[][] = [hdr];
    for (const item of subset) {
      aoa.push([
        ...baseHeaders.map((h) => item.rawRow[h] ?? ''),
        ...extraCols(item),
      ]);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = hdr.map((h) => ({ wch: Math.max(15, h.length + 3) }));
    return ws;
  };

  const validFormatRows = report.rows.filter((r) => r.issueKind === 'valid');
  const unregisteredWaRows = waStatusMap
    ? validFormatRows.filter((r) => waStatusMap[r.normalizedPhone] === 'unregistered')
    : [];
  const validRows = waStatusMap
    ? validFormatRows.filter((r) => waStatusMap[r.normalizedPhone] !== 'unregistered')
    : validFormatRows;
  const formatRows = report.rows.filter((r) => r.issueKind === 'format');
  const emptyRows = report.rows.filter((r) => r.issueKind === 'empty');

  XLSX.utils.book_append_sheet(
    wb,
    makeRows(
      validRows,
      ['Nomor_Standar_WA', 'Status_Terdaftar_WA', 'Link_WA'],
      (r) => [
        r.normalizedPhone,
        formatWaExportLabel(waStatusMap?.[r.normalizedPhone]),
        r.waLink,
      ],
    ),
    'VALID',
  );
  if (unregisteredWaRows.length > 0) {
    XLSX.utils.book_append_sheet(
      wb,
      makeRows(
        unregisteredWaRows,
        ['Nomor_Standar_WA', 'Status_Terdaftar_WA', 'Link_WA'],
        (r) => [r.normalizedPhone, 'Tidak Terdaftar WA', r.waLink],
      ),
      'WA_TIDAK_TERDAFTAR',
    );
  }
  XLSX.utils.book_append_sheet(
    wb,
    makeRows(formatRows, ['Alasan_Anomali'], (r) => [r.reason]),
    'MERAH_FORMAT_SALAH',
  );
  XLSX.utils.book_append_sheet(
    wb,
    makeRows(emptyRows, ['Alasan_Anomali'], (r) => [r.reason]),
    'BIRU_KOSONG',
  );

  if (report.conflicts.length > 0) {
    const conflictAoa: (string | number)[][] = [
      [
        'Urgensi',
        'Kategori Kasus',
        'Nomor Standar',
        'Baris 1',
        'Landlord 1',
        'Site 1',
        'Baris 2',
        'Landlord 2',
        'Site 2',
      ],
      ...report.conflicts.map((c) => [
        c.urgensi,
        c.kategoriKasus,
        c.normalizedPhone,
        c.baris1,
        c.landlord1,
        c.site1,
        c.baris2,
        c.landlord2,
        c.site2,
      ]),
    ];
    const wsConf = XLSX.utils.aoa_to_sheet(conflictAoa);
    wsConf['!cols'] = conflictAoa[0].map((h) => ({ wch: Math.max(15, String(h).length + 4) }));
    XLSX.utils.book_append_sheet(wb, wsConf, 'Konflik_Nomor_Sama');
  }

  return wb;
}

function getFinalSummaryStatus(
  row: CheckedContactRow,
  waStatus: WaRegistrationStatus,
): string {
  if (row.issueKind === 'empty') return 'TIDAK VALID (KOSONG)';
  if (row.issueKind === 'format') return 'TIDAK VALID (FORMAT SALAH)';
  if (waStatus === 'registered') return 'VALID & TERDAFTAR WA';
  if (waStatus === 'unregistered') return 'TIDAK TERDAFTAR WA';
  if (waStatus === 'error') return 'FORMAT VALID (GAGAL CEK WA)';
  return 'FORMAT VALID (BELUM CEK WA)';
}

/**
 * Output 1: Original file columns with rows marked as unregistered on WhatsApp removed.
 */
export function buildCleanedOriginalWorkbook(
  table: ParsedSheetTable,
  report: ValidationReport,
  waStatusMap: Record<string, WaRegistrationStatus> = {},
): { workbook: XLSX.WorkBook; keptCount: number; removedCount: number } {
  const wb = XLSX.utils.book_new();
  const baseHeaders = table.headers.length > 0 ? table.headers : ['No HP', 'Landlord', 'Site'];

  const keptRows = report.rows.filter((r) => {
    if (r.issueKind !== 'valid' || !r.normalizedPhone) return true;
    return waStatusMap[r.normalizedPhone] !== 'unregistered';
  });
  const removedCount = report.rows.length - keptRows.length;

  const aoa: string[][] = [
    baseHeaders,
    ...keptRows.map((item) => baseHeaders.map((h) => item.rawRow[h] ?? '')),
  ];

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (let r = 1; r < aoa.length; r += 1) {
    for (let c = 0; c < baseHeaders.length; c += 1) {
      const val = aoa[r][c];
      if (typeof val === 'string' && /^0\d{7,}$/.test(val)) {
        const addr = XLSX.utils.encode_cell({ r, c });
        if (ws[addr]) ws[addr].t = 's';
      }
    }
  }
  ws['!cols'] = baseHeaders.map((h) => ({ wch: Math.max(15, h.length + 3) }));

  const sheetTitle = (table.activeSheet || 'Data_Bersih').slice(0, 31);
  XLSX.utils.book_append_sheet(wb, ws, sheetTitle);

  return { workbook: wb, keptCount: keptRows.length, removedCount };
}

/**
 * Output 2: Full summary workbook showing every number's format & WhatsApp registration status.
 */
export function buildSummaryReportWorkbook(
  table: ParsedSheetTable,
  report: ValidationReport,
  waStatusMap: Record<string, WaRegistrationStatus> = {},
): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();

  const registeredCount = report.rows.filter(
    (r) => r.issueKind === 'valid' && waStatusMap[r.normalizedPhone] === 'registered',
  ).length;
  const unregisteredCount = report.rows.filter(
    (r) => r.issueKind === 'valid' && waStatusMap[r.normalizedPhone] === 'unregistered',
  ).length;
  const uncheckedCount = report.rows.filter(
    (r) =>
      r.issueKind === 'valid' &&
      waStatusMap[r.normalizedPhone] !== 'registered' &&
      waStatusMap[r.normalizedPhone] !== 'unregistered',
  ).length;

  const statsAoa: (string | number)[][] = [
    ['Parameter Ringkasan', 'Jumlah / Nilai'],
    ['Nama File Sumber', table.fileName],
    ['Total Baris Data', report.totalRows],
    ['Format Nomor Valid (Indonesia)', report.validCount],
    ['Terdaftar di WhatsApp (Aktif)', registeredCount],
    ['Tidak Terdaftar di WhatsApp (Dihapus di Output 1)', unregisteredCount],
    ['Format Valid - Belum Dicek WA', uncheckedCount],
    ['Format Salah (Merah)', report.formatAnomalyCount],
    ['Nomor Kosong (Biru)', report.emptyCount],
    ['Duplikat Nomor HP Parameter Beda', report.conflicts.length],
  ];
  const wsStats = XLSX.utils.aoa_to_sheet(statsAoa);
  wsStats['!cols'] = [{ wch: 46 }, { wch: 28 }];
  XLSX.utils.book_append_sheet(wb, wsStats, 'Ringkasan_Statistik');

  const allHeader = [
    'Baris_Asli',
    'PID',
    'Site_Name',
    'Landlord',
    'Nomor_Asli',
    'Nomor_Standar_628',
    'Validitas_Format',
    'Status_WA',
    'Status_Akhir',
    'Keterangan',
    'Link_wa_me',
  ];
  const allAoa: (string | number)[][] = [
    allHeader,
    ...report.rows.map((r) => {
      const waSt: WaRegistrationStatus = r.normalizedPhone
        ? waStatusMap[r.normalizedPhone] || 'unchecked'
        : 'unchecked';
      const formatLabel =
        r.issueKind === 'valid'
          ? 'Valid'
          : r.issueKind === 'format'
            ? 'Format Salah'
            : 'Kosong';
      const waLabel = r.issueKind === 'valid' ? formatWaExportLabel(waSt) : '-';
      return [
        r.rowNumber,
        r.pid || '-',
        r.siteName || '-',
        r.landlordName || '-',
        r.rawPhone || '-',
        r.normalizedPhone || '-',
        formatLabel,
        waLabel,
        getFinalSummaryStatus(r, waSt),
        r.reason,
        r.waLink || '-',
      ];
    }),
  ];
  const wsAll = XLSX.utils.aoa_to_sheet(allAoa);
  wsAll['!cols'] = [
    { wch: 11 },
    { wch: 16 },
    { wch: 24 },
    { wch: 24 },
    { wch: 18 },
    { wch: 18 },
    { wch: 15 },
    { wch: 20 },
    { wch: 28 },
    { wch: 30 },
    { wch: 30 },
  ];
  XLSX.utils.book_append_sheet(wb, wsAll, 'Semua_Nomor_Ringkasan');

  // Append breakdown sheets from validation workbook
  const detailWb = buildValidationExcelWorkbook(table, report, waStatusMap);
  for (const name of detailWb.SheetNames) {
    XLSX.utils.book_append_sheet(wb, detailWb.Sheets[name], name);
  }

  return wb;
}

export function buildContactTemplateWorkbook(): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const headers = [
    'Project ID Reference',
    'Site Name',
    'Region',
    'New Landlord Name',
    'Phone Number',
    'New Lease Price/DPP',
    'Renewal End Date',
    'Batch',
  ];
  const sample = [
    ['21TS08B0001', 'CONTOH SITE SUMEDANG', '05.JABAR', 'Bapak Contoh A', '081234567890', '45.000.000', '2027-02-15', 'Batch 1.1'],
    ['21TS08B0002', 'CONTOH SITE BREBES', '06.JATENG', 'Ibu Contoh B', '08129999 / 0813', '35.000.000', '2027-03-01', 'Batch 1.1'],
    ['21TS08B0003', 'CONTOH SITE GARUT', '05.JABAR', 'Bapak Contoh C (Duplikat)', '6281234567890', '50.000.000', '2027-04-10', 'Batch 1.1'],
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, ...sample]);
  ws['!cols'] = headers.map((h) => ({ wch: Math.max(18, h.length + 4) }));
  XLSX.utils.book_append_sheet(wb, ws, 'Kontak Landlord');
  return wb;
}
