import * as XLSX from 'xlsx';

import {
  BroadcastQueueItem,
  CheckedContactRow,
  ParsedSheetTable,
  WaRegistrationStatus,
} from '../types';
import { normalizePhoneId } from './contactValidator';

export const LANDLINK_TARGET_COLUMNS = [
  'Workflow State',
  'Renewal ID',
  'Name',
  'Project ID Reference',
  'Site Name',
  'Area',
  'Region',
  'Renewal Start Date',
  'Renewal End Date',
  'New Lease Price/DPP',
  'Kategori Lahan',
  'New Landlord Name',
  'NIK',
  'Phone Number',
  'Religion',
  'Date of Birthday',
  'Last Education',
  'Batch',
] as const;

export interface MessageTemplatePreset {
  id: string;
  label: string;
  body: string;
}

export const MESSAGE_PRESETS: MessageTemplatePreset[] = [
  {
    id: 'pembayaran',
    label: 'Konfirmasi Pembayaran Sewa Lahan',
    body: `Selamat pagi/siang Bapak/Ibu {nama_landlord},\n\nKami dari Tim Asset Management menginformasikan terkait pembayaran sewa lahan site *{site_name}* (PID: {pid}, Regional {regional}).\n\nMohon konfirmasi kesesuaian data rekening penerima agar proses administrasi berjalan lancar. Terima kasih atas kerja samanya.`,
  },
  {
    id: 'perpanjangan',
    label: 'Pengingat Perpanjangan Kontrak PKS',
    body: `Yth. Bapak/Ibu {nama_landlord},\n\nPerjanjian sewa lahan site *{site_name}* (PID: {pid}) akan berakhir pada *{tanggal_berakhir}*. Tim RO kami akan segera menghubungi Bapak/Ibu untuk pembahasan perpanjangan kontrak selanjutnya.\n\nTerima kasih.`,
  },
  {
    id: 'kelengkapan',
    label: 'Follow-Up Kelengkapan Berkas Legal',
    body: `Halo Bapak/Ibu {nama_landlord},\n\nUntuk kelanjutan proses administrasi site *{site_name}* ({pid}), mohon bantuan melengkapi salinan KTP/NPWP dan dokumen alas hak terbaru.\n\nTerima kasih.`,
  },
];

function findColumnIgnoreCase(
  headers: string[],
  candidates: string[],
  allowSubstring = true,
): string | null {
  const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');
  for (const c of candidates) {
    const target = norm(c);
    const hit = headers.find((h) => norm(h) === target);
    if (hit) return hit;
  }
  if (!allowSubstring) return null;
  for (const c of candidates) {
    const target = norm(c);
    const hit = headers.find((h) => norm(h).includes(target));
    if (hit) return hit;
  }
  return null;
}

/** Build lookup map (pid -> RENEWAL-xx, site -> RENEWAL-xx) from reference workbooks */
export function buildRenewalNameLookup(refTables: ParsedSheetTable[]): {
  byPid: Map<string, string>;
  bySite: Map<string, string>;
} {
  const byPid = new Map<string, string>();
  const bySite = new Map<string, string>();

  for (const tbl of refTables) {
    const nameCol = findColumnIgnoreCase(tbl.headers, ['name'], false);
    const pidCol = findColumnIgnoreCase(tbl.headers, ['project id reference', 'pid', 'project id']);
    const siteCol = findColumnIgnoreCase(tbl.headers, ['site name', 'nama site']);
    if (!nameCol) continue;

    for (const row of tbl.rows) {
      const nameVal = (row[nameCol] || '').trim();
      if (!nameVal.toUpperCase().includes('RENEWAL')) continue;
      if (pidCol && row[pidCol]?.trim()) byPid.set(row[pidCol].trim(), nameVal);
      if (siteCol && row[siteCol]?.trim()) bySite.set(row[siteCol].trim(), nameVal);
    }
  }
  return { byPid, bySite };
}

/**
 * Format arbitrary table into the 18-column Land-Link SIAP_IMPORT workbook + optional batch splitting
 */
export function buildSiapImportWorkbook(
  table: ParsedSheetTable,
  options: {
    lookup?: { byPid: Map<string, string>; bySite: Map<string, string> };
    splitBatchSize?: number; // e.g., 150 or 0 for single sheet
    batchPrefix?: string;
    normalizePhonesTo62?: boolean;
  } = {},
): { workbook: XLSX.WorkBook; totalRows: number; matchedNameCount: number; sheetCount: number } {
  const {
    lookup,
    splitBatchSize = 150,
    batchPrefix = 'Batch 1.',
    normalizePhonesTo62 = false,
  } = options;

  const cleanPrefix = batchPrefix.trim().endsWith('.') ? batchPrefix.trim() : `${batchPrefix.trim()}.`;

  // Map each target column to source header
  const colMap = new Map<string, string | null>();
  for (const target of LANDLINK_TARGET_COLUMNS) {
    if (target === 'Workflow State' || target === 'Renewal ID') {
      colMap.set(target, null);
      continue;
    }
    const aliases =
      target === 'Project ID Reference'
        ? ['Project ID Reference', 'PID', 'Project ID']
        : target === 'Site Name'
          ? ['Site Name', 'Nama Site', 'SiteName']
          : target === 'New Landlord Name'
            ? ['New Landlord Name', 'Landlord Name', 'Landlord', 'Nama Landlord']
            : target === 'Phone Number'
              ? ['Phone Number', 'LL CONTACT NUMBER 1', 'No HP', 'Phone']
              : target === 'Region'
                ? ['Region', 'Regional']
                : [target];
    colMap.set(target, findColumnIgnoreCase(table.headers, aliases, target !== 'Name'));
  }

  let matchedNameCount = 0;
  const formattedRows: string[][] = table.rows.map((row) => {
    const pidVal = (colMap.get('Project ID Reference') ? row[colMap.get('Project ID Reference')!] : '') || '';
    const siteVal = (colMap.get('Site Name') ? row[colMap.get('Site Name')!] : '') || '';

    return LANDLINK_TARGET_COLUMNS.map((target) => {
      if (target === 'Workflow State' || target === 'Renewal ID') return '';
      if (target === 'Name') {
        const srcCol = colMap.get('Name');
        const direct = srcCol ? (row[srcCol] || '').trim() : '';
        if (direct.toUpperCase().includes('RENEWAL')) {
          matchedNameCount += 1;
          return direct;
        }
        const viaPid = pidVal.trim() ? lookup?.byPid.get(pidVal.trim()) : undefined;
        const viaSite = siteVal.trim() ? lookup?.bySite.get(siteVal.trim()) : undefined;
        const resolved = viaPid || viaSite || direct;
        if (resolved) matchedNameCount += 1;
        return resolved;
      }

      const srcCol = colMap.get(target);
      let val = srcCol ? (row[srcCol] ?? '').trim() : '';
      if (target === 'Phone Number') {
        if (!val || val.toLowerCase() === 'nan') return '-';
        if (normalizePhonesTo62) {
          const norm = normalizePhoneId(val);
          return norm || val;
        }
      }
      return val;
    });
  });

  const wb = XLSX.utils.book_new();
  const headers = [...LANDLINK_TARGET_COLUMNS];
  const chunkSize = splitBatchSize > 0 ? splitBatchSize : Math.max(1, formattedRows.length);
  const totalChunks = Math.max(1, Math.ceil(formattedRows.length / chunkSize));
  const batchIdx = headers.indexOf('Batch');

  for (let c = 0; c < totalChunks; c += 1) {
    const slice = formattedRows.slice(c * chunkSize, (c + 1) * chunkSize);
    const sheetTitle = `${cleanPrefix}${c + 1}`.slice(0, 31);
    const aoa: string[][] = [
      headers,
      ...slice.map((r) => {
        const copy = [...r];
        if (splitBatchSize > 0 && batchIdx >= 0) {
          copy[batchIdx] = sheetTitle;
        }
        return copy;
      }),
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    // Keep Phone Number & NIK explicitly as text cells so leading 0 / 16 digits never become scientific notation
    const phoneIdx = headers.indexOf('Phone Number');
    const nikIdx = headers.indexOf('NIK');
    for (let r = 1; r < aoa.length; r += 1) {
      for (const idx of [phoneIdx, nikIdx]) {
        if (idx >= 0) {
          const addr = XLSX.utils.encode_cell({ r, c: idx });
          if (ws[addr]) ws[addr].t = 's';
        }
      }
    }
    ws['!cols'] = headers.map((h) => ({ wch: Math.max(16, h.length + 3) }));
    XLSX.utils.book_append_sheet(wb, ws, sheetTitle);
  }

  return { workbook: wb, totalRows: formattedRows.length, matchedNameCount, sheetCount: totalChunks };
}

export function renderWaTemplate(template: string, row: CheckedContactRow): string {
  const findExtra = (keys: string[]) => {
    for (const k of Object.keys(row.rawRow)) {
      const nk = k.toLowerCase();
      if (keys.some((kw) => nk.includes(kw))) {
        const v = (row.rawRow[k] || '').trim();
        if (v) return v;
      }
    }
    return '-';
  };

  const map: Record<string, string> = {
    '{nama_landlord}': row.landlordName || 'Bapak/Ibu Pemilik Lahan',
    '{site_name}': row.siteName || '-',
    '{pid}': row.pid || '-',
    '{regional}': row.regional || '-',
    '{no_hp}': row.normalizedPhone || row.rawPhone || '-',
    '{nominal}': findExtra(['price', 'harga', 'nilai', 'nominal', 'dpp']),
    '{tanggal_berakhir}': findExtra(['end date', 'berakhir', 'expired', 'end']),
  };

  let out = template;
  for (const [token, replacement] of Object.entries(map)) {
    out = out.split(token).join(replacement);
  }
  return out;
}

export function buildBroadcastQueue(
  rows: CheckedContactRow[],
  template: string,
  waStatusMap?: Record<string, WaRegistrationStatus>,
): BroadcastQueueItem[] {
  return rows.map((row) => {
    const messageText = renderWaTemplate(template, row);
    const waStatus: WaRegistrationStatus = row.normalizedPhone
      ? waStatusMap?.[row.normalizedPhone] || 'unchecked'
      : 'unchecked';
    const validPhone =
      row.issueKind === 'valid' &&
      Boolean(row.normalizedPhone) &&
      waStatus !== 'unregistered';
    const waUrl =
      row.issueKind === 'valid' && Boolean(row.normalizedPhone)
        ? `https://wa.me/${row.normalizedPhone}?text=${encodeURIComponent(messageText)}`
        : '';

    return {
      id: `row-${row.rowNumber}-${row.pid || row.siteName}`,
      rowNumber: row.rowNumber,
      pid: row.pid || '-',
      siteName: row.siteName || '-',
      landlordName: row.landlordName || '-',
      regional: row.regional || '-',
      normalizedPhone: row.normalizedPhone,
      rawPhone: row.rawPhone,
      validPhone,
      reason: waStatus === 'unregistered' ? 'Tidak terdaftar di WhatsApp' : row.reason,
      extraVars: row.rawRow,
      messageText,
      waUrl,
      waStatus,
      deliveryState: waStatus === 'unregistered' ? 'GAGAL_NOMOR' : 'BELUM_DIKIRIM',
    };
  });
}

export function buildBroadcastLogWorkbook(items: BroadcastQueueItem[]): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const rows: (string | number)[][] = [
    [
      'Baris',
      'PID',
      'Nama Site',
      'Landlord',
      'Regional',
      'Nomor WA (628)',
      'Validitas Kontak',
      'Status Broadcast',
      'Link Direct WA',
      'Isi Pesan',
    ],
    ...items.map((it) => [
      it.rowNumber,
      it.pid,
      it.siteName,
      it.landlordName,
      it.regional,
      it.normalizedPhone || it.rawPhone || '-',
      it.validPhone ? 'VALID' : `ANOMALI: ${it.reason}`,
      it.deliveryState === 'TERKIRIM'
        ? 'Terkirim'
        : it.deliveryState === 'GAGAL_NOMOR'
          ? 'Gagal / Nomor Mati'
          : 'Belum Dikirim',
      it.waUrl || '-',
      it.messageText,
    ]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [
    { wch: 7 },
    { wch: 15 },
    { wch: 24 },
    { wch: 24 },
    { wch: 14 },
    { wch: 16 },
    { wch: 24 },
    { wch: 18 },
    { wch: 36 },
    { wch: 52 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'Laporan_Broadcast_WA');
  return wb;
}
