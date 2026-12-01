import { useState } from 'react';
import * as XLSX from 'xlsx';
import {
  CheckCircle2,
  Database,
  Download,
  FileSpreadsheet,
  Layers,
  UploadCloud,
} from 'lucide-react';

import { detectColumnsFromHeaders, normalizePhoneId, parseContactSheetFromBuffer } from '../engine/contactValidator';
import {
  buildRenewalNameLookup,
  buildSiapImportWorkbook,
  LANDLINK_TARGET_COLUMNS,
} from '../engine/broadcastStudio';
import { ParsedSheetTable, WaRegistrationStatus } from '../types';

interface FormatterWorkspaceProps {
  activeTable: ParsedSheetTable | null;
  phoneCol?: string | null;
  waStatusMap?: Record<string, WaRegistrationStatus>;
}

export default function FormatterWorkspace({
  activeTable,
  phoneCol,
  waStatusMap,
}: FormatterWorkspaceProps) {
  const [localTable, setLocalTable] = useState<ParsedSheetTable | null>(null);
  const [refTables, setRefTables] = useState<ParsedSheetTable[]>([]);
  const [splitBatchSize, setSplitBatchSize] = useState(150);
  const [batchPrefix, setBatchPrefix] = useState('Batch 2.');
  const [normalizePhones, setNormalizePhones] = useState(true);
  const [excludeUnregisteredWa, setExcludeUnregisteredWa] = useState(true);
  const [lastExportMeta, setLastExportMeta] = useState<{
    rows: number;
    matched: number;
    sheets: number;
    removed: number;
  } | null>(null);

  const table = localTable ?? activeTable;

  const handleUploadSource = async (file: File | null) => {
    if (!file) return;
    const buf = await file.arrayBuffer();
    setLocalTable(parseContactSheetFromBuffer(buf, file.name));
  };

  const handleUploadReferences = async (files: FileList | null) => {
    if (!files) return;
    const parsed: ParsedSheetTable[] = [];
    for (const f of Array.from(files)) {
      const buf = await f.arrayBuffer();
      parsed.push(parseContactSheetFromBuffer(buf, f.name));
    }
    setRefTables((prev) => [...prev, ...parsed]);
  };

  const handleGenerateExport = () => {
    if (!table) return;
    const effectivePhoneCol =
      (!localTable && phoneCol) || detectColumnsFromHeaders(table.headers).phoneCol;
    let filteredTable = table;
    let removed = 0;

    if (excludeUnregisteredWa && waStatusMap && effectivePhoneCol) {
      const kept = table.rows.filter((row) => {
        const norm = normalizePhoneId(row[effectivePhoneCol] ?? '');
        return !norm || waStatusMap[norm] !== 'unregistered';
      });
      removed = table.rows.length - kept.length;
      filteredTable = { ...table, rows: kept };
    }

    const lookup = refTables.length > 0 ? buildRenewalNameLookup(refTables) : undefined;
    const res = buildSiapImportWorkbook(filteredTable, {
      lookup,
      splitBatchSize,
      batchPrefix,
      normalizePhonesTo62: normalizePhones,
    });
    setLastExportMeta({
      rows: res.totalRows,
      matched: res.matchedNameCount,
      sheets: res.sheetCount,
      removed,
    });
    const stem = table.fileName.replace(/\.[^.]+$/, '');
    XLSX.writeFile(res.workbook, `${stem}_SIAP_IMPORT.xlsx`);
  };

  return (
    <div className="space-y-5">
      <div className="grid gap-4 lg:grid-cols-2">
        {/* Source & Reference Upload */}
        <div className="hub-stagger-1 hub-card space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div>
            <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
              1. Data Sumber &amp; Referensi Kode RENEWAL
            </span>
            <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
              Formatter 18 Kolom Baku Land-Link (SIAP_IMPORT)
            </h2>
            <p className="mt-1 text-xs text-slate-500">
              Menggunakan file aktif dari tab Pre-Check atau unggah file baru, plus opsional file referensi <span className="font-mono-lh">Pasca Pembayaran / Batch</span> untuk lookup kolom <span className="font-mono-lh">Name</span>.
            </p>
          </div>

          <label className="hub-btn group flex cursor-pointer items-center justify-between gap-3 rounded-xl border border-dashed border-slate-300 bg-slate-50 px-4 py-3 hover:border-teal-500 hover:bg-teal-50/40">
            <div className="flex items-center gap-2.5">
              <FileSpreadsheet className="h-5 w-5 text-teal-700 transition-transform duration-200 group-hover:scale-110" />
              <div>
                <p className="text-xs font-bold text-slate-800">
                  {table ? `Aktif: ${table.fileName} (${table.rows.length} baris)` : 'Upload File Data Broadcast (.xlsx / .csv)'}
                </p>
                <p className="text-[11px] text-slate-500">Klik bila ingin mengganti sumber data</p>
              </div>
            </div>
            <span className="rounded-lg bg-teal-950 px-3 py-1 text-[11px] font-bold text-white transition-colors group-hover:bg-teal-800">
              Pilih File
            </span>
            <input
              type="file"
              accept=".xlsx,.xlsm,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                void handleUploadSource(e.target.files?.[0] ?? null);
                e.target.value = '';
              }}
            />
          </label>

          <label className="hub-btn group flex cursor-pointer items-center justify-between gap-3 rounded-xl border border-dashed border-slate-300 bg-slate-50 px-4 py-3 hover:border-teal-500 hover:bg-teal-50/40">
            <div className="flex items-center gap-2.5">
              <Database className="h-5 w-5 text-emerald-600 transition-transform duration-200 group-hover:scale-110" />
              <div>
                <p className="text-xs font-bold text-slate-800">
                  File Referensi Lookup Name ({refTables.length} file dimuat)
                </p>
                <p className="text-[11px] text-slate-500">
                  Opsional: upload Excel Pasca Pembayaran / Database untuk isi kode <span className="font-mono-lh">RENEWAL-xx</span>.
                </p>
              </div>
            </div>
            <span className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-[11px] font-bold text-slate-700 transition-colors group-hover:border-teal-400">
              <UploadCloud className="mr-1 inline h-3.5 w-3.5" /> Tambah Ref
            </span>
            <input
              type="file"
              multiple
              accept=".xlsx,.xlsm,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                void handleUploadReferences(e.target.files);
                e.target.value = '';
              }}
            />
          </label>
        </div>

        {/* Batch Split Options */}
        <div className="hub-stagger-2 hub-card flex flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div className="space-y-4">
            <div>
              <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
                2. Opsi Split Batch &amp; Standarisasi
              </span>
              <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
                Pembagian Sheet Multi-Batch
              </h2>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <label className="text-xs font-semibold text-slate-700">
                Ukuran per Batch (baris)
                <input
                  type="number"
                  min={0}
                  max={2000}
                  value={splitBatchSize}
                  onChange={(e) => setSplitBatchSize(Math.max(0, Number(e.target.value) || 0))}
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-bold text-slate-900 transition-all focus:border-teal-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500/20"
                />
                <span className="mt-1 block text-[10.5px] font-normal text-slate-400">
                  Default 150 baris/sheet (0 = jadikan 1 sheet)
                </span>
              </label>

              <label className="text-xs font-semibold text-slate-700">
                Prefix Nama Sheet &amp; Kolom Batch
                <input
                  type="text"
                  value={batchPrefix}
                  onChange={(e) => setBatchPrefix(e.target.value)}
                  className="font-mono-lh mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-bold text-slate-900 transition-all focus:border-teal-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500/20"
                />
                <span className="mt-1 block text-[10.5px] font-normal text-slate-400">
                  Contoh: Batch 2.1, Batch 2.2, dst.
                </span>
              </label>
            </div>

            <label className="flex cursor-pointer items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-xs font-semibold text-slate-800 transition-colors hover:border-teal-400 hover:bg-teal-50/40">
              <input
                type="checkbox"
                checked={normalizePhones}
                onChange={(e) => setNormalizePhones(e.target.checked)}
                className="h-4 w-4 accent-teal-700"
              />
              Seragamkan kolom Phone Number menjadi awalan 628xxx (aman dari hilang nol)
            </label>

            <label className="flex cursor-pointer items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-xs font-semibold text-slate-800 transition-colors hover:border-teal-400 hover:bg-teal-50/40">
              <input
                type="checkbox"
                checked={excludeUnregisteredWa}
                onChange={(e) => setExcludeUnregisteredWa(e.target.checked)}
                className="h-4 w-4 accent-teal-700"
              />
              Hilangkan otomatis baris yang terdeteksi Tidak Terdaftar WA
            </label>
          </div>

          <div className="mt-4 space-y-2 border-t border-slate-100 pt-3">
            <button
              type="button"
              disabled={!table}
              onClick={handleGenerateExport}
              className="hub-btn flex w-full items-center justify-center gap-2 rounded-xl bg-teal-950 px-4 py-2.5 text-sm font-bold text-white shadow-sm hover:bg-teal-800 disabled:cursor-not-allowed disabled:opacity-50"
            >
              <Download className="h-4 w-4" />
              Export Excel SIAP_IMPORT ({table ? `${table.rows.length} baris` : 'Belum ada data'})
            </button>

            {lastExportMeta && (
              <p className="hub-pop flex items-center gap-1.5 rounded-lg bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-800">
                <CheckCircle2 className="h-4 w-4 shrink-0" />
                Terexport {lastExportMeta.rows} baris ke {lastExportMeta.sheets} sheet batch (Name cocok: {lastExportMeta.matched}{lastExportMeta.removed > 0 ? `, dihapus ${lastExportMeta.removed} nomor non-WA` : ''}).
              </p>
            )}
          </div>
        </div>
      </div>

      {/* Schema Overview */}
      <div className="hub-stagger-3 hub-card rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
        <div className="flex items-center gap-2">
          <Layers className="h-4 w-4 text-teal-700" />
          <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700">
            Urutan 18 Kolom Baku Output SIAP_IMPORT
          </h3>
        </div>
        <div className="mt-3 flex flex-wrap gap-1.5">
          {LANDLINK_TARGET_COLUMNS.map((col, idx) => (
            <span
              key={col}
              className="font-mono-lh inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-semibold text-slate-700 transition-all duration-200 hover:-translate-y-0.5 hover:border-teal-300 hover:bg-teal-50/70"
            >
              <span className="text-[10px] text-teal-700">{idx + 1}.</span> {col}
            </span>
          ))}
        </div>
      </div>
    </div>
  );
}
