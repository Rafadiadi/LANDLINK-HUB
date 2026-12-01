import { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertOctagon,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  GitCompareArrows,
  Search,
  Sparkles,
  UploadCloud,
} from 'lucide-react';

import {
  buildContactTemplateWorkbook,
  buildValidationExcelWorkbook,
  compareTwoContactFiles,
  detectColumnsFromHeaders,
  parseContactSheetFromBuffer,
  runContactValidation,
} from '../engine/contactValidator';
import {
  ContactIssueKind,
  DetectedColumns,
  ParsedSheetTable,
  PhoneConflictCase,
  ValidationReport,
} from '../types';

interface ValidatorWorkspaceProps {
  activeTable: ParsedSheetTable | null;
  activeCols: DetectedColumns | null;
  report: ValidationReport | null;
  onLoadedTable: (
    table: ParsedSheetTable,
    cols: DetectedColumns,
    rep: ValidationReport,
  ) => void;
}

export default function ValidatorWorkspace({
  activeTable,
  activeCols,
  report,
  onLoadedTable,
}: ValidatorWorkspaceProps) {
  const [filterKind, setFilterKind] = useState<'ALL' | ContactIssueKind>('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [viewMode, setViewMode] = useState<'contacts' | 'conflicts' | 'compare2'>('contacts');

  // Compare 2 files state
  const [secondTable, setSecondTable] = useState<ParsedSheetTable | null>(null);
  const [secondCols, setSecondCols] = useState<DetectedColumns | null>(null);
  const [twoFileConflicts, setTwoFileConflicts] = useState<PhoneConflictCase[]>([]);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const handleLoadMainFile = async (file: File | null) => {
    if (!file) return;
    setErrorMsg(null);
    try {
      const buf = await file.arrayBuffer();
      const tbl = parseContactSheetFromBuffer(buf, file.name);
      const cols = detectColumnsFromHeaders(tbl.headers);
      const rep = runContactValidation(tbl, cols);
      onLoadedTable(tbl, cols, rep);
      if (secondTable && secondCols) {
        setTwoFileConflicts(compareTwoContactFiles(tbl, cols, secondTable, secondCols));
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Gagal membaca file Excel/CSV.');
    }
  };

  const handleLoadSecondFile = async (file: File | null) => {
    if (!file || !activeTable || !activeCols) return;
    setErrorMsg(null);
    try {
      const buf = await file.arrayBuffer();
      const tbl2 = parseContactSheetFromBuffer(buf, file.name);
      const cols2 = detectColumnsFromHeaders(tbl2.headers);
      setSecondTable(tbl2);
      setSecondCols(cols2);
      setTwoFileConflicts(compareTwoContactFiles(activeTable, activeCols, tbl2, cols2));
      setViewMode('compare2');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Gagal membaca file pembanding.');
    }
  };

  const handleColumnOverride = (key: keyof DetectedColumns, colName: string) => {
    if (!activeTable || !activeCols) return;
    const nextCols = { ...activeCols, [key]: colName || null };
    const rep = runContactValidation(activeTable, nextCols);
    onLoadedTable(activeTable, nextCols, rep);
  };

  const handleDownloadTemplate = () => {
    const wb = buildContactTemplateWorkbook();
    XLSX.writeFile(wb, 'LANDLINK_Template_Kontak_Broadcast.xlsx');
  };

  const handleLoadDemo = () => {
    const wb = buildContactTemplateWorkbook();
    const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    const tbl = parseContactSheetFromBuffer(buf, 'Contoh_Kontak_Demo.xlsx');
    const cols = detectColumnsFromHeaders(tbl.headers);
    const rep = runContactValidation(tbl, cols);
    onLoadedTable(tbl, cols, rep);
    setErrorMsg(null);
  };

  const handleExportValidationExcel = () => {
    if (!activeTable || !report) return;
    const wb = buildValidationExcelWorkbook(activeTable, report);
    XLSX.writeFile(wb, 'LANDLINK_Hasil_Cek_Kontak.xlsx');
  };

  const filteredRows = useMemo(() => {
    if (!report) return [];
    const q = searchQuery.trim().toLowerCase();
    return report.rows.filter((r) => {
      if (filterKind !== 'ALL' && r.issueKind !== filterKind) return false;
      if (!q) return true;
      return (
        r.rawPhone.toLowerCase().includes(q) ||
        r.normalizedPhone.toLowerCase().includes(q) ||
        r.landlordName.toLowerCase().includes(q) ||
        r.siteName.toLowerCase().includes(q) ||
        r.pid.toLowerCase().includes(q)
      );
    });
  }, [report, filterKind, searchQuery]);

  return (
    <div className="hub-enter space-y-5">
      {/* Upload & Column Mapping */}
      <div className="grid gap-4 lg:grid-cols-[1.1fr_0.9fr]">
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
                1. Sumber Kontak Excel / CSV
              </span>
              <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
                Pre-Check Nomor WA &amp; Anomali Duplikat
              </h2>
            </div>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={handleDownloadTemplate}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-bold text-slate-700 hover:bg-slate-100"
              >
                <Download className="h-3.5 w-3.5" /> Template
              </button>
              <button
                type="button"
                onClick={handleLoadDemo}
                className="inline-flex items-center gap-1 rounded-lg bg-teal-50 px-2.5 py-1 text-[11px] font-bold text-teal-800 hover:bg-teal-100"
              >
                <Sparkles className="h-3.5 w-3.5" /> Demo Data
              </button>
            </div>
          </div>

          <label className="mt-4 flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed border-slate-300 bg-slate-50/70 px-5 py-6 text-center transition hover:border-teal-500 hover:bg-teal-50/40">
            <UploadCloud className="h-8 w-8 text-teal-600" />
            <p className="mt-2 text-xs font-bold text-slate-800">
              Upload file <span className="text-teal-700">.XLSX / .XLSM / .CSV</span> (List Payment / Kontrak / Kontak RO)
            </p>
            <p className="mt-0.5 text-[11px] text-slate-500">
              Baris header &amp; kolom No HP, Landlord, Site Name dideteksi otomatis (mirip skrip Python cek_landlord_contact).
            </p>
            <input
              type="file"
              accept=".xlsx,.xlsm,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                void handleLoadMainFile(e.target.files?.[0] ?? null);
                e.target.value = '';
              }}
            />
          </label>

          {errorMsg && (
            <p className="mt-3 rounded-lg bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-700">
              {errorMsg}
            </p>
          )}
        </div>

        {/* Column Mapping & 2-File Compare */}
        <div className="flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <div>
            <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
              2. Pemetaan Kolom &amp; Pembanding File Ke-2
            </span>
            <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
              {activeTable ? activeTable.fileName : 'Menunggu File Utama'}
            </h2>

            {activeTable && activeCols ? (
              <div className="mt-3 grid grid-cols-2 gap-2.5 text-xs">
                {(
                  [
                    { key: 'phoneCol', label: 'Kolom Nomor HP *' },
                    { key: 'landlordCol', label: 'Kolom Landlord Name' },
                    { key: 'siteCol', label: 'Kolom Site Name' },
                    { key: 'pidCol', label: 'Kolom PID' },
                  ] as const
                ).map((item) => (
                  <label key={item.key} className="text-[11px] font-semibold text-slate-600">
                    {item.label}
                    <select
                      value={activeCols[item.key] || ''}
                      onChange={(e) => handleColumnOverride(item.key, e.target.value)}
                      className="mt-1 w-full rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-900"
                    >
                      <option value="">-- Tidak dipilih --</option>
                      {activeTable.headers.map((h) => (
                        <option key={h} value={h}>
                          {h}
                        </option>
                      ))}
                    </select>
                  </label>
                ))}
              </div>
            ) : (
              <p className="mt-3 text-xs text-slate-500">
                Setelah file utama diunggah, Anda juga bisa membandingkan nomor teleponnya dengan File Ke-2 (misal rekap batch sebelumnya).
              </p>
            )}
          </div>

          {activeTable && (
            <div className="mt-4 border-t border-slate-100 pt-3">
              <label className="flex cursor-pointer items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2 hover:border-teal-500">
                <span className="flex items-center gap-2 text-xs font-bold text-slate-800">
                  <GitCompareArrows className="h-4 w-4 text-teal-700" />
                  {secondTable
                    ? `Pembanding: ${secondTable.fileName} (${twoFileConflicts.length} selisih)`
                    : 'Bandingkan dengan File Excel Ke-2 (Opsional)'}
                </span>
                <span className="rounded-lg bg-teal-950 px-2.5 py-1 text-[11px] font-bold text-white">
                  Pilih File 2
                </span>
                <input
                  type="file"
                  accept=".xlsx,.xlsm,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    void handleLoadSecondFile(e.target.files?.[0] ?? null);
                    e.target.value = '';
                  }}
                />
              </label>
            </div>
          )}
        </div>
      </div>

      {/* Validation Dashboard */}
      {report && activeTable && (
        <div className="space-y-4 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
            <div className="flex flex-wrap gap-2.5">
              <div className="rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-slate-500">Total Baris</span>
                <strong className="font-display-lh text-lg text-slate-900">{report.totalRows}</strong>
              </div>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-emerald-700">Valid Siap WA</span>
                <strong className="font-display-lh text-lg text-emerald-800">{report.validCount}</strong>
              </div>
              <div className="rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-rose-700">Format Salah (Merah)</span>
                <strong className="font-display-lh text-lg text-rose-800">{report.formatAnomalyCount}</strong>
              </div>
              <div className="rounded-xl border border-sky-200 bg-sky-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-sky-700">Kosong (Biru)</span>
                <strong className="font-display-lh text-lg text-sky-800">{report.emptyCount}</strong>
              </div>
              <div className="rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-amber-800">Duplikat Parameter Beda</span>
                <strong className="font-display-lh text-lg text-amber-900">{report.conflicts.length}</strong>
              </div>
            </div>

            <button
              type="button"
              onClick={handleExportValidationExcel}
              className="inline-flex items-center gap-1.5 rounded-xl bg-teal-950 px-4 py-2 text-xs font-bold text-white hover:bg-teal-800"
            >
              <FileSpreadsheet className="h-4 w-4" /> Export Excel (VALID / MERAH / BIRU)
            </button>
          </div>

          {/* Sub-view Switcher */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => setViewMode('contacts')}
                className={`rounded-full px-3.5 py-1 text-xs font-bold ${
                  viewMode === 'contacts'
                    ? 'bg-teal-950 text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                Daftar Kontak ({report.totalRows})
              </button>
              <button
                type="button"
                onClick={() => setViewMode('conflicts')}
                className={`rounded-full px-3.5 py-1 text-xs font-bold ${
                  viewMode === 'conflicts'
                    ? 'bg-teal-950 text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                Duplikat No HP Sama ({report.conflicts.length})
              </button>
              {secondTable && (
                <button
                  type="button"
                  onClick={() => setViewMode('compare2')}
                  className={`rounded-full px-3.5 py-1 text-xs font-bold ${
                    viewMode === 'compare2'
                      ? 'bg-teal-950 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  Konflik vs File 2 ({twoFileConflicts.length})
                </button>
              )}
            </div>

            {viewMode === 'contacts' && (
              <div className="flex flex-wrap items-center gap-2">
                <div className="flex gap-1">
                  {(
                    [
                      { id: 'ALL', lbl: 'Semua' },
                      { id: 'valid', lbl: 'Valid' },
                      { id: 'format', lbl: 'Format Salah' },
                      { id: 'empty', lbl: 'Kosong' },
                    ] as const
                  ).map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setFilterKind(f.id)}
                      className={`rounded-lg px-2.5 py-1 text-[11px] font-bold ${
                        filterKind === f.id
                          ? 'bg-teal-100 text-teal-900'
                          : 'bg-slate-100 text-slate-500'
                      }`}
                    >
                      {f.lbl}
                    </button>
                  ))}
                </div>
                <div className="relative">
                  <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                  <input
                    type="text"
                    placeholder="Cari nomor / landlord / site..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="rounded-lg border border-slate-200 bg-slate-50 py-1 pl-8 pr-3 text-xs focus:border-teal-600 focus:bg-white focus:outline-none"
                  />
                </div>
              </div>
            )}
          </div>

          {viewMode === 'contacts' ? (
            <div className="max-h-[430px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 bg-slate-50 text-[11px] font-bold uppercase text-slate-500">
                  <tr>
                    <th className="px-3 py-2.5">Baris</th>
                    <th className="px-3 py-2.5">PID / Nama Site</th>
                    <th className="px-3 py-2.5">Landlord</th>
                    <th className="px-3 py-2.5">Nomor Asli</th>
                    <th className="px-3 py-2.5">Standar 628</th>
                    <th className="px-3 py-2.5">Status Validasi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredRows.slice(0, 250).map((r) => {
                    const cls =
                      r.issueKind === 'valid'
                        ? 'bg-emerald-100 text-emerald-800'
                        : r.issueKind === 'format'
                          ? 'bg-rose-100 text-rose-800'
                          : 'bg-sky-100 text-sky-800';
                    return (
                      <tr key={r.rowNumber} className="hover:bg-slate-50">
                        <td className="font-mono-lh px-3 py-2 text-slate-400">{r.rowNumber}</td>
                        <td className="px-3 py-2">
                          <span className="font-mono-lh font-bold text-slate-800">{r.pid || '-'}</span>
                          <p className="text-[11px] text-slate-500">{r.siteName || '-'}</p>
                        </td>
                        <td className="px-3 py-2 font-medium text-slate-700">{r.landlordName || '-'}</td>
                        <td className="font-mono-lh px-3 py-2 text-slate-600">{r.rawPhone || '-'}</td>
                        <td className="font-mono-lh px-3 py-2 font-bold text-teal-800">
                          {r.normalizedPhone || '-'}
                        </td>
                        <td className="px-3 py-2">
                          <span className={`inline-flex items-center gap-1 rounded-full px-2.5 py-0.5 text-[11px] font-bold ${cls}`}>
                            {r.issueKind === 'valid' ? (
                              <CheckCircle2 className="h-3 w-3" />
                            ) : (
                              <AlertOctagon className="h-3 w-3" />
                            )}
                            {r.reason}
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="max-h-[430px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 bg-slate-50 text-[11px] font-bold uppercase text-slate-500">
                  <tr>
                    <th className="px-3 py-2.5">Urgensi</th>
                    <th className="px-3 py-2.5">Nomor HP</th>
                    <th className="px-3 py-2.5">Kategori Anomali</th>
                    <th className="px-3 py-2.5">Data 1</th>
                    <th className="px-3 py-2.5">Data 2</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {(viewMode === 'conflicts' ? report.conflicts : twoFileConflicts).map((c, idx) => {
                    const urgCls =
                      c.urgensi === 'TINGGI'
                        ? 'bg-rose-100 text-rose-800'
                        : c.urgensi === 'SEDANG'
                          ? 'bg-amber-100 text-amber-800'
                          : 'bg-sky-100 text-sky-800';
                    return (
                      <tr key={`${c.normalizedPhone}-${idx}`} className="hover:bg-slate-50">
                        <td className="px-3 py-2.5">
                          <span className={`rounded-full px-2.5 py-0.5 text-[10.5px] font-bold ${urgCls}`}>
                            {c.urgensi}
                          </span>
                        </td>
                        <td className="font-mono-lh px-3 py-2.5 font-bold text-slate-900">
                          {c.normalizedPhone}
                        </td>
                        <td className="px-3 py-2.5 font-semibold text-slate-700">{c.kategoriKasus}</td>
                        <td className="px-3 py-2.5 text-[11px]">
                          <strong>Baris {c.baris1}:</strong> {c.landlord1} · <span className="text-slate-500">{c.site1}</span>
                        </td>
                        <td className="px-3 py-2.5 text-[11px]">
                          <strong>Baris {c.baris2}:</strong> {c.landlord2} · <span className="text-slate-500">{c.site2}</span>
                        </td>
                      </tr>
                    );
                  })}
                  {(viewMode === 'conflicts' ? report.conflicts : twoFileConflicts).length === 0 && (
                    <tr>
                      <td colSpan={5} className="px-4 py-8 text-center text-xs text-slate-500">
                        Tidak ditemukan konflik nomor HP sama dengan Landlord/Site berbeda.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
