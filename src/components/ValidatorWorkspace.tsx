import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertOctagon,
  Check,
  CheckCircle2,
  ChevronDown,
  Download,
  ExternalLink,
  FileSpreadsheet,
  GitCompareArrows,
  Loader2,
  LogOut,
  Play,
  QrCode,
  RefreshCw,
  RotateCcw,
  Search,
  ShieldAlert,
  Sparkles,
  Square,
  UploadCloud,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';

import {
  buildCleanedOriginalWorkbook,
  buildContactTemplateWorkbook,
  buildSummaryReportWorkbook,
  compareTwoContactFiles,
  detectColumnsFromHeaders,
  inspectPhoneCell,
  parseContactSheetFromBuffer,
  runContactValidation,
} from '../engine/contactValidator';
import {
  checkPhoneViaBridge,
  connectWaBridge,
  DEFAULT_WA_BRIDGE_URL,
  extractUniquePhonesToCheck,
  fetchWaBridgeStatus,
  logoutWaBridge,
  WaBridgeStatus,
} from '../engine/waBridgeClient';
import {
  ContactIssueKind,
  DetectedColumns,
  ParsedSheetTable,
  PhoneConflictCase,
  ValidationReport,
  WaRegistrationStatus,
} from '../types';

interface ValidatorWorkspaceProps {
  activeTable: ParsedSheetTable | null;
  activeCols: DetectedColumns | null;
  report: ValidationReport | null;
  waStatusMap: Record<string, WaRegistrationStatus>;
  onSetWaStatus: (normalizedPhone: string, status: WaRegistrationStatus) => void;
  onBulkSetWaStatus: (updates: Record<string, WaRegistrationStatus>) => void;
  onResetWaStatus: () => void;
  onLoadedTable: (
    table: ParsedSheetTable,
    cols: DetectedColumns,
    rep: ValidationReport,
  ) => void;
}

type ContactFilter =
  | 'ALL'
  | ContactIssueKind
  | 'wa_registered'
  | 'wa_unregistered'
  | 'wa_unchecked';

function sleep(ms: number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export default function ValidatorWorkspace({
  activeTable,
  activeCols,
  report,
  waStatusMap,
  onSetWaStatus,
  onBulkSetWaStatus,
  onResetWaStatus,
  onLoadedTable,
}: ValidatorWorkspaceProps) {
  const [filterKind, setFilterKind] = useState<ContactFilter>('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [viewMode, setViewMode] = useState<'contacts' | 'conflicts' | 'compare2'>('contacts');
  const [isDragMain, setIsDragMain] = useState(false);
  const [isWaPanelOpen, setIsWaPanelOpen] = useState(true);

  // Compare 2 files state
  const [secondTable, setSecondTable] = useState<ParsedSheetTable | null>(null);
  const [secondCols, setSecondCols] = useState<DetectedColumns | null>(null);
  const [twoFileConflicts, setTwoFileConflicts] = useState<PhoneConflictCase[]>([]);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  // WA registration checker state
  const [bridgeUrl, setBridgeUrl] = useState(DEFAULT_WA_BRIDGE_URL);
  const [bridgeStatus, setBridgeStatus] = useState<WaBridgeStatus>({
    online: false,
    connection: 'offline',
    qrDataUrl: null,
    user: null,
    lastError: null,
  });
  const [isPollingBridge, setIsPollingBridge] = useState(false);
  const [isAutoChecking, setIsAutoChecking] = useState(false);
  const [autoProgress, setAutoProgress] = useState<{ done: number; total: number; currentPhone: string } | null>(null);
  const [bridgeMsg, setBridgeMsg] = useState<string | null>(null);
  const [singlePhoneInput, setSinglePhoneInput] = useState('');
  const [singleCheckLoading, setSingleCheckLoading] = useState(false);
  const [singleCheckResult, setSingleCheckResult] = useState<{
    phone: string;
    status: WaRegistrationStatus;
    note: string;
  } | null>(null);
  const [exportFeedback, setExportFeedback] = useState<string | null>(null);
  const [defaultBatchName, setDefaultBatchName] = useState('');
  const stopAutoRef = useRef(false);

  const refreshBridgeStatus = async (urlOverride?: string) => {
    const st = await fetchWaBridgeStatus(urlOverride ?? bridgeUrl);
    setBridgeStatus(st);
    return st;
  };

  useEffect(() => {
    void refreshBridgeStatus();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (!isPollingBridge) return;
    const timer = setInterval(() => {
      void (async () => {
        const st = await fetchWaBridgeStatus(bridgeUrl);
        setBridgeStatus(st);
        if (!st.online || st.connection === 'open' || st.connection === 'closed') {
          setIsPollingBridge(false);
        }
      })();
    }, 2500);
    return () => clearInterval(timer);
  }, [isPollingBridge, bridgeUrl]);

  const handleLoadMainFile = async (file: File | null) => {
    if (!file) return;
    setErrorMsg(null);
    try {
      const buf = await file.arrayBuffer();
      const tbl = parseContactSheetFromBuffer(buf, file.name);
      const cols = detectColumnsFromHeaders(tbl.headers);
      const rep = runContactValidation(tbl, cols);
      setDefaultBatchName(file.name.replace(/\.[^.]+$/, ''));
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
    setDefaultBatchName('Contoh_Kontak_Demo');
    onLoadedTable(tbl, cols, rep);
    setErrorMsg(null);
  };

  const getOutputStem = (fileName: string) => fileName.replace(/\.[^.]+$/, '') || 'LANDLINK_Kontak';

  const handleExportOutput1 = () => {
    if (!activeTable || !report) return;
    const stem = getOutputStem(activeTable.fileName);
    const res = buildCleanedOriginalWorkbook(activeTable, report, waStatusMap, defaultBatchName);
    XLSX.writeFile(res.workbook, `${stem}_1_SIAP_IMPORT_LEM.xlsx`);
    setExportFeedback(
      `Output 1 terdownload (18 kolom baku LEM 1.0): ${res.keptCount} baris dipertahankan (${res.removedCount} nomor Tidak Terdaftar WA dihilangkan).`,
    );
  };

  const handleExportOutput2 = () => {
    if (!activeTable || !report) return;
    const stem = getOutputStem(activeTable.fileName);
    const wb = buildSummaryReportWorkbook(activeTable, report, waStatusMap);
    XLSX.writeFile(wb, `${stem}_2_RINGKASAN_VALIDASI.xlsx`);
    setExportFeedback(
      `Output 2 terdownload: Ringkasan lengkap ${report.totalRows} nomor (valid / tidak terdaftar / format salah / kosong).`,
    );
  };

  const handleExportBothOutputs = () => {
    if (!activeTable || !report) return;
    const stem = getOutputStem(activeTable.fileName);
    const res1 = buildCleanedOriginalWorkbook(activeTable, report, waStatusMap, defaultBatchName);
    const wb2 = buildSummaryReportWorkbook(activeTable, report, waStatusMap);

    XLSX.writeFile(res1.workbook, `${stem}_1_SIAP_IMPORT_LEM.xlsx`);
    setTimeout(() => {
      XLSX.writeFile(wb2, `${stem}_2_RINGKASAN_VALIDASI.xlsx`);
    }, 260);

    setExportFeedback(
      `2 Output terdownload: (1) File Siap Import LEM 1.0 (${res1.keptCount} baris, ${res1.removedCount} tidak terdaftar dihapus) & (2) Ringkasan Validasi (${report.totalRows} baris).`,
    );
  };

  const waStats = useMemo(() => {
    if (!report) {
      return { registered: 0, unregistered: 0, unchecked: 0, uniqueValid: 0, uniqueChecked: 0 };
    }
    let registered = 0;
    let unregistered = 0;
    let unchecked = 0;
    const uniqueValidSet = new Set<string>();
    const uniqueCheckedSet = new Set<string>();

    for (const r of report.rows) {
      if (r.issueKind !== 'valid' || !r.normalizedPhone) continue;
      uniqueValidSet.add(r.normalizedPhone);
      const st = waStatusMap[r.normalizedPhone] || 'unchecked';
      if (st === 'registered') {
        registered += 1;
        uniqueCheckedSet.add(r.normalizedPhone);
      } else if (st === 'unregistered') {
        unregistered += 1;
        uniqueCheckedSet.add(r.normalizedPhone);
      } else {
        unchecked += 1;
      }
    }
    return {
      registered,
      unregistered,
      unchecked,
      uniqueValid: uniqueValidSet.size,
      uniqueChecked: uniqueCheckedSet.size,
    };
  }, [report, waStatusMap]);

  const nextUncheckedRow = useMemo(() => {
    if (!report) return null;
    return (
      report.rows.find(
        (r) =>
          r.issueKind === 'valid' &&
          r.normalizedPhone &&
          (!waStatusMap[r.normalizedPhone] || waStatusMap[r.normalizedPhone] === 'unchecked'),
      ) || null
    );
  }, [report, waStatusMap]);

  const handleConnectBridge = async () => {
    setBridgeMsg(null);
    const st = await refreshBridgeStatus();
    if (!st.online) {
      setBridgeMsg('Bridge lokal belum aktif. Jalankan "npm run wa-checker" di terminal lalu klik Cek Koneksi.');
      return;
    }
    if (st.connection !== 'open') {
      try {
        await connectWaBridge(bridgeUrl);
        setIsPollingBridge(true);
        await refreshBridgeStatus();
      } catch (err) {
        setBridgeMsg(err instanceof Error ? err.message : 'Gagal memulai koneksi bridge.');
      }
    }
  };

  const handleLogoutBridge = async () => {
    setBridgeMsg(null);
    try {
      await logoutWaBridge(bridgeUrl);
      setIsPollingBridge(false);
      await refreshBridgeStatus();
    } catch (err) {
      setBridgeMsg(err instanceof Error ? err.message : 'Gagal logout dari WA bridge.');
    }
  };

  const handleStartAutoCheck = async (recheckAll = false) => {
    if (!report || isAutoChecking) return;
    setBridgeMsg(null);

    const st = await refreshBridgeStatus();
    if (!st.online || st.connection !== 'open') {
      setBridgeMsg('Pastikan WA Bridge lokal aktif dan QR sudah discan sebelum mulai auto-cek.');
      if (st.online && st.connection !== 'open') setIsPollingBridge(true);
      return;
    }

    const targets = extractUniquePhonesToCheck(report.rows, waStatusMap, recheckAll);
    if (targets.length === 0) {
      setBridgeMsg('Semua nomor valid sudah selesai dicek.');
      return;
    }

    stopAutoRef.current = false;
    setIsAutoChecking(true);
    setAutoProgress({ done: 0, total: targets.length, currentPhone: targets[0] });

    try {
      for (let i = 0; i < targets.length; i += 1) {
        if (stopAutoRef.current) break;
        const phone = targets[i];
        setAutoProgress({ done: i, total: targets.length, currentPhone: phone });

        try {
          const res = await checkPhoneViaBridge(phone, bridgeUrl);
          onBulkSetWaStatus({
            [phone]: res.exists ? 'registered' : 'unregistered',
          });
        } catch (err) {
          onBulkSetWaStatus({ [phone]: 'error' });
          setBridgeMsg(err instanceof Error ? err.message : `Gagal cek ${phone}`);
          break;
        }

        setAutoProgress({ done: i + 1, total: targets.length, currentPhone: phone });
        if (i < targets.length - 1 && !stopAutoRef.current) {
          await sleep(1100 + Math.floor(Math.random() * 400));
        }
      }
    } finally {
      setIsAutoChecking(false);
    }
  };

  const handleStopAutoCheck = () => {
    stopAutoRef.current = true;
  };

  const openWaMeCheckerWindow = (waLink: string) => {
    window.open(waLink, 'landlink_wa_check', 'noopener,noreferrer');
  };

  const singlePhoneInspection = useMemo(
    () => inspectPhoneCell(singlePhoneInput),
    [singlePhoneInput],
  );

  const handleCheckSinglePhone = async () => {
    if (singlePhoneInspection.kind !== 'valid' || !singlePhoneInspection.normalized) return;
    const phone = singlePhoneInspection.normalized;
    setSingleCheckLoading(true);
    setSingleCheckResult(null);
    try {
      const res = await checkPhoneViaBridge(phone, bridgeUrl);
      const st: WaRegistrationStatus = res.exists ? 'registered' : 'unregistered';
      onSetWaStatus(phone, st);
      setSingleCheckResult({
        phone,
        status: st,
        note: res.exists
          ? `Nomor +${phone} TERDAFTAR aktif di WhatsApp.`
          : `Nomor +${phone} TIDAK TERDAFTAR di WhatsApp.`,
      });
    } catch (err) {
      setSingleCheckResult({
        phone,
        status: 'error',
        note: err instanceof Error ? err.message : 'Gagal cek via bridge lokal.',
      });
    } finally {
      setSingleCheckLoading(false);
    }
  };

  const filteredRows = useMemo(() => {
    if (!report) return [];
    const q = searchQuery.trim().toLowerCase();
    return report.rows.filter((r) => {
      const waSt = r.normalizedPhone ? waStatusMap[r.normalizedPhone] || 'unchecked' : 'unchecked';
      if (filterKind === 'valid' || filterKind === 'format' || filterKind === 'empty') {
        if (r.issueKind !== filterKind) return false;
      } else if (filterKind === 'wa_registered') {
        if (r.issueKind !== 'valid' || waSt !== 'registered') return false;
      } else if (filterKind === 'wa_unregistered') {
        if (r.issueKind !== 'valid' || waSt !== 'unregistered') return false;
      } else if (filterKind === 'wa_unchecked') {
        if (r.issueKind !== 'valid' || (waSt !== 'unchecked' && waSt !== 'error')) return false;
      }

      if (!q) return true;
      return (
        r.rawPhone.toLowerCase().includes(q) ||
        r.normalizedPhone.toLowerCase().includes(q) ||
        r.landlordName.toLowerCase().includes(q) ||
        r.siteName.toLowerCase().includes(q) ||
        r.pid.toLowerCase().includes(q)
      );
    });
  }, [report, filterKind, searchQuery, waStatusMap]);

  return (
    <div className="space-y-5">
      {/* Upload & Column Mapping */}
      <div className="grid gap-4 lg:grid-cols-[1.1fr_0.9fr]">
        <div className="hub-stagger-1 hub-card rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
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
                className="hub-btn inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-bold text-slate-700 hover:border-slate-300 hover:bg-slate-100"
              >
                <Download className="h-3.5 w-3.5" /> Template
              </button>
              <button
                type="button"
                onClick={handleLoadDemo}
                className="hub-btn inline-flex items-center gap-1 rounded-lg bg-teal-50 px-2.5 py-1 text-[11px] font-bold text-teal-800 hover:bg-teal-100"
              >
                <Sparkles className="h-3.5 w-3.5" /> Demo Data
              </button>
            </div>
          </div>

          <label
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragMain(true);
            }}
            onDragLeave={() => setIsDragMain(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragMain(false);
              void handleLoadMainFile(e.dataTransfer.files?.[0] ?? null);
            }}
            className={`group mt-4 flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-5 py-6 text-center transition-all duration-300 ${
              isDragMain
                ? 'scale-[1.01] border-emerald-500 bg-emerald-50/70 shadow-inner'
                : 'border-slate-300 bg-slate-50/70 hover:border-teal-500 hover:bg-teal-50/40'
            }`}
          >
            <UploadCloud
              className={`h-8 w-8 text-teal-600 transition-transform duration-300 ${
                isDragMain ? '-translate-y-1 scale-110' : 'group-hover:-translate-y-0.5 group-hover:scale-105'
              }`}
            />
            <p className="mt-2 text-xs font-bold text-slate-800">
              Upload / Tarik file <span className="text-teal-700">.XLSX / .XLSM / .CSV</span> (List Payment / Kontrak / Kontak RO)
            </p>
            <p className="mt-0.5 text-[11px] text-slate-500">
              Baris header &amp; kolom No HP, Landlord, Site Name dideteksi otomatis + pengecekan nomor terdaftar WA.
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
            <p className="hub-pop mt-3 rounded-lg bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-700">
              {errorMsg}
            </p>
          )}
        </div>

        {/* Column Mapping & 2-File Compare */}
        <div className="hub-stagger-2 hub-card flex flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div>
            <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
              2. Pemetaan Kolom &amp; Pembanding File Ke-2
            </span>
            <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
              {activeTable ? activeTable.fileName : 'Menunggu File Utama'}
            </h2>

            {activeTable && activeCols ? (
              <div className="hub-pop mt-3 grid grid-cols-2 gap-2.5 text-xs">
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
                      className="mt-1 w-full rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-900 transition-colors duration-200 focus:border-teal-600 focus:bg-white focus:outline-none"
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
            <div className="hub-pop mt-4 border-t border-slate-100 pt-3">
              <label className="hub-btn flex cursor-pointer items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2 hover:border-teal-500 hover:bg-teal-50/40">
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

      {/* WhatsApp Registration Checker Panel (Always Visible + Smooth Accordion) */}
      <div className="hub-stagger-2 hub-card rounded-2xl border border-teal-200/80 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => setIsWaPanelOpen((v) => !v)}
              className="group flex items-center gap-2 text-left"
            >
              <span
                className={`flex h-7 w-7 items-center justify-center rounded-lg bg-teal-50 text-teal-800 transition-transform duration-300 ${
                  isWaPanelOpen ? 'rotate-0' : '-rotate-90'
                }`}
              >
                <ChevronDown className="h-4 w-4" />
              </span>
              <div>
                <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
                  3. Cek Status Nomor Terdaftar di WhatsApp (seperti wa.me)
                </span>
                <h3 className="font-display-lh text-base font-bold text-slate-900 group-hover:text-teal-900">
                  Verifikasi Aktif / Tidak Terdaftar WhatsApp
                </h3>
              </div>
            </button>

            <div className="flex items-center gap-2 text-[11px]">
              {report ? (
                <span className="font-mono-lh rounded-full bg-slate-100 px-3 py-1 font-bold text-slate-700 transition-colors">
                  Terverifikasi: {waStats.uniqueChecked} / {waStats.uniqueValid} nomor unik
                </span>
              ) : (
                <span className="rounded-full bg-teal-50 px-3 py-1 font-bold text-teal-800">
                  Siap Cek 1 Nomor atau Massal Excel
                </span>
              )}
              {waStats.uniqueChecked > 0 && (
                <button
                  type="button"
                  onClick={onResetWaStatus}
                  disabled={isAutoChecking}
                  className="hub-btn inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1 font-bold text-slate-600 hover:bg-slate-100 disabled:opacity-50"
                >
                  <RotateCcw className="h-3 w-3" /> Reset Status WA
                </button>
              )}
            </div>
          </div>

          <div className="hub-collapse" data-open={isWaPanelOpen ? 'true' : 'false'}>
            <div>
              <div className="mt-4 grid gap-4 border-t border-slate-100 pt-4 lg:grid-cols-2">
                {/* Auto-Check via Local Bridge */}
                <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-slate-50/70 p-4 transition-colors duration-200 hover:border-teal-300/70">
                  <div>
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex items-center gap-2">
                        {bridgeStatus.online && bridgeStatus.connection === 'open' ? (
                          <span className="hub-pop inline-flex items-center gap-1.5 rounded-full bg-emerald-100 px-2.5 py-0.5 text-[11px] font-bold text-emerald-800">
                            <Wifi className="h-3 w-3" /> Bridge Terhubung (+{bridgeStatus.user?.id || 'WA'})
                          </span>
                        ) : bridgeStatus.online ? (
                          <span className="hub-pop inline-flex items-center gap-1.5 rounded-full bg-amber-100 px-2.5 py-0.5 text-[11px] font-bold text-amber-800">
                            <QrCode className="h-3 w-3" /> Bridge Aktif · {bridgeStatus.connection === 'qr' ? 'Menunggu Scan QR' : 'Menghubungkan...'}
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1.5 rounded-full bg-slate-200 px-2.5 py-0.5 text-[11px] font-bold text-slate-700">
                            <WifiOff className="h-3 w-3" /> Bridge Lokal Offline
                          </span>
                        )}
                      </div>

                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => void handleConnectBridge()}
                          className="hub-btn inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-bold text-slate-700 hover:bg-slate-100"
                        >
                          <RefreshCw className="h-3 w-3" /> Cek Koneksi
                        </button>
                        {bridgeStatus.online && bridgeStatus.connection === 'open' && (
                          <button
                            type="button"
                            onClick={() => void handleLogoutBridge()}
                            disabled={isAutoChecking}
                            className="hub-btn inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-white px-2.5 py-1 text-[11px] font-bold text-rose-700 hover:bg-rose-50 disabled:opacity-50"
                            title="Logout sesi WA untuk ganti nomor"
                          >
                            <LogOut className="h-3 w-3" /> Logout
                          </button>
                        )}
                      </div>
                    </div>

                    <p className="mt-2 text-xs text-slate-600">
                      <strong>Auto-Cek Massal (Direkomendasikan):</strong> Cek otomatis semua nomor sekaligus lewat sesi WhatsApp Web lokal.
                    </p>

                    {!bridgeStatus.online && (
                      <div className="mt-2.5 rounded-lg border border-slate-200 bg-white p-3 text-[11px] text-slate-600">
                        <p className="font-bold text-slate-800">Cara aktifkan bridge otomatis di laptop Anda:</p>
                        <p className="font-mono-lh mt-1 rounded bg-slate-900 px-2.5 py-1.5 text-[11px] text-emerald-300">
                          npm run wa-checker
                        </p>
                        <p className="mt-1.5 text-[10.5px] text-slate-500">
                          Jika baru pertama kali: jalankan <code className="font-mono-lh font-semibold">cd wa-checker &amp;&amp; npm install</code> dulu, lalu scan QR dengan WA cadangan.
                        </p>
                        <div className="mt-2 flex items-center gap-2">
                          <input
                            type="text"
                            value={bridgeUrl}
                            onChange={(e) => setBridgeUrl(e.target.value)}
                            aria-label="URL Bridge Lokal"
                            className="font-mono-lh flex-1 rounded border border-slate-200 px-2 py-1 text-[11px] text-slate-700 transition-colors focus:border-teal-600 focus:outline-none"
                          />
                          <button
                            type="button"
                            onClick={() => void handleConnectBridge()}
                            className="hub-btn rounded bg-teal-950 px-2.5 py-1 text-[11px] font-bold text-white hover:bg-teal-800"
                          >
                            Hubungkan
                          </button>
                        </div>
                      </div>
                    )}

                    {bridgeStatus.online && bridgeStatus.connection === 'qr' && bridgeStatus.qrDataUrl && (
                      <div className="hub-pop mt-3 flex items-center gap-4 rounded-xl border border-amber-200 bg-white p-3">
                        <img
                          src={bridgeStatus.qrDataUrl}
                          alt="QR WhatsApp Bridge"
                          className="h-32 w-32 rounded-lg border border-slate-200 shadow-sm"
                        />
                        <div className="text-[11px] text-slate-600">
                          <p className="font-bold text-slate-900">Scan QR di WhatsApp HP Anda:</p>
                          <ol className="mt-1 list-decimal space-y-0.5 pl-4">
                            <li>Buka WhatsApp &rarr; <strong>Perangkat Tertaut</strong></li>
                            <li>Klik <strong>Tautkan Perangkat</strong></li>
                            <li>Arahkan kamera ke QR ini (pakai nomor WA cadangan disarankan)</li>
                          </ol>
                        </div>
                      </div>
                    )}

                    {bridgeStatus.lastError && (
                      <p className="hub-pop mt-2 rounded-lg bg-amber-50 px-2.5 py-1.5 text-[11px] font-semibold text-amber-800">
                        {bridgeStatus.lastError}
                      </p>
                    )}
                    {bridgeMsg && (
                      <p className="hub-pop mt-2 rounded-lg bg-rose-50 px-2.5 py-1.5 text-[11px] font-semibold text-rose-700">
                        {bridgeMsg}
                      </p>
                    )}
                  </div>

                  {bridgeStatus.online && bridgeStatus.connection === 'open' && (
                    <div className="mt-3 space-y-2 border-t border-slate-200 pt-3">
                      {!report ? (
                        <p className="rounded-lg bg-emerald-50 px-3 py-2 text-[11px] font-semibold text-emerald-800">
                          Bridge WhatsApp siap! Upload file Excel atau klik Demo Data di atas untuk auto-cek massal, atau tes 1 nomor di panel sebelah kanan.
                        </p>
                      ) : isAutoChecking && autoProgress ? (
                        <div className="space-y-1.5">
                          <div className="flex items-center justify-between text-[11px] font-bold text-teal-900">
                            <span className="inline-flex items-center gap-1.5">
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                              Mengecek +{autoProgress.currentPhone}...
                            </span>
                            <span>
                              {autoProgress.done} / {autoProgress.total}
                            </span>
                          </div>
                          <div className="h-2.5 w-full overflow-hidden rounded-full bg-slate-200">
                            <div
                              className="hub-progress-shimmer h-full rounded-full bg-emerald-500 transition-all duration-300 ease-out"
                              style={{
                                width: `${Math.round((autoProgress.done / Math.max(1, autoProgress.total)) * 100)}%`,
                              }}
                            />
                          </div>
                          <button
                            type="button"
                            onClick={handleStopAutoCheck}
                            className="hub-btn inline-flex items-center gap-1 rounded-lg bg-rose-600 px-3 py-1.5 text-xs font-bold text-white hover:bg-rose-700"
                          >
                            <Square className="h-3 w-3" /> Hentikan Pengecekan
                          </button>
                        </div>
                      ) : (
                        <div className="flex flex-wrap gap-2">
                          <button
                            type="button"
                            onClick={() => void handleStartAutoCheck(false)}
                            disabled={waStats.uniqueChecked >= waStats.uniqueValid}
                            className="hub-btn inline-flex flex-1 items-center justify-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-bold text-white shadow-sm hover:bg-emerald-700 disabled:bg-slate-300"
                          >
                            <Play className="h-3.5 w-3.5" />
                            Auto-Cek Nomor Belum Dicek ({Math.max(0, waStats.uniqueValid - waStats.uniqueChecked)})
                          </button>
                          {waStats.uniqueChecked > 0 && (
                            <button
                              type="button"
                              onClick={() => void handleStartAutoCheck(true)}
                              className="hub-btn inline-flex items-center gap-1 rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
                            >
                              <RefreshCw className="h-3.5 w-3.5" /> Cek Ulang Semua
                            </button>
                          )}
                        </div>
                      )}
                    </div>
                  )}
                </div>

                {/* Semi-Auto Direct wa.me Verifier + Quick Single Number Check */}
                <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-slate-50/70 p-4 transition-colors duration-200 hover:border-teal-300/70">
                  <div className="space-y-3">
                    <div className="flex items-center justify-between gap-2">
                      <span className="inline-flex items-center gap-1 rounded-full bg-teal-100 px-2.5 py-0.5 text-[11px] font-bold text-teal-900">
                        <ExternalLink className="h-3 w-3" /> Cek Langsung 1 Nomor / Antrean wa.me
                      </span>
                    </div>

                    {/* Instant Single-Number Tester */}
                    <div className="rounded-xl border border-slate-200 bg-white p-3">
                      <label className="block text-[11px] font-bold text-slate-700">
                        Cek Cepat 1 Nomor HP:
                        <div className="mt-1.5 flex flex-wrap gap-1.5">
                          <input
                            type="text"
                            placeholder="Contoh: 081234567890"
                            value={singlePhoneInput}
                            onChange={(e) => {
                              setSinglePhoneInput(e.target.value);
                              setSingleCheckResult(null);
                            }}
                            className="font-mono-lh min-w-[160px] flex-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-900 transition-all focus:border-teal-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500/20"
                          />
                          {bridgeStatus.online && bridgeStatus.connection === 'open' && (
                            <button
                              type="button"
                              disabled={singlePhoneInspection.kind !== 'valid' || singleCheckLoading}
                              onClick={() => void handleCheckSinglePhone()}
                              className="hub-btn inline-flex items-center gap-1 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-bold text-white hover:bg-emerald-700 disabled:bg-slate-300"
                            >
                              {singleCheckLoading ? (
                                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                              ) : (
                                <CheckCircle2 className="h-3.5 w-3.5" />
                              )}
                              Cek Otomatis
                            </button>
                          )}
                          <button
                            type="button"
                            disabled={singlePhoneInspection.kind !== 'valid'}
                            onClick={() =>
                              openWaMeCheckerWindow(`https://wa.me/${singlePhoneInspection.normalized}`)
                            }
                            className="hub-btn inline-flex items-center gap-1 rounded-lg bg-teal-950 px-3 py-1.5 text-xs font-bold text-white hover:bg-teal-800 disabled:bg-slate-300"
                          >
                            <ExternalLink className="h-3.5 w-3.5" /> Buka wa.me
                          </button>
                        </div>
                      </label>

                      {singlePhoneInput.trim() && (
                        <p className="mt-1.5 text-[11px]">
                          {singlePhoneInspection.kind === 'valid' ? (
                            <span className="font-mono-lh font-semibold text-teal-800">
                              Format valid: +{singlePhoneInspection.normalized}
                            </span>
                          ) : (
                            <span className="font-semibold text-rose-600">{singlePhoneInspection.reason}</span>
                          )}
                        </p>
                      )}

                      {singleCheckResult && (
                        <p
                          className={`hub-pop mt-2 rounded-lg px-2.5 py-1.5 text-[11px] font-bold ${
                            singleCheckResult.status === 'registered'
                              ? 'bg-emerald-100 text-emerald-800'
                              : singleCheckResult.status === 'unregistered'
                                ? 'bg-rose-100 text-rose-800'
                                : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {singleCheckResult.note}
                        </p>
                      )}
                    </div>

                    {/* Queue for Uploaded Excel */}
                    {report && (
                      nextUncheckedRow ? (
                        <div
                          key={nextUncheckedRow.rowNumber}
                          className="hub-slide-in rounded-xl border border-teal-200 bg-white p-3.5 shadow-sm"
                        >
                          <div className="flex flex-wrap items-start justify-between gap-2">
                            <div>
                              <span className="text-[10.5px] font-bold uppercase text-slate-400">
                                Antrean Excel · Baris {nextUncheckedRow.rowNumber} · {nextUncheckedRow.pid || '-'}
                              </span>
                              <p className="text-sm font-bold text-slate-900">
                                {nextUncheckedRow.landlordName || 'Tanpa Nama'}
                              </p>
                              <p className="text-[11px] text-slate-500">{nextUncheckedRow.siteName || '-'}</p>
                            </div>
                            <span className="font-mono-lh rounded-lg bg-teal-50 px-2.5 py-1 text-xs font-bold text-teal-900">
                              +{nextUncheckedRow.normalizedPhone}
                            </span>
                          </div>

                          <div className="mt-3 flex flex-wrap gap-2">
                            <button
                              type="button"
                              onClick={() => openWaMeCheckerWindow(nextUncheckedRow.waLink)}
                              className="hub-btn inline-flex items-center gap-1.5 rounded-lg bg-teal-950 px-3 py-1.5 text-xs font-bold text-white hover:bg-teal-800"
                            >
                              <ExternalLink className="h-3.5 w-3.5" /> Buka wa.me
                            </button>
                            <button
                              type="button"
                              onClick={() => onSetWaStatus(nextUncheckedRow.normalizedPhone, 'registered')}
                              className="hub-btn inline-flex items-center gap-1 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-bold text-white hover:bg-emerald-700"
                            >
                              <Check className="h-3.5 w-3.5" /> Terdaftar WA
                            </button>
                            <button
                              type="button"
                              onClick={() => onSetWaStatus(nextUncheckedRow.normalizedPhone, 'unregistered')}
                              className="hub-btn inline-flex items-center gap-1 rounded-lg bg-rose-600 px-3 py-1.5 text-xs font-bold text-white hover:bg-rose-700"
                            >
                              <X className="h-3.5 w-3.5" /> Tidak Terdaftar
                            </button>
                          </div>
                        </div>
                      ) : (
                        <div className="hub-pop flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 p-3 text-xs font-semibold text-emerald-800">
                          <CheckCircle2 className="h-4 w-4 shrink-0" />
                          Semua nomor dengan format valid di file sudah diverifikasi status WhatsApp-nya.
                        </div>
                      )
                    )}
                  </div>

                  <p className="mt-3 text-[10.5px] text-slate-500">
                    Tips: Di WhatsApp Web, jika muncul ruang chat berarti <strong>Terdaftar WA</strong>; jika muncul pesan <em>&ldquo;Phone number shared via url is invalid&rdquo;</em> berarti <strong>Tidak Terdaftar</strong>.
                  </p>
                </div>
              </div>
            </div>
          </div>
      </div>

      {/* Validation Dashboard */}
      {report && activeTable && (
        <div className="hub-stagger-3 hub-card space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
            <div className="flex flex-wrap gap-2.5">
              <div className="hub-kpi rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-slate-500">Total Baris</span>
                <strong className="font-display-lh text-lg text-slate-900">{report.totalRows}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-emerald-700">Format Valid</span>
                <strong className="font-display-lh text-lg text-emerald-800">{report.validCount}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-teal-200 bg-teal-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-teal-800">Terdaftar WA</span>
                <strong className="font-display-lh text-lg text-teal-900">{waStats.registered}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-rose-700">Tidak Terdaftar WA</span>
                <strong className="font-display-lh text-lg text-rose-800">{waStats.unregistered}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-rose-200 bg-rose-50/60 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-rose-700">Format Salah (Merah)</span>
                <strong className="font-display-lh text-lg text-rose-800">{report.formatAnomalyCount}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-sky-200 bg-sky-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-sky-700">Kosong (Biru)</span>
                <strong className="font-display-lh text-lg text-sky-800">{report.emptyCount}</strong>
              </div>
              <div className="hub-kpi rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2">
                <span className="block text-[10px] font-bold uppercase text-amber-800">Duplikat Beda</span>
                <strong className="font-display-lh text-lg text-amber-900">{report.conflicts.length}</strong>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <label className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-[11px] font-semibold text-slate-600">
                <span>Batch:</span>
                <input
                  type="text"
                  value={defaultBatchName}
                  onChange={(e) => setDefaultBatchName(e.target.value)}
                  placeholder="Isi otomatis jika kosong"
                  className="font-mono-lh w-40 bg-transparent text-xs font-bold text-slate-900 focus:outline-none"
                  title="Dipakai mengisi kolom Batch jika di file Excel kosong (wajib di LEM 1.0)"
                />
              </label>
              <button
                type="button"
                onClick={handleExportBothOutputs}
                className="hub-btn inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-bold text-white shadow-sm hover:bg-emerald-700"
              >
                <Download className="h-4 w-4" /> Download 2 Output Excel
              </button>
              <button
                type="button"
                onClick={handleExportOutput1}
                className="hub-btn inline-flex items-center gap-1.5 rounded-xl bg-teal-950 px-3 py-2 text-xs font-bold text-white shadow-sm hover:bg-teal-800"
                title="Format 18 kolom baku LEM 1.0 + tanggal Excel asli, nomor Tidak Terdaftar WA dihilangkan"
              >
                <FileSpreadsheet className="h-3.5 w-3.5" /> 1. Siap Import LEM (-{waStats.unregistered})
              </button>
              <button
                type="button"
                onClick={handleExportOutput2}
                className="hub-btn inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-bold text-slate-800 hover:border-teal-400 hover:bg-teal-50"
                title="Ringkasan semua nomor valid atau tidaknya"
              >
                <FileSpreadsheet className="h-3.5 w-3.5 text-teal-700" /> 2. Ringkasan Validasi
              </button>
            </div>
          </div>

          {exportFeedback && (
            <p className="hub-pop flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2 text-xs font-semibold text-emerald-800">
              <CheckCircle2 className="h-4 w-4 shrink-0" />
              {exportFeedback}
            </p>
          )}

          {/* Sub-view Switcher */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => setViewMode('contacts')}
                className={`hub-btn rounded-full px-3.5 py-1 text-xs font-bold ${
                  viewMode === 'contacts'
                    ? 'bg-teal-950 text-white shadow-sm'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                Daftar Kontak ({report.totalRows})
              </button>
              <button
                type="button"
                onClick={() => setViewMode('conflicts')}
                className={`hub-btn rounded-full px-3.5 py-1 text-xs font-bold ${
                  viewMode === 'conflicts'
                    ? 'bg-teal-950 text-white shadow-sm'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                Duplikat No HP Sama ({report.conflicts.length})
              </button>
              {secondTable && (
                <button
                  type="button"
                  onClick={() => setViewMode('compare2')}
                  className={`hub-btn rounded-full px-3.5 py-1 text-xs font-bold ${
                    viewMode === 'compare2'
                      ? 'bg-teal-950 text-white shadow-sm'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  Konflik vs File 2 ({twoFileConflicts.length})
                </button>
              )}
            </div>

            {viewMode === 'contacts' && (
              <div className="flex flex-wrap items-center gap-2">
                <div className="flex flex-wrap gap-1">
                  {(
                    [
                      { id: 'ALL', lbl: 'Semua' },
                      { id: 'valid', lbl: 'Format Valid' },
                      { id: 'wa_registered', lbl: 'Terdaftar WA' },
                      { id: 'wa_unregistered', lbl: 'Tidak WA' },
                      { id: 'wa_unchecked', lbl: 'Belum Dicek' },
                      { id: 'format', lbl: 'Format Salah' },
                      { id: 'empty', lbl: 'Kosong' },
                    ] as const
                  ).map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setFilterKind(f.id)}
                      className={`hub-btn rounded-lg px-2.5 py-1 text-[11px] font-bold ${
                        filterKind === f.id
                          ? 'bg-teal-100 text-teal-900 shadow-xs'
                          : 'bg-slate-100 text-slate-500 hover:bg-slate-200/70'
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
                    className="rounded-lg border border-slate-200 bg-slate-50 py-1 pl-8 pr-3 text-xs transition-all duration-200 focus:border-teal-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500/20"
                  />
                </div>
              </div>
            )}
          </div>

          {viewMode === 'contacts' ? (
            <div key="view-contacts" className="hub-enter hub-scroll max-h-[430px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-slate-50/95 text-[11px] font-bold uppercase text-slate-500 backdrop-blur-xs">
                  <tr>
                    <th className="px-3 py-2.5">Baris</th>
                    <th className="px-3 py-2.5">PID / Nama Site</th>
                    <th className="px-3 py-2.5">Landlord</th>
                    <th className="px-3 py-2.5">Nomor Asli</th>
                    <th className="px-3 py-2.5">Standar 628</th>
                    <th className="px-3 py-2.5">Validasi Format</th>
                    <th className="px-3 py-2.5">Status WA (wa.me)</th>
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
                    const waSt: WaRegistrationStatus = r.normalizedPhone
                      ? waStatusMap[r.normalizedPhone] || 'unchecked'
                      : 'unchecked';

                    return (
                      <tr key={r.rowNumber} className="transition-colors duration-150 hover:bg-teal-50/40">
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
                          <span className={`inline-flex items-center gap-1 rounded-full px-2.5 py-0.5 text-[11px] font-bold transition-colors ${cls}`}>
                            {r.issueKind === 'valid' ? (
                              <CheckCircle2 className="h-3 w-3" />
                            ) : (
                              <AlertOctagon className="h-3 w-3" />
                            )}
                            {r.reason}
                          </span>
                        </td>
                        <td className="px-3 py-2">
                          {r.issueKind === 'valid' && r.waLink ? (
                            <div className="flex flex-wrap items-center gap-1.5">
                              {waSt === 'registered' ? (
                                <span className="hub-pop inline-flex items-center gap-1 rounded-full bg-emerald-100 px-2 py-0.5 text-[10.5px] font-bold text-emerald-800">
                                  <CheckCircle2 className="h-3 w-3" /> Terdaftar WA
                                </span>
                              ) : waSt === 'unregistered' ? (
                                <span className="hub-pop inline-flex items-center gap-1 rounded-full bg-rose-100 px-2 py-0.5 text-[10.5px] font-bold text-rose-800">
                                  <ShieldAlert className="h-3 w-3" /> Tidak Terdaftar
                                </span>
                              ) : waSt === 'error' ? (
                                <span className="inline-flex rounded-full bg-amber-100 px-2 py-0.5 text-[10.5px] font-bold text-amber-800">
                                  Gagal Cek
                                </span>
                              ) : (
                                <span className="inline-flex rounded-full bg-slate-100 px-2 py-0.5 text-[10.5px] font-bold text-slate-500">
                                  Belum Dicek
                                </span>
                              )}

                              <button
                                type="button"
                                onClick={() => openWaMeCheckerWindow(r.waLink)}
                                className="hub-btn inline-flex items-center gap-0.5 rounded border border-teal-200 bg-teal-50 px-1.5 py-0.5 text-[10.5px] font-bold text-teal-800 hover:bg-teal-100"
                                title={`Buka ${r.waLink}`}
                              >
                                wa.me <ExternalLink className="h-2.5 w-2.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  onSetWaStatus(
                                    r.normalizedPhone,
                                    waSt === 'registered' ? 'unchecked' : 'registered',
                                  )
                                }
                                className={`hub-btn rounded border px-1.5 py-0.5 text-[10.5px] font-bold ${
                                  waSt === 'registered'
                                    ? 'border-emerald-600 bg-emerald-600 text-white'
                                    : 'border-emerald-200 text-emerald-700 hover:bg-emerald-50'
                                }`}
                                title="Tandai Terdaftar di WA"
                              >
                                ✓
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  onSetWaStatus(
                                    r.normalizedPhone,
                                    waSt === 'unregistered' ? 'unchecked' : 'unregistered',
                                  )
                                }
                                className={`hub-btn rounded border px-1.5 py-0.5 text-[10.5px] font-bold ${
                                  waSt === 'unregistered'
                                    ? 'border-rose-600 bg-rose-600 text-white'
                                    : 'border-rose-200 text-rose-700 hover:bg-rose-50'
                                }`}
                                title="Tandai Tidak Terdaftar di WA"
                              >
                                ✕
                              </button>
                            </div>
                          ) : (
                            <span className="text-[11px] text-slate-400">-</span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <div key={viewMode} className="hub-enter hub-scroll max-h-[430px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-slate-50/95 text-[11px] font-bold uppercase text-slate-500 backdrop-blur-xs">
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
                      <tr key={`${c.normalizedPhone}-${idx}`} className="transition-colors duration-150 hover:bg-teal-50/40">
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
