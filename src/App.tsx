import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  FileSpreadsheet,
  MessageSquare,
  Radio,
  ShieldCheck,
  UserCheck,
} from 'lucide-react';

import BroadcastStudioWorkspace from './components/BroadcastStudioWorkspace';
import FormatterWorkspace from './components/FormatterWorkspace';
import ValidatorWorkspace from './components/ValidatorWorkspace';
import {
  DetectedColumns,
  ParsedSheetTable,
  ValidationReport,
  WaRegistrationStatus,
} from './types';

type HubTab = 'validator' | 'formatter' | 'broadcast';

const NAV_TABS: { id: HubTab; label: string; icon: typeof UserCheck }[] = [
  { id: 'validator', label: '1. Pre-Check & Anomali', icon: UserCheck },
  { id: 'formatter', label: '2. Format SIAP_IMPORT & Split', icon: FileSpreadsheet },
  { id: 'broadcast', label: '3. Studio Broadcast WA', icon: MessageSquare },
];

const WA_STATUS_STORAGE_KEY = 'landlink_wa_status_v1';

function loadSavedWaStatusMap(): Record<string, WaRegistrationStatus> {
  try {
    const raw = localStorage.getItem(WA_STATUS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export default function App() {
  const [activeTab, setActiveTab] = useState<HubTab>('validator');
  const [activeTable, setActiveTable] = useState<ParsedSheetTable | null>(null);
  const [activeCols, setActiveCols] = useState<DetectedColumns | null>(null);
  const [report, setReport] = useState<ValidationReport | null>(null);
  const [waStatusMap, setWaStatusMap] = useState<Record<string, WaRegistrationStatus>>(loadSavedWaStatusMap);

  const navRef = useRef<HTMLElement | null>(null);
  const tabBtnRefs = useRef<Partial<Record<HubTab, HTMLButtonElement | null>>>({});
  const [pillStyle, setPillStyle] = useState<{ left: number; width: number; top: number; height: number } | null>(null);

  const updateNavPill = useCallback(() => {
    const btn = tabBtnRefs.current[activeTab];
    const nav = navRef.current;
    if (!btn || !nav) return;
    setPillStyle({
      left: btn.offsetLeft,
      top: btn.offsetTop,
      width: btn.offsetWidth,
      height: btn.offsetHeight,
    });
  }, [activeTab]);

  useLayoutEffect(() => {
    updateNavPill();
  }, [updateNavPill]);

  useEffect(() => {
    window.addEventListener('resize', updateNavPill);
    return () => window.removeEventListener('resize', updateNavPill);
  }, [updateNavPill]);

  useEffect(() => {
    try {
      localStorage.setItem(WA_STATUS_STORAGE_KEY, JSON.stringify(waStatusMap));
    } catch {
      // Ignore storage quota errors
    }
  }, [waStatusMap]);

  const handleSetWaStatus = useCallback((normalizedPhone: string, status: WaRegistrationStatus) => {
    if (!normalizedPhone) return;
    setWaStatusMap((prev) => {
      if (status === 'unchecked') {
        const next = { ...prev };
        delete next[normalizedPhone];
        return next;
      }
      return { ...prev, [normalizedPhone]: status };
    });
  }, []);

  const handleBulkSetWaStatus = useCallback((updates: Record<string, WaRegistrationStatus>) => {
    setWaStatusMap((prev) => ({ ...prev, ...updates }));
  }, []);

  const handleResetWaStatus = useCallback(() => {
    setWaStatusMap({});
  }, []);

  const handleLoadedTable = (
    table: ParsedSheetTable,
    cols: DetectedColumns,
    rep: ValidationReport,
  ) => {
    setActiveTable(table);
    setActiveCols(cols);
    setReport(rep);
  };

  const waRegisteredCount = useMemo(() => {
    if (!report) return 0;
    return report.rows.filter(
      (r) => r.issueKind === 'valid' && waStatusMap[r.normalizedPhone] === 'registered',
    ).length;
  }, [report, waStatusMap]);

  return (
    <div className="min-h-screen text-slate-900">
      {/* Forest Teal Header with Sliding Pill Navigation */}
      <header className="sticky top-0 z-30 border-b border-teal-800/50 bg-[#042f2e]/95 text-white shadow-lg shadow-teal-950/10 backdrop-blur-md transition-all duration-300">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-4 py-3.5 sm:px-6">
          <div className="group flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-gradient-to-br from-emerald-400 to-teal-600 text-teal-950 shadow-lg shadow-emerald-950/40 transition-transform duration-300 group-hover:scale-105 group-hover:rotate-3">
              <Radio className="h-5 w-5" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="font-display-lh text-lg font-bold tracking-tight">LANDLINK-HUB</h1>
                <span className="rounded-full border border-emerald-400/30 bg-emerald-400/15 px-2.5 py-0.5 text-[10px] font-bold uppercase tracking-wider text-emerald-200 transition-colors duration-200 hover:bg-emerald-400/25">
                  WA Checker Ready
                </span>
              </div>
              <p className="text-[11px] text-teal-200/80">
                Pre-Check Kontak &amp; Cek Terdaftar WA · Formatter SIAP_IMPORT · Studio Broadcast WA
              </p>
            </div>
          </div>

          <nav
            ref={navRef}
            className="relative flex flex-wrap rounded-xl border border-teal-800/80 bg-teal-950/85 p-1 shadow-inner"
          >
            {pillStyle && (
              <span
                aria-hidden="true"
                className="pointer-events-none absolute rounded-lg bg-emerald-400 shadow-md shadow-emerald-950/30 transition-all duration-300 ease-[cubic-bezier(0.22,1,0.36,1)]"
                style={{
                  left: pillStyle.left,
                  top: pillStyle.top,
                  width: pillStyle.width,
                  height: pillStyle.height,
                }}
              />
            )}
            {NAV_TABS.map((tab) => {
              const Icon = tab.icon;
              const isActive = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  ref={(el) => {
                    tabBtnRefs.current[tab.id] = el;
                  }}
                  type="button"
                  onClick={() => setActiveTab(tab.id)}
                  className={`hub-btn relative z-10 inline-flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-xs font-bold transition-colors duration-200 ${
                    isActive ? 'text-teal-950' : 'text-teal-100/80 hover:text-white'
                  }`}
                >
                  <Icon className={`h-3.5 w-3.5 transition-transform duration-200 ${isActive ? 'scale-110' : ''}`} />
                  {tab.label}
                </button>
              );
            })}
          </nav>
        </div>
      </header>

      <main className="mx-auto max-w-7xl space-y-5 px-4 py-6 sm:px-6">
        <section className="hub-card flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-teal-200/70 bg-white/90 px-5 py-3 shadow-sm backdrop-blur-sm">
          <div className="flex items-center gap-3">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-teal-50 text-teal-700 transition-transform duration-300 hover:scale-105">
              <ShieldCheck className="h-4.5 w-4.5" />
            </div>
            <p className="text-xs text-slate-600">
              <strong className="text-slate-900">Privasi Data Landlord Terjamin:</strong>{' '}
              Seluruh file Excel/CSV diproses langsung di memori browser. Cek status terdaftar WhatsApp dapat dilakukan langsung via <span className="font-mono-lh font-semibold text-teal-800">wa.me</span> atau Bridge WA lokal di komputer Anda.
            </p>
          </div>
          {report && (
            <div className="hub-pop flex flex-wrap items-center gap-1.5">
              <span className="font-mono-lh rounded-full bg-teal-50 px-3 py-1 text-[11px] font-bold text-teal-800">
                {report.validCount}/{report.totalRows} format valid · {report.conflicts.length} konflik
              </span>
              {waRegisteredCount > 0 && (
                <span className="font-mono-lh rounded-full bg-emerald-100 px-3 py-1 text-[11px] font-bold text-emerald-800">
                  {waRegisteredCount} Terdaftar WA
                </span>
              )}
            </div>
          )}
        </section>

        <div key={activeTab} className="hub-enter">
          {activeTab === 'validator' && (
            <ValidatorWorkspace
              activeTable={activeTable}
              activeCols={activeCols}
              report={report}
              waStatusMap={waStatusMap}
              onSetWaStatus={handleSetWaStatus}
              onBulkSetWaStatus={handleBulkSetWaStatus}
              onResetWaStatus={handleResetWaStatus}
              onLoadedTable={handleLoadedTable}
            />
          )}
          {activeTab === 'formatter' && (
            <FormatterWorkspace
              activeTable={activeTable}
              phoneCol={activeCols?.phoneCol ?? null}
              waStatusMap={waStatusMap}
            />
          )}
          {activeTab === 'broadcast' && (
            <BroadcastStudioWorkspace
              report={report}
              waStatusMap={waStatusMap}
              onGoToValidator={() => setActiveTab('validator')}
            />
          )}
        </div>
      </main>
    </div>
  );
}
