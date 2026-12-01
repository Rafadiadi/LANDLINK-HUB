import { useState } from 'react';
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
} from './types';

type HubTab = 'validator' | 'formatter' | 'broadcast';

export default function App() {
  const [activeTab, setActiveTab] = useState<HubTab>('validator');
  const [activeTable, setActiveTable] = useState<ParsedSheetTable | null>(null);
  const [activeCols, setActiveCols] = useState<DetectedColumns | null>(null);
  const [report, setReport] = useState<ValidationReport | null>(null);

  const handleLoadedTable = (
    table: ParsedSheetTable,
    cols: DetectedColumns,
    rep: ValidationReport,
  ) => {
    setActiveTable(table);
    setActiveCols(cols);
    setReport(rep);
  };

  return (
    <div className="min-h-screen text-slate-900">
      {/* Forest Teal Header */}
      <header className="sticky top-0 z-30 border-b border-teal-900/40 bg-[#042f2e]/95 text-white backdrop-blur-md">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-4 py-3.5 sm:px-6">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-gradient-to-br from-emerald-400 to-teal-600 text-teal-950 shadow-lg shadow-emerald-950/40">
              <Radio className="h-5 w-5" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="font-display-lh text-lg font-bold tracking-tight">LANDLINK-HUB</h1>
                <span className="rounded-full border border-emerald-400/30 bg-emerald-400/15 px-2 py-0.5 text-[10px] font-bold uppercase tracking-wider text-emerald-200">
                  100% Client-Side
                </span>
              </div>
              <p className="text-[11px] text-teal-200/80">
                Pre-Check Kontak Landlord · Formatter SIAP_IMPORT · Studio Broadcast WA
              </p>
            </div>
          </div>

          <nav className="flex flex-wrap rounded-xl border border-teal-800/80 bg-teal-950/80 p-1">
            <button
              type="button"
              onClick={() => setActiveTab('validator')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-xs font-bold transition ${
                activeTab === 'validator'
                  ? 'bg-emerald-500 text-teal-950 shadow'
                  : 'text-teal-100/80 hover:text-white'
              }`}
            >
              <UserCheck className="h-3.5 w-3.5" />
              1. Pre-Check &amp; Anomali
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('formatter')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-xs font-bold transition ${
                activeTab === 'formatter'
                  ? 'bg-emerald-500 text-teal-950 shadow'
                  : 'text-teal-100/80 hover:text-white'
              }`}
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              2. Format SIAP_IMPORT &amp; Split
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('broadcast')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-xs font-bold transition ${
                activeTab === 'broadcast'
                  ? 'bg-emerald-500 text-teal-950 shadow'
                  : 'text-teal-100/80 hover:text-white'
              }`}
            >
              <MessageSquare className="h-3.5 w-3.5" />
              3. Studio Broadcast WA
            </button>
          </nav>
        </div>
      </header>

      <main className="mx-auto max-w-7xl space-y-5 px-4 py-6 sm:px-6">
        <section className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-teal-200/70 bg-white px-5 py-3 shadow-sm">
          <div className="flex items-center gap-3">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-teal-50 text-teal-700">
              <ShieldCheck className="h-4.5 w-4.5" />
            </div>
            <p className="text-xs text-slate-600">
              <strong className="text-slate-900">Privasi Data Landlord Terjamin:</strong>{' '}
              Seluruh daftar nomor HP, NIK, dan nama pemilik lahan diproses langsung di memori browser tanpa dikirim ke server mana pun.
            </p>
          </div>
          {report && (
            <span className="font-mono-lh rounded-full bg-teal-50 px-3 py-1 text-[11px] font-bold text-teal-800">
              {report.validCount}/{report.totalRows} valid · {report.conflicts.length} konflik
            </span>
          )}
        </section>

        {activeTab === 'validator' && (
          <ValidatorWorkspace
            activeTable={activeTable}
            activeCols={activeCols}
            report={report}
            onLoadedTable={handleLoadedTable}
          />
        )}
        {activeTab === 'formatter' && <FormatterWorkspace activeTable={activeTable} />}
        {activeTab === 'broadcast' && (
          <BroadcastStudioWorkspace
            report={report}
            onGoToValidator={() => setActiveTab('validator')}
          />
        )}
      </main>
    </div>
  );
}
