import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Check,
  CheckCircle2,
  Copy,
  ExternalLink,
  FileSpreadsheet,
  MessageSquare,
  Send,
  XCircle,
} from 'lucide-react';

import {
  buildBroadcastLogWorkbook,
  buildBroadcastQueue,
  MESSAGE_PRESETS,
} from '../engine/broadcastStudio';
import {
  BroadcastQueueItem,
  DeliveryState,
  ValidationReport,
  WaRegistrationStatus,
} from '../types';

interface BroadcastStudioWorkspaceProps {
  report: ValidationReport | null;
  waStatusMap?: Record<string, WaRegistrationStatus>;
  onGoToValidator: () => void;
}

const TOKEN_HINTS = [
  '{nama_landlord}',
  '{site_name}',
  '{pid}',
  '{regional}',
  '{nominal}',
  '{tanggal_berakhir}',
  '{no_hp}',
];

export default function BroadcastStudioWorkspace({
  report,
  waStatusMap,
  onGoToValidator,
}: BroadcastStudioWorkspaceProps) {
  const [template, setTemplate] = useState<string>(MESSAGE_PRESETS[0].body);
  const [deliveryMap, setDeliveryMap] = useState<Record<string, DeliveryState>>({});
  const [selectedIdx, setSelectedIdx] = useState(0);
  const [onlyValid, setOnlyValid] = useState(true);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  useEffect(() => {
    setSelectedIdx(0);
  }, [report]);

  const queue: BroadcastQueueItem[] = useMemo(() => {
    if (!report) return [];
    return buildBroadcastQueue(report.rows, template, waStatusMap).map((it) => ({
      ...it,
      deliveryState: deliveryMap[it.id] || it.deliveryState,
    }));
  }, [report, template, deliveryMap, waStatusMap]);

  const visibleQueue = useMemo(
    () => (onlyValid ? queue.filter((q) => q.validPhone) : queue),
    [queue, onlyValid],
  );

  const selectedItem = visibleQueue[selectedIdx] ?? visibleQueue[0] ?? null;

  const stats = useMemo(() => {
    const valid = queue.filter((q) => q.validPhone).length;
    const sent = queue.filter((q) => q.deliveryState === 'TERKIRIM').length;
    const failed = queue.filter((q) => q.deliveryState === 'GAGAL_NOMOR').length;
    return { total: queue.length, valid, sent, failed };
  }, [queue]);

  const markDelivery = (id: string, state: DeliveryState) => {
    setDeliveryMap((prev) => ({ ...prev, [id]: state }));
  };

  const handleCopy = async (item: BroadcastQueueItem) => {
    await navigator.clipboard.writeText(item.messageText);
    setCopiedId(item.id);
    setTimeout(() => setCopiedId(null), 1800);
  };

  const handleExportLog = () => {
    if (queue.length === 0) return;
    const wb = buildBroadcastLogWorkbook(queue);
    XLSX.writeFile(wb, 'LANDLINK_Laporan_Broadcast_WA.xlsx');
  };

  if (!report) {
    return (
      <div className="hub-enter hub-card rounded-2xl border border-slate-200 bg-white p-10 text-center shadow-sm">
        <MessageSquare className="hub-float mx-auto h-10 w-10 text-teal-600" />
        <h2 className="font-display-lh mt-3 text-lg font-bold text-slate-900">
          Belum Ada Data Kontak yang Dimuat
        </h2>
        <p className="mx-auto mt-1 max-w-md text-xs text-slate-500">
          Upload dulu file kontak Excel/CSV di tab Pre-Check Kontak (atau klik Demo Data) supaya daftar antrean pesan WA otomatis terbentuk di sini.
        </p>
        <button
          type="button"
          onClick={onGoToValidator}
          className="hub-btn mt-4 rounded-xl bg-teal-950 px-5 py-2.5 text-xs font-bold text-white shadow-sm hover:bg-teal-800"
        >
          Ke Tab Pre-Check Kontak &rarr;
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {/* Top: Template Editor + Live WhatsApp Bubble Preview */}
      <div className="grid gap-4 lg:grid-cols-[1.1fr_0.9fr]">
        <div className="hub-stagger-1 hub-card rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
                1. Template Pesan WhatsApp Dinamis
              </span>
              <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
                Personalisasi Pesan Broadcast
              </h2>
            </div>
            <div className="flex flex-wrap gap-1.5">
              {MESSAGE_PRESETS.map((p) => (
                <button
                  key={p.id}
                  type="button"
                  onClick={() => setTemplate(p.body)}
                  className="hub-btn rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-bold text-slate-700 hover:border-teal-400 hover:bg-teal-50"
                >
                  {p.label}
                </button>
              ))}
            </div>
          </div>

          <textarea
            rows={7}
            value={template}
            onChange={(e) => setTemplate(e.target.value)}
            className="mt-3 w-full rounded-xl border border-slate-200 bg-slate-50 p-3.5 text-xs leading-relaxed text-slate-900 transition-all duration-200 focus:border-teal-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500/20"
          />

          <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
            <span className="text-[10.5px] font-bold text-slate-500">Sisipkan variabel:</span>
            {TOKEN_HINTS.map((tok) => (
              <button
                key={tok}
                type="button"
                onClick={() => setTemplate((t) => `${t}${t.endsWith(' ') || t.endsWith('\n') ? '' : ' '}${tok}`)}
                className="hub-btn font-mono-lh rounded-md border border-teal-200 bg-teal-50 px-2 py-0.5 text-[10.5px] font-semibold text-teal-800 hover:bg-teal-100"
              >
                {tok}
              </button>
            ))}
          </div>
        </div>

        {/* Live WA Preview */}
        <div className="hub-stagger-2 hub-card flex flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div>
            <span className="text-[11px] font-bold uppercase tracking-[0.12em] text-teal-700">
              2. Live Preview Pesan (Baris Terpilih)
            </span>
            <h2 className="font-display-lh mt-0.5 text-lg font-bold text-slate-900">
              {selectedItem ? selectedItem.landlordName : 'Pilih Penerima'}
            </h2>
            {selectedItem && (
              <p className="font-mono-lh text-[11px] text-slate-500">
                +{selectedItem.normalizedPhone || '-'} · {selectedItem.pid} · {selectedItem.siteName}
              </p>
            )}

            <div className="mt-3 rounded-2xl bg-[#efeae2] p-4 shadow-inner">
              <div
                key={selectedItem ? selectedItem.id : 'empty'}
                className="hub-slide-in ml-auto max-w-[92%] rounded-2xl rounded-tr-none bg-[#d9fdd3] px-4 py-3 text-xs leading-relaxed whitespace-pre-wrap text-slate-900 shadow-sm"
              >
                {selectedItem ? selectedItem.messageText : 'Tidak ada pesan aktif.'}
              </div>
            </div>
          </div>

          {selectedItem && (
            <div className="mt-4 flex flex-wrap items-center gap-2 border-t border-slate-100 pt-3">
              <a
                href={selectedItem.waUrl || '#'}
                target="_blank"
                rel="noreferrer"
                onClick={() => markDelivery(selectedItem.id, 'TERKIRIM')}
                className={`hub-btn inline-flex flex-1 items-center justify-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold text-white shadow-sm ${
                  selectedItem.validPhone
                    ? 'bg-emerald-600 hover:bg-emerald-700'
                    : 'pointer-events-none bg-slate-300'
                }`}
              >
                <Send className="h-3.5 w-3.5" /> Kirim via WhatsApp Web/App
              </a>
              <button
                type="button"
                onClick={() => void handleCopy(selectedItem)}
                className="hub-btn inline-flex items-center gap-1 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
              >
                {copiedId === selectedItem.id ? (
                  <span className="hub-pop inline-flex items-center gap-1 text-emerald-700">
                    <Check className="h-3.5 w-3.5 text-emerald-600" /> Disalin
                  </span>
                ) : (
                  <>
                    <Copy className="h-3.5 w-3.5" /> Salin Teks
                  </>
                )}
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Queue & Delivery Tracker */}
      <div className="hub-stagger-3 hub-card space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
          <div className="flex flex-wrap gap-2.5">
            <div className="hub-kpi rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2">
              <span className="block text-[10px] font-bold uppercase text-slate-500">Siap Broadcast</span>
              <strong className="font-display-lh text-lg text-slate-900">{stats.valid}</strong>
            </div>
            <div className="hub-kpi rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2">
              <span className="block text-[10px] font-bold uppercase text-emerald-700">Terkirim</span>
              <strong className="font-display-lh text-lg text-emerald-800">{stats.sent}</strong>
            </div>
            <div className="hub-kpi rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2">
              <span className="block text-[10px] font-bold uppercase text-rose-700">Gagal / Follow-Up</span>
              <strong className="font-display-lh text-lg text-rose-800">{stats.failed}</strong>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <label className="hub-btn inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:border-teal-300">
              <input
                type="checkbox"
                checked={onlyValid}
                onChange={(e) => {
                  setOnlyValid(e.target.checked);
                  setSelectedIdx(0);
                }}
                className="h-3.5 w-3.5 accent-teal-700"
              />
              Tampilkan nomor valid &amp; terdaftar saja
            </label>
            <button
              type="button"
              onClick={handleExportLog}
              className="hub-btn inline-flex items-center gap-1.5 rounded-xl bg-teal-950 px-4 py-2 text-xs font-bold text-white shadow-sm hover:bg-teal-800"
            >
              <FileSpreadsheet className="h-4 w-4" /> Export Laporan Broadcast (.XLSX)
            </button>
          </div>
        </div>

        <div className="hub-scroll max-h-[420px] overflow-auto rounded-xl border border-slate-200">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="sticky top-0 z-10 bg-slate-50/95 text-[11px] font-bold uppercase text-slate-500 backdrop-blur-xs">
              <tr>
                <th className="px-3 py-2.5">Baris</th>
                <th className="px-3 py-2.5">Landlord &amp; Site</th>
                <th className="px-3 py-2.5">No. WA (628)</th>
                <th className="px-3 py-2.5">Status</th>
                <th className="px-3 py-2.5 text-right">Aksi Cepat</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {visibleQueue.slice(0, 250).map((item, idx) => (
                <tr
                  key={item.id}
                  onClick={() => setSelectedIdx(idx)}
                  className={`cursor-pointer transition-colors duration-150 ${
                    selectedItem?.id === item.id ? 'bg-teal-50/80' : 'hover:bg-slate-50'
                  }`}
                >
                  <td className="font-mono-lh px-3 py-2.5 text-slate-400">{item.rowNumber}</td>
                  <td className="px-3 py-2.5">
                    <p className="font-bold text-slate-900">{item.landlordName}</p>
                    <p className="text-[11px] text-slate-500">
                      <span className="font-mono-lh">{item.pid}</span> · {item.siteName}
                    </p>
                  </td>
                  <td className="font-mono-lh px-3 py-2.5 font-semibold text-teal-800">
                    <div>{item.normalizedPhone || item.rawPhone || '-'}</div>
                    {item.waStatus === 'registered' && (
                      <span className="mt-0.5 inline-block rounded bg-emerald-100 px-1.5 py-0.5 font-sans text-[10px] font-bold text-emerald-800">
                        Terdaftar WA
                      </span>
                    )}
                    {item.waStatus === 'unregistered' && (
                      <span className="mt-0.5 inline-block rounded bg-rose-100 px-1.5 py-0.5 font-sans text-[10px] font-bold text-rose-800">
                        Tidak Terdaftar WA
                      </span>
                    )}
                  </td>
                  <td className="px-3 py-2.5">
                    {item.deliveryState === 'TERKIRIM' ? (
                      <span className="hub-pop inline-flex items-center gap-1 rounded-full bg-emerald-100 px-2.5 py-0.5 text-[11px] font-bold text-emerald-800">
                        <CheckCircle2 className="h-3 w-3" /> Terkirim
                      </span>
                    ) : item.deliveryState === 'GAGAL_NOMOR' ? (
                      <span className="hub-pop inline-flex items-center gap-1 rounded-full bg-rose-100 px-2.5 py-0.5 text-[11px] font-bold text-rose-800">
                        <XCircle className="h-3 w-3" /> Gagal / Mati
                      </span>
                    ) : (
                      <span className="inline-flex rounded-full bg-slate-100 px-2.5 py-0.5 text-[11px] font-bold text-slate-600">
                        Siap Kirim
                      </span>
                    )}
                  </td>
                  <td className="px-3 py-2.5 text-right" onClick={(e) => e.stopPropagation()}>
                    <div className="inline-flex items-center gap-1">
                      {item.validPhone && (
                        <a
                          href={item.waUrl}
                          target="_blank"
                          rel="noreferrer"
                          onClick={() => markDelivery(item.id, 'TERKIRIM')}
                          className="hub-btn inline-flex items-center gap-1 rounded-lg bg-emerald-600 px-2.5 py-1 text-[11px] font-bold text-white hover:bg-emerald-700"
                        >
                          WA <ExternalLink className="h-3 w-3" />
                        </a>
                      )}
                      <button
                        type="button"
                        onClick={() => markDelivery(item.id, 'GAGAL_NOMOR')}
                        className="hub-btn rounded-lg border border-rose-200 px-2 py-1 text-[11px] font-bold text-rose-600 hover:bg-rose-50"
                        title="Tandai Gagal / Follow-up"
                      >
                        Gagal
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
