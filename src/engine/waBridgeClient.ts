import { CheckedContactRow, WaRegistrationStatus } from '../types';

export const DEFAULT_WA_BRIDGE_URL = 'http://127.0.0.1:3131';

export type BridgeConnectionState = 'offline' | 'idle' | 'connecting' | 'qr' | 'open' | 'closed';

export interface WaBridgeStatus {
  online: boolean;
  connection: BridgeConnectionState;
  qrDataUrl: string | null;
  user: { id: string; name: string } | null;
  lastError: string | null;
}

export interface WaCheckItemResult {
  phone: string;
  exists: boolean;
  jid: string | null;
  error?: string;
}

export function normalizeBridgeUrl(rawUrl: string): string {
  const trimmed = rawUrl.trim().replace(/\/+$/, '');
  return trimmed || DEFAULT_WA_BRIDGE_URL;
}

export async function fetchWaBridgeStatus(bridgeUrl = DEFAULT_WA_BRIDGE_URL): Promise<WaBridgeStatus> {
  const base = normalizeBridgeUrl(bridgeUrl);
  try {
    const res = await fetch(`${base}/status`, { method: 'GET' });
    if (!res.ok) {
      return {
        online: false,
        connection: 'offline',
        qrDataUrl: null,
        user: null,
        lastError: `HTTP ${res.status}`,
      };
    }
    const data = await res.json();
    return {
      online: true,
      connection: data.connection || 'idle',
      qrDataUrl: data.qrDataUrl || null,
      user: data.user || null,
      lastError: data.lastError || null,
    };
  } catch {
    return {
      online: false,
      connection: 'offline',
      qrDataUrl: null,
      user: null,
      lastError: null,
    };
  }
}

export async function connectWaBridge(bridgeUrl = DEFAULT_WA_BRIDGE_URL): Promise<void> {
  const base = normalizeBridgeUrl(bridgeUrl);
  const res = await fetch(`${base}/connect`, { method: 'POST' });
  if (!res.ok) {
    throw new Error(`Gagal menghubungkan bridge (HTTP ${res.status}).`);
  }
}

export async function logoutWaBridge(bridgeUrl = DEFAULT_WA_BRIDGE_URL): Promise<void> {
  const base = normalizeBridgeUrl(bridgeUrl);
  const res = await fetch(`${base}/logout`, { method: 'POST' });
  if (!res.ok) {
    throw new Error(`Gagal logout bridge (HTTP ${res.status}).`);
  }
}

export async function checkPhoneViaBridge(
  phone: string,
  bridgeUrl = DEFAULT_WA_BRIDGE_URL,
): Promise<WaCheckItemResult> {
  const base = normalizeBridgeUrl(bridgeUrl);
  const res = await fetch(`${base}/check`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ phone }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok || !data.ok) {
    throw new Error(data.error || `Gagal cek nomor (HTTP ${res.status}).`);
  }
  const first = Array.isArray(data.results) ? data.results[0] : null;
  if (!first) {
    throw new Error('Respons pengecekan WA kosong.');
  }
  return first as WaCheckItemResult;
}

/**
 * Deduplicate valid-format normalized numbers that haven't been checked yet (or errored).
 */
export function extractUniquePhonesToCheck(
  rows: CheckedContactRow[],
  waStatusMap: Record<string, WaRegistrationStatus>,
  includeAlreadyChecked = false,
): string[] {
  const seen = new Set<string>();
  const phones: string[] = [];
  for (const row of rows) {
    if (row.issueKind !== 'valid' || !row.normalizedPhone) continue;
    if (seen.has(row.normalizedPhone)) continue;
    const current = waStatusMap[row.normalizedPhone] || 'unchecked';
    if (!includeAlreadyChecked && (current === 'registered' || current === 'unregistered')) {
      continue;
    }
    seen.add(row.normalizedPhone);
    phones.push(row.normalizedPhone);
  }
  return phones;
}

export function formatWaStatusLabel(status: WaRegistrationStatus | undefined): string {
  switch (status) {
    case 'registered':
      return 'Terdaftar WA';
    case 'unregistered':
      return 'Tidak Terdaftar WA';
    case 'error':
      return 'Gagal Dicek';
    default:
      return 'Belum Dicek';
  }
}
