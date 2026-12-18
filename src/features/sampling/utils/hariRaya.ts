import type {
  DataTransferRow,
  FindingItem,
  HariRayaFindingItem,
  PendapatanSavingsRow,
} from '../types/report';
import {
  formatRupiah,
  normalizeCenter,
  normalizeMemberId,
  normalizeName,
} from './formatters';

/**
 * Evaluate Sampling Hari Raya independently from REVIEW PENDAPATAN CENTER rows
 * using the SIMPANAN HARI RAYA block (BALANCE, DEPT, WITHD), enriched with Transfer status
 * from Data Transfer files and manually checked Transfer findings in Sampling PAR:
 * 1. Ignore members whose Hari Raya BALANCE <= 0 (not Hari Raya savers).
 * 2. For BALANCE > 0:
 *    - DEPT === 0 -> "Tidak nabung hari raya"
 *    - WITHD > 0  -> "Mengambil simpanan hari raya" (nominal = WITHD)
 *    - If member matches Data Transfer OR manual Transfer checkbox -> adaTransfer = true ("Ada transfer").
 */
export function evaluateHariRayaSampling(
  savingsRows: PendapatanSavingsRow[],
  existingNotes: Record<string, string> = {},
  transferRows: DataTransferRow[] = [],
  manualTransferFindings: FindingItem[] = []
): HariRayaFindingItem[] {
  // Build multi-tier lookup sets from both Data Transfer file rows and manual Transfer checkboxes
  const transferByCenterIdName = new Set<string>();
  const transferByCenterId = new Set<string>();
  const transferByCenterName = new Set<string>();
  const transferByIdName = new Set<string>();
  const transferNoCenterById = new Set<string>();
  const transferNoCenterByName = new Set<string>();

  const registerTransferMember = (normCenter: string, normId: string, normName: string) => {
    const validCenter = normCenter && normCenter !== '-' ? normCenter : '';
    if (validCenter) {
      if (normId && normName) {
        transferByCenterIdName.add(`${validCenter}::${normId}::${normName}`);
      }
      if (normId) {
        transferByCenterId.add(`${validCenter}::${normId}`);
      }
      if (normName) {
        transferByCenterName.add(`${validCenter}::${normName}`);
      }
    } else {
      if (normId) transferNoCenterById.add(normId);
      if (normName) transferNoCenterByName.add(normName);
    }
    if (normId && normName) {
      transferByIdName.add(`${normId}::${normName}`);
    }
  };

  for (const t of transferRows) {
    registerTransferMember(t.normCenter, t.normId, t.normName);
  }

  for (const f of manualTransferFindings) {
    registerTransferMember(
      normalizeCenter(f.noCenter),
      normalizeMemberId(f.noId),
      normalizeName(f.namaNasabah)
    );
  }

  const hasMemberTransfer = (normCenter: string, normId: string, normName: string): boolean => {
    if (normCenter && normId && normName && transferByCenterIdName.has(`${normCenter}::${normId}::${normName}`)) {
      return true;
    }
    if (normCenter && normId && transferByCenterId.has(`${normCenter}::${normId}`)) {
      return true;
    }
    if (normCenter && normName && transferByCenterName.has(`${normCenter}::${normName}`)) {
      return true;
    }
    if (normId && normName && transferByIdName.has(`${normId}::${normName}`)) {
      return true;
    }
    if (normId && transferNoCenterById.has(normId)) {
      return true;
    }
    if (normName && transferNoCenterByName.has(normName)) {
      return true;
    }
    return false;
  };

  const memberGroups = new Map<string, PendapatanSavingsRow[]>();

  for (const row of savingsRows) {
    const groupKey = row.normId
      ? `${row.fileId}::${row.normCenter}::ID::${row.normId}`
      : `${row.fileId}::${row.normCenter}::NAME::${row.normName}`;
    const list = memberGroups.get(groupKey);
    if (list) list.push(row);
    else memberGroups.set(groupKey, [row]);
  }

  const results: HariRayaFindingItem[] = [];

  for (const group of memberGroups.values()) {
    const first = group[0];
    const hariRayaBalance = group.reduce(
      (max, r) => Math.max(max, Math.max(0, r.hariRayaBalance || 0)),
      0
    );

    // Rule 1: Ignore members who are not Hari Raya savers (BALANCE <= 0)
    if (hariRayaBalance <= 0) continue;

    const hariRayaDept = group.reduce((sum, r) => sum + Math.max(0, r.hariRayaDept || 0), 0);
    const hariRayaWithd = group.reduce((sum, r) => sum + Math.abs(r.hariRayaWithd || 0), 0);

    // Rule 2: Flag Tidak nabung (DEPT === 0) and/or Mengambil (WITHD > 0)
    const tidakNabung = hariRayaDept === 0;
    const mengambil = hariRayaWithd > 0;

    if (!tidakNabung && !mengambil) continue;

    const adaTransfer = hasMemberTransfer(first.normCenter, first.normId, first.normName);

    const labels: string[] = [];
    if (tidakNabung) labels.push('Tidak nabung hari raya');
    if (mengambil) labels.push('Mengambil simpanan hari raya');
    if (adaTransfer) labels.push('Ada transfer');

    const id = `${first.fileId}-hr-${first.normCenter}-${first.normId || first.normName}`;

    results.push({
      id,
      fileId: first.fileId,
      fileName: first.fileName,
      noCenter: first.noCenter,
      namaCenter: first.namaCenter,
      hariTanggal: first.hariTanggal,
      namaStaf: first.namaStaf,
      kelompok: first.kelompok,
      noId: first.noId,
      namaNasabah: first.namaNasabah,
      hariRayaBalance,
      hariRayaDept,
      hariRayaWithd,
      tidakNabung,
      mengambil,
      adaTransfer,
      keteranganHariRaya: labels.join(' · '),
      keterangan: existingNotes[id] ?? '',
    });
  }

  return results;
}

export function buildHariRayaRecapText(items: HariRayaFindingItem[]): string {
  if (items.length === 0) return '';

  const totalDiambil = items.reduce((sum, item) => sum + item.hariRayaWithd, 0);
  const tidakNabungCount = items.filter((item) => item.tidakNabung).length;
  const mengambilCount = items.filter((item) => item.mengambil).length;

  const lines: string[] = [
    'SAMPLING TABUNGAN (SIMPANAN HARI RAYA)',
    `TOTAL = ${items.length} AGT (Tidak Nabung: ${tidakNabungCount} | Mengambil: ${mengambilCount})`,
    `TOTAL DIAMBIL : ${formatRupiah(totalDiambil)}`,
  ];

  items.forEach((row, idx) => {
    const cleanCenter = (row.noCenter || '-')
      .trim()
      .replace(/^(?:CTR|CENTER)\s+/i, '');
    const cleanName = (row.namaNasabah || '').trim().toUpperCase();
    const cleanStaf = (row.namaStaf || '').trim();
    const hasStaf = Boolean(
      cleanStaf && cleanStaf !== '-' && cleanStaf !== 'Tidak Terdeteksi'
    );
    const identityParts = [
      `CTR ${cleanCenter}`,
      cleanName,
      hasStaf ? cleanStaf.toUpperCase() : '',
    ].filter(Boolean);
    const withdPart = row.mengambil ? ` — Ambil ${formatRupiah(row.hariRayaWithd)}` : '';
    const ket = row.keterangan.trim();
    const notePart = ket ? ` - (${ket})` : '';
    lines.push(
      `${idx + 1}. ${identityParts.join(' - ')} — ${row.keteranganHariRaya}${withdPart}${notePart}`
    );
  });

  return lines.join('\n').trim();
}
