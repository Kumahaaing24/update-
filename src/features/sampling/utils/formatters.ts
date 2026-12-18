import * as XLSX from 'xlsx';
import type {
  DataTransferRow,
  DetilTransaksiRow,
  FindingItem,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  SukarelaAutoStatus,
  SukarelaFindingItem,
  SukarelaRuleReason,
} from '../types/report';

export function formatRupiah(value: number): string {
  const rounded = Math.round(value);
  return `Rp ${rounded.toLocaleString('id-ID')}`;
}

/**
 * Parse numeric financial strings from Indonesian/international PDF reports
 * into an integer Rupiah amount without thousand separators.
 */
export function parseAmount(raw: string): number {
  if (!raw) return 0;
  let cleaned = raw
    .replace(/[\u2012\u2013\u2014\u2015\u2212]/g, '-')
    .replace(/rp/gi, '')
    .replace(/\s+/g, '')
    .trim();

  if (!cleaned || cleaned === '-' || cleaned === '--') return 0;

  let isNegative = false;
  if (cleaned.startsWith('(') && cleaned.endsWith(')')) {
    isNegative = true;
    cleaned = cleaned.slice(1, -1);
  } else if (cleaned.startsWith('-')) {
    isNegative = true;
    cleaned = cleaned.slice(1);
  } else if (cleaned.endsWith('-')) {
    isNegative = true;
    cleaned = cleaned.slice(0, -1);
  }

  cleaned = cleaned.replace(/[^\d.,]/g, '');
  if (!cleaned) return 0;

  let result = 0;

  if (/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(cleaned)) {
    const withoutThousands = cleaned.replace(/\./g, '').replace(',', '.');
    result = Math.round(parseFloat(withoutThousands));
  } else if (/^\d{1,3}(,\d{3})+(\.\d{1,2})?$/.test(cleaned)) {
    const withoutThousands = cleaned.replace(/,/g, '');
    result = Math.round(parseFloat(withoutThousands));
  } else if (/^\d+,\d{1,2}$/.test(cleaned)) {
    result = Math.round(parseFloat(cleaned.replace(',', '.')));
  } else if (/^\d+\.\d{1,2}$/.test(cleaned)) {
    result = Math.round(parseFloat(cleaned));
  } else {
    const digitsOnly = cleaned.replace(/[.,]/g, '');
    result = digitsOnly ? parseInt(digitsOnly, 10) : 0;
  }

  if (Number.isNaN(result) || result === 0) return 0;
  return isNegative ? -result : result;
}

export function parseStrictInt(raw: string): number | null {
  const cleaned = raw.replace(/[^\d-]/g, '').trim();
  if (!cleaned || cleaned === '-') return null;
  const val = parseInt(cleaned, 10);
  return Number.isNaN(val) ? null : val;
}

export function normalizeCenter(center: string): string {
  const digits = center.replace(/\D/g, '');
  if (!digits) return center.trim().toUpperCase();
  return digits.replace(/^0+(?=\d)/, '');
}

export function normalizeName(name: string): string {
  return name
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Extract trailing numeric client ID from right to left across '-' or '/' separators
 * (e.g. "AGT/332/001/003-002888" -> "2888", "000185" / "0185" / "185" -> "185").
 */
export function normalizeMemberId(rawId: string): string {
  const trimmed = String(rawId ?? '')
    .trim()
    .replace(/\.0+$/, '');
  if (!trimmed) return '';
  const segments = trimmed.split(/[-/]/);
  for (let i = segments.length - 1; i >= 0; i--) {
    const segDigits = segments[i].match(/(\d+)/);
    if (segDigits) {
      return segDigits[1].replace(/^0+(?=\d)/, '');
    }
  }
  return '';
}

/**
 * Determine whether a non-zero Pencairan value in DETIL TRANSAKSI CENTER
 * corresponds to a Top Up Khusus payoff/restructuring of a PAR loan balance
 * (handling rounding differences such as BALANCE 2.177.800 vs Pencairan -2.180.000).
 */
function isTopUpKhususPencairanMatch(pencairan: number, balance: number): boolean {
  const absPencairan = Math.abs(pencairan);
  if (absPencairan <= 0 || balance <= 0) return false;
  const diff = Math.abs(absPencairan - balance);
  return diff <= 50000 || (absPencairan >= balance * 0.85 && absPencairan <= balance + 50000);
}

/**
 * Find a subset of 2..N unused PAR loans whose combined BALANCE matches a single
 * consolidated Pencairan row in DETIL TRANSAKSI CENTER (for multi-loan Top Up Khusus).
 */
function findTopUpKhususLoanSubset(
  pencairan: number,
  candidates: PendapatanMemberRow[]
): PendapatanMemberRow[] | null {
  const n = Math.min(candidates.length, 10);
  if (n < 2) return null;

  const absPencairan = Math.abs(pencairan);
  let bestSubset: PendapatanMemberRow[] | null = null;
  let bestDiff = Infinity;

  const totalMasks = 1 << n;
  for (let mask = 1; mask < totalMasks; mask++) {
    // Only consider subsets of size >= 2 (single loans are already matched first)
    if ((mask & (mask - 1)) === 0) continue;

    const subset: PendapatanMemberRow[] = [];
    let sumBalance = 0;
    for (let i = 0; i < n; i++) {
      if (mask & (1 << i)) {
        subset.push(candidates[i]);
        sumBalance += candidates[i].balance;
      }
    }

    if (!isTopUpKhususPencairanMatch(pencairan, sumBalance)) continue;
    const diff = Math.abs(absPencairan - sumBalance);
    if (
      !bestSubset ||
      diff < bestDiff ||
      (diff === bestDiff && subset.length > bestSubset.length)
    ) {
      bestDiff = diff;
      bestSubset = subset;
    }
  }

  return bestSubset;
}

/**
 * Find the best non-empty subset of 1..N PAR unpaid loans whose combined BALANCE
 * matches available Pokok in DETIL TRANSAKSI CENTER (when Pokok is populated)
 * while total available Cicilan strictly exceeds that subset's combined BALANCE.
 */
function findExactPokokLoanSubset(
  availablePokok: number,
  availableCicilan: number,
  candidates: PendapatanMemberRow[]
): PendapatanMemberRow[] | null {
  const n = Math.min(candidates.length, 10);
  if (n < 1 || availablePokok <= 0 || availableCicilan <= 0) return null;

  let bestSubset: PendapatanMemberRow[] | null = null;
  let bestDiff = Infinity;

  const totalMasks = 1 << n;
  for (let mask = 1; mask < totalMasks; mask++) {
    const subset: PendapatanMemberRow[] = [];
    let sumBalance = 0;
    for (let i = 0; i < n; i++) {
      if (mask & (1 << i)) {
        subset.push(candidates[i]);
        sumBalance += candidates[i].balance;
      }
    }

    if (availableCicilan <= sumBalance) continue;
    const diff = Math.abs(availablePokok - sumBalance);
    const tolerance = Math.max(5000, Math.round(sumBalance * 0.01));
    if (diff > tolerance) continue;

    if (
      !bestSubset ||
      diff < bestDiff ||
      (diff === bestDiff && subset.length > bestSubset.length)
    ) {
      bestDiff = diff;
      bestSubset = subset;
    }
  }

  return bestSubset;
}

/**
 * Format compact loan identity for multi-loan customers (2, 3, or more loans).
 */
export function formatFindingLoanIdentity(item: Pick<FindingItem, 'jenis' | 'loanIndex' | 'totalMemberLoans'>): string {
  const cleanJenis = (item.jenis || '').trim();
  if (item.totalMemberLoans && item.totalMemberLoans > 1 && item.loanIndex) {
    return cleanJenis
      ? `Pinj ${item.loanIndex}/${item.totalMemberLoans} · ${cleanJenis}`
      : `Pinj ${item.loanIndex}/${item.totalMemberLoans}`;
  }
  return cleanJenis;
}

/**
 * Evaluate findings independently per loan (`1..N` loans per customer) by cross-matching
 * REVIEW PENDAPATAN CENTER rows with DETIL TRANSAKSI CENTER and Data Transfer using
 * No Center + ID (right-to-left normalized) + Nama.
 */
export function evaluateFindingsWithCrossMatch(
  pendapatanMembers: PendapatanMemberRow[],
  detilRows: DetilTransaksiRow[],
  transferRows: DataTransferRow[],
  existingNotes: Record<string, string>,
  existingRtls: Record<string, string> = {},
  checkedDobelAngsuran: Record<string, boolean> = {}
): FindingItem[] {
  // Build multi-tier lookup maps for DETIL TRANSAKSI CENTER:
  // 1) Center + ID + Nama
  // 2) Center + ID (trailing numeric ID)
  // 3) Center + Nama
  // 4) ID + Nama (handles cases where Client ID middle segment differs from current Center)
  const detilByCenterIdName = new Map<string, DetilTransaksiRow[]>();
  const detilByCenterId = new Map<string, DetilTransaksiRow[]>();
  const detilByIdName = new Map<string, DetilTransaksiRow[]>();
  const detilByCenterName = new Map<string, DetilTransaksiRow[]>();
  const detilCenters = new Set<string>();

  const pushToMap = <T>(map: Map<string, T[]>, key: string, row: T) => {
    const list = map.get(key);
    if (list) list.push(row);
    else map.set(key, [row]);
  };

  for (const d of detilRows) {
    detilCenters.add(d.normCenter);
    if (d.normId && d.normName) {
      pushToMap(detilByCenterIdName, `${d.normCenter}::${d.normId}::${d.normName}`, d);
      pushToMap(detilByIdName, `${d.normId}::${d.normName}`, d);
    }
    if (d.normId) {
      pushToMap(detilByCenterId, `${d.normCenter}::${d.normId}`, d);
    }
    if (d.normName) {
      pushToMap(detilByCenterName, `${d.normCenter}::${d.normName}`, d);
    }
  }

  // Build multi-tier lookup maps for Data Transfer (Center, ID, and Nama)
  const transferByCenterIdName = new Map<string, DataTransferRow[]>();
  const transferByCenterId = new Map<string, DataTransferRow[]>();
  const transferByCenterName = new Map<string, DataTransferRow[]>();
  const transferByIdName = new Map<string, DataTransferRow[]>();
  const transferNoCenterById = new Map<string, DataTransferRow[]>();
  const transferNoCenterByName = new Map<string, DataTransferRow[]>();

  for (const t of transferRows) {
    if (t.normCenter) {
      if (t.normId && t.normName) {
        pushToMap(transferByCenterIdName, `${t.normCenter}::${t.normId}::${t.normName}`, t);
      }
      if (t.normId) {
        pushToMap(transferByCenterId, `${t.normCenter}::${t.normId}`, t);
      }
      if (t.normName) {
        pushToMap(transferByCenterName, `${t.normCenter}::${t.normName}`, t);
      }
    } else {
      if (t.normId) {
        pushToMap(transferNoCenterById, t.normId, t);
      }
      if (t.normName) {
        pushToMap(transferNoCenterByName, t.normName, t);
      }
    }
    if (t.normId && t.normName) {
      pushToMap(transferByIdName, `${t.normId}::${t.normName}`, t);
    }
  }

  // Group ALL 1..N Pendapatan loan rows per member within each file so multi-loan customers
  // (2, 3, or more loans) are reconciled accurately while evaluating every loan independently.
  const memberGroups = new Map<string, PendapatanMemberRow[]>();
  for (const m of pendapatanMembers) {
    const groupKey = m.normId
      ? `${m.fileId}::${m.normCenter}::ID::${m.normId}`
      : `${m.fileId}::${m.normCenter}::NAME::${m.normName}`;
    const group = memberGroups.get(groupKey);
    if (group) {
      group.push(m);
    } else {
      memberGroups.set(groupKey, [m]);
    }
  }

  const findings: FindingItem[] = [];

  for (const memberLoans of memberGroups.values()) {
    const primary = memberLoans[0];
    const centerIdNameHits =
      primary.normId && primary.normName
        ? detilByCenterIdName.get(`${primary.normCenter}::${primary.normId}::${primary.normName}`)
        : undefined;
    const centerIdHits = primary.normId
      ? detilByCenterId.get(`${primary.normCenter}::${primary.normId}`)
      : undefined;
    const centerNameHits = primary.normName
      ? detilByCenterName.get(`${primary.normCenter}::${primary.normName}`)
      : undefined;
    const idNameHits =
      primary.normId && primary.normName
        ? detilByIdName.get(`${primary.normId}::${primary.normName}`)
        : undefined;

    let sameCenterDetils: DetilTransaksiRow[] | undefined;
    if (centerIdNameHits && centerIdNameHits.length > 0) {
      // Include any same-center, same-name rows whose ID was blank or matches
      const extraSamePerson = (centerNameHits || []).filter(
        (d) => (!d.normId || d.normId === primary.normId) && !centerIdNameHits.includes(d)
      );
      sameCenterDetils =
        extraSamePerson.length > 0 ? [...centerIdNameHits, ...extraSamePerson] : centerIdNameHits;
    } else if (centerIdHits && centerIdHits.length > 0) {
      sameCenterDetils = centerIdHits;
    } else if (centerNameHits && centerNameHits.length > 0) {
      sameCenterDetils = centerNameHits;
    }

    const matchedDetils: DetilTransaksiRow[] | undefined =
      sameCenterDetils ?? (idNameHits && idNameHits.length > 0 ? idNameHits : undefined);
    const hasDetilForCenter = detilCenters.has(primary.normCenter);

    // Match against Data Transfer using Center + ID + Nama
    const matchedTransfers =
      (primary.normId && primary.normName
        ? transferByCenterIdName.get(`${primary.normCenter}::${primary.normId}::${primary.normName}`)
        : undefined) ??
      (primary.normId ? transferByCenterId.get(`${primary.normCenter}::${primary.normId}`) : undefined) ??
      (primary.normName
        ? transferByCenterName.get(`${primary.normCenter}::${primary.normName}`)
        : undefined) ??
      (primary.normId && primary.normName
        ? transferByIdName.get(`${primary.normId}::${primary.normName}`)
        : undefined) ??
      (primary.normId ? transferNoCenterById.get(primary.normId) : undefined) ??
      (primary.normName ? transferNoCenterByName.get(primary.normName) : undefined);

    const hasTransferMatch = Boolean(matchedTransfers && matchedTransfers.length > 0);

    // Total DEPT across all loans of this customer that have active payment (DEPT > 0)
    const totalDeptAktif = memberLoans.reduce(
      (sum, loan) => sum + (loan.dept > 0 ? loan.dept : 0),
      0
    );

    const totalMemberLoans = memberLoans.length;
    const loanIndexByRowKey = new Map<string, number>();
    memberLoans.forEach((loan, idx) => {
      loanIndexByRowKey.set(loan.rowKey, idx + 1);
    });

    const pushTurunParFinding = (
      loan: PendapatanMemberRow,
      konteks: 'Top Up Khusus' | 'Pelunasan' | 'Anggota Keluar'
    ) => {
      findings.push({
        id: loan.rowKey,
        fileId: loan.fileId,
        fileName: loan.fileName,
        noCenter: loan.noCenter,
        namaCenter: loan.namaCenter,
        hariTanggal: loan.hariTanggal,
        namaStaf: loan.namaStaf,
        kelompok: loan.kelompok,
        noId: loan.noId,
        namaNasabah: loan.namaNasabah,
        jenis: loan.jenis,
        loanIndex: loanIndexByRowKey.get(loan.rowKey),
        totalMemberLoans,
        mgKe: loan.mgKe,
        mgReal: loan.mgReal,
        balance: loan.balance,
        dept: loan.dept,
        status: 'Turun PAR',
        konteks,
        verifikasiDetail: 'Terverifikasi Detail',
        jumlahOs: loan.balance,
        keterangan: existingNotes[loan.rowKey] ?? '',
        rtl: existingRtls[loan.rowKey] ?? '',
      });
    };

    // 0A. Evaluate Turun PAR (Skema Top Up Khusus) per loan:
    //     Loan already in PAR position (Ke - Real > 1), DEPT === 0, BALANCE > 0,
    //     matched on the same No Center in DETIL TRANSAKSI CENTER with Pencairan ~= BALANCE.
    const turunParRowKeys = new Set<string>();
    const consumedPencairanDetils = new Set<DetilTransaksiRow>();
    const topUpMatchedBalanceByDetil = new Map<DetilTransaksiRow, number>();
    const pencairanDetils = (sameCenterDetils || []).filter((d) => Math.abs(d.pencairan) > 0);
    if (pencairanDetils.length > 0) {
      const topUpCandidates = memberLoans.filter(
        (m) => m.mgKe - m.mgReal > 1 && m.dept === 0 && m.balance > 0
      );
      const usedCandidateKeys = new Set<string>();

      for (const detilRow of pencairanDetils) {
        let bestCandidate: PendapatanMemberRow | null = null;
        let bestDiff = Infinity;

        for (const candidate of topUpCandidates) {
          if (usedCandidateKeys.has(candidate.rowKey)) continue;
          if (!isTopUpKhususPencairanMatch(detilRow.pencairan, candidate.balance)) continue;
          const diff = Math.abs(Math.abs(detilRow.pencairan) - candidate.balance);
          if (diff < bestDiff) {
            bestDiff = diff;
            bestCandidate = candidate;
          }
        }

        if (bestCandidate) {
          usedCandidateKeys.add(bestCandidate.rowKey);
          turunParRowKeys.add(bestCandidate.rowKey);
          consumedPencairanDetils.add(detilRow);
          topUpMatchedBalanceByDetil.set(detilRow, bestCandidate.balance);
          pushTurunParFinding(bestCandidate, 'Top Up Khusus');
        } else {
          // Support a single combined Pencairan row covering 2..N PAR loans of the same member
          const unusedCandidates = topUpCandidates.filter((c) => !usedCandidateKeys.has(c.rowKey));
          const matchedSubset = findTopUpKhususLoanSubset(detilRow.pencairan, unusedCandidates);
          if (matchedSubset && matchedSubset.length > 0) {
            consumedPencairanDetils.add(detilRow);
            const subsetBalance = matchedSubset.reduce((sum, l) => sum + l.balance, 0);
            topUpMatchedBalanceByDetil.set(detilRow, subsetBalance);
            for (const loan of matchedSubset) {
              usedCandidateKeys.add(loan.rowKey);
              turunParRowKeys.add(loan.rowKey);
              pushTurunParFinding(loan, 'Top Up Khusus');
            }
          }
        }
      }
    }

    // 0B. Evaluate Turun PAR (Pelunasan vs Anggota Keluar) per loan BEFORE Naik PAR:
    //     Loan already in PAR position (Ke - Real > 1), DEPT === 0, BALANCE > 0,
    //     matched in DETIL TRANSAKSI CENTER where |Cicilan| > BALANCE of the loan:
    //     - Anggota Keluar : terdapat penarikan/pengurangan tabungan wajib (wajib < 0)
    //     - Pelunasan      : tidak ada penarikan/pengurangan tabungan wajib (wajib >= 0)
    const turunParPayoffDetils =
      sameCenterDetils && sameCenterDetils.length > 0
        ? sameCenterDetils
        : idNameHits && idNameHits.length > 0
          ? idNameHits.filter(
              (d) => d.normCenter === primary.normCenter || d.normCenter === '-' || !hasDetilForCenter
            )
          : undefined;

    const consumedPayoffDetils = new Set<DetilTransaksiRow>();
    let totalPayoffMatchedBalance = 0;

    // Exclude Top Up Khusus book-entry cicilan from payoff pool so Top Up Khusus never double-triggers Pelunasan
    const getEffectiveCicilanForRow = (d: DetilTransaksiRow): number => {
      const absCicilan = Math.abs(d.cicilan);
      if (!consumedPencairanDetils.has(d)) return absCicilan;
      const topUpCovered = Math.max(
        Math.abs(d.pencairan),
        topUpMatchedBalanceByDetil.get(d) ?? 0
      );
      return absCicilan <= topUpCovered * 1.35 + 50000 ? 0 : Math.max(0, absCicilan - topUpCovered);
    };

    const getEffectivePokokForRow = (d: DetilTransaksiRow): number => {
      const absPokok = Math.abs(d.pokok);
      if (!consumedPencairanDetils.has(d)) return absPokok;
      const topUpCovered = topUpMatchedBalanceByDetil.get(d) ?? Math.abs(d.pencairan);
      return absPokok <= topUpCovered + 5000 ? 0 : Math.max(0, absPokok - topUpCovered);
    };

    if (turunParPayoffDetils && turunParPayoffDetils.length > 0) {
      const payoffCandidates = memberLoans
        .filter(
          (m) =>
            !turunParRowKeys.has(m.rowKey) &&
            m.mgKe - m.mgReal > 1 &&
            m.dept === 0 &&
            m.balance > 0
        )
        .sort((a, b) => b.balance - a.balance);

      if (payoffCandidates.length > 0) {
        const hasWajibWithdrawal = turunParPayoffDetils.some((d) => (d.wajib ?? 0) < 0);
        const payoffKonteks: 'Anggota Keluar' | 'Pelunasan' = hasWajibWithdrawal
          ? 'Anggota Keluar'
          : 'Pelunasan';

        const activePayoffRows = turunParPayoffDetils.filter(
          (d) => getEffectiveCicilanForRow(d) > 0
        );
        const totalEffectiveCicilan = activePayoffRows.reduce(
          (sum, d) => sum + getEffectiveCicilanForRow(d),
          0
        );
        const totalEffectivePokok = activePayoffRows.reduce(
          (sum, d) => sum + getEffectivePokokForRow(d),
          0
        );

        // Reserve DEPT of active DEPT > 0 loans first so regular installments never mask PAR payoff
        const availableCicilan = Math.max(0, totalEffectiveCicilan - totalDeptAktif);
        const availablePokok =
          totalEffectivePokok > 0 ? Math.max(0, totalEffectivePokok - totalDeptAktif) : 0;

        if (availableCicilan > 0) {
          let matchedPayoffLoans: PendapatanMemberRow[] = [];

          if (payoffCandidates.length === 1) {
            if (availableCicilan > payoffCandidates[0].balance) {
              matchedPayoffLoans = [payoffCandidates[0]];
            }
          } else {
            // Multi-loan PAR payoff reconciliation (2, 3, or more PAR loans):
            // 1) If Pokok is populated and matches an exact subset whose BALANCE sum < availableCicilan, prefer it
            const exactPokokSubset = findExactPokokLoanSubset(
              availablePokok,
              availableCicilan,
              payoffCandidates
            );

            if (exactPokokSubset && exactPokokSubset.length > 0) {
              matchedPayoffLoans = exactPokokSubset;
            } else {
              const sumAllBalances = payoffCandidates.reduce((sum, c) => sum + c.balance, 0);
              if (availableCicilan > sumAllBalances) {
                // Single or combined Detail Cicilan exceeds ALL PAR unpaid loan balances
                matchedPayoffLoans = [...payoffCandidates];
              } else if (activePayoffRows.length >= 2 && totalDeptAktif === 0) {
                // Match distinct Detail rows 1-to-1 against PAR loans (largest balance < rowCicilan)
                // so interest/margin from one loan's payoff row never spills over to an unpaid loan
                const usedLoanKeys = new Set<string>();
                const sortedRows = [...activePayoffRows].sort(
                  (a, b) => getEffectiveCicilanForRow(b) - getEffectiveCicilanForRow(a)
                );
                for (const dRow of sortedRows) {
                  const rowCic = getEffectiveCicilanForRow(dRow);
                  const bestLoan = payoffCandidates.find(
                    (c) => !usedLoanKeys.has(c.rowKey) && rowCic > c.balance
                  );
                  if (bestLoan) {
                    usedLoanKeys.add(bestLoan.rowKey);
                    matchedPayoffLoans.push(bestLoan);
                    consumedPayoffDetils.add(dRow);
                  }
                }
                // Fallback if multiple Detail rows were split payments summing over a PAR loan balance
                if (matchedPayoffLoans.length === 0) {
                  let remainingCicilan = availableCicilan;
                  for (const candidate of payoffCandidates) {
                    if (remainingCicilan > candidate.balance) {
                      remainingCicilan = Math.max(0, remainingCicilan - candidate.balance);
                      matchedPayoffLoans.push(candidate);
                    }
                  }
                }
              } else {
                // Single consolidated Detail row covering a subset of PAR loans
                let remainingCicilan = availableCicilan;
                for (const candidate of payoffCandidates) {
                  if (remainingCicilan > candidate.balance) {
                    remainingCicilan = Math.max(0, remainingCicilan - candidate.balance);
                    matchedPayoffLoans.push(candidate);
                  }
                }
              }
            }
          }

          if (matchedPayoffLoans.length > 0) {
            for (const loan of matchedPayoffLoans) {
              turunParRowKeys.add(loan.rowKey);
              totalPayoffMatchedBalance += loan.balance;
              pushTurunParFinding(loan, payoffKonteks);
            }

            // Mark Detail rows fully absorbed by matched PAR payoff(s) so they don't mask unpaid normal loans
            if (consumedPayoffDetils.size === 0 && activePayoffRows.length === 1) {
              const singleRow = activePayoffRows[0];
              const singleCic = getEffectiveCicilanForRow(singleRow);
              const singlePokok = getEffectivePokokForRow(singleRow);
              const pokokMatchesOnlyPayoff =
                singlePokok > 0 &&
                singlePokok <= totalPayoffMatchedBalance + totalDeptAktif + 5000;
              const cicilanWithinPayoffBand =
                singleCic <= totalPayoffMatchedBalance * 1.45 + totalDeptAktif + 50000;
              if (pokokMatchesOnlyPayoff || cicilanWithinPayoffBand) {
                consumedPayoffDetils.add(singleRow);
              }
            }
          }
        }
      }
    }

    // 1. Evaluate Naik PAR independently per loan with Detil Transaksi reconciliation & Data Transfer exclusion:
    // - Eligible loan: normal position (Ke - Real === 1, NOT already PAR Ke > Real + 1), DEPT === 0, BALANCE > 0
    // - Matched in Data Transfer -> exclude from Naik PAR
    // - Unconsumed Pencairan (Math.abs(pencairan) > 0 not already matched to a Top Up Khusus PAR loan) -> exclude
    // - Multi-loan Detail Cicilan reconciliation:
    //   Allocate |Cicilan| Detail FIRST to any settled Turun PAR loans and to totalDeptAktif (DEPT > 0 loans).
    //   A DEPT === 0 normal loan is ONLY considered paid by Detail cicilan if genuine leftover cicilan remains
    //   after covering active DEPT > 0 loans and settled PAR loans.
    const hasDetailRows = Boolean(matchedDetils && matchedDetils.length > 0);
    const hasUnconsumedPencairanInDetail = hasDetailRows
      ? matchedDetils!.some((d) => Math.abs(d.pencairan) > 0 && !consumedPencairanDetils.has(d))
      : false;

    const totalCicilanDetail = hasDetailRows
      ? matchedDetils!.reduce((sum, d) => sum + Math.abs(d.cicilan), 0)
      : 0;

    let hasExcessCicilanCoveringZeroDeptLoan = false;
    if (hasDetailRows) {
      if (turunParRowKeys.size === 0) {
        // Zero PAR settlements on this customer: keep exact existing Naik PAR threshold
        hasExcessCicilanCoveringZeroDeptLoan =
          totalDeptAktif > 0
            ? totalCicilanDetail > totalDeptAktif + 1000
            : totalCicilanDetail > 0;
      } else {
        // Exclude Detail rows already consumed by Top Up Khusus / Pelunasan / Anggota Keluar
        const unconsumedCicilan = matchedDetils!.reduce((sum, d) => {
          if (consumedPayoffDetils.has(d)) return sum;
          return sum + getEffectiveCicilanForRow(d);
        }, 0);
        const reservedForSettledAndActive =
          totalDeptAktif +
          (consumedPayoffDetils.size === 0 && totalPayoffMatchedBalance > 0
            ? Math.round(totalPayoffMatchedBalance * 1.25)
            : 0);
        hasExcessCicilanCoveringZeroDeptLoan =
          reservedForSettledAndActive > 0
            ? unconsumedCicilan > reservedForSettledAndActive + 1000
            : unconsumedCicilan > 0;
      }
    }

    for (const m of memberLoans) {
      if (turunParRowKeys.has(m.rowKey)) continue;
      if (m.mgKe - m.mgReal === 1 && m.dept === 0 && m.balance > 0) {
        if (hasDetailRows) {
          if (
            hasUnconsumedPencairanInDetail ||
            hasExcessCicilanCoveringZeroDeptLoan ||
            hasTransferMatch
          ) {
            continue;
          }
          findings.push({
            id: m.rowKey,
            fileId: m.fileId,
            fileName: m.fileName,
            noCenter: m.noCenter,
            namaCenter: m.namaCenter,
            hariTanggal: m.hariTanggal,
            namaStaf: m.namaStaf,
            kelompok: m.kelompok,
            noId: m.noId,
            namaNasabah: m.namaNasabah,
            jenis: m.jenis,
            loanIndex: loanIndexByRowKey.get(m.rowKey),
            totalMemberLoans,
            mgKe: m.mgKe,
            mgReal: m.mgReal,
            balance: m.balance,
            dept: m.dept,
            status: 'Naik PAR',
            verifikasiDetail: 'Terverifikasi Detail',
            jumlahOs: m.balance,
            keterangan: existingNotes[m.rowKey] ?? '',
            rtl: existingRtls[m.rowKey] ?? '',
          });
        } else {
          if (hasTransferMatch) {
            continue;
          }
          findings.push({
            id: m.rowKey,
            fileId: m.fileId,
            fileName: m.fileName,
            noCenter: m.noCenter,
            namaCenter: m.namaCenter,
            hariTanggal: m.hariTanggal,
            namaStaf: m.namaStaf,
            kelompok: m.kelompok,
            noId: m.noId,
            namaNasabah: m.namaNasabah,
            jenis: m.jenis,
            loanIndex: loanIndexByRowKey.get(m.rowKey),
            totalMemberLoans,
            mgKe: m.mgKe,
            mgReal: m.mgReal,
            balance: m.balance,
            dept: m.dept,
            status: 'Naik PAR',
            verifikasiDetail: 'Belum Dicek Detail',
            jumlahOs: m.balance,
            keterangan: existingNotes[m.rowKey] ?? '',
            rtl: existingRtls[m.rowKey] ?? '',
          });
        }
      }
    }

    // 2. Evaluate OS Berkurang independently per loan (supports 1, 2, 3, ... N PAR loans per customer):
    //    Already PAR (Ke - Real > 1), LOANS -> DEPT > 0, and BALANCE > 0.
    //    Each qualifying loan keeps its own DEPT nominal and its own independent "Dobel Angsuran" toggle
    //    which switches THAT specific loan to Turun PAR with nominal = that loan's BALANCE.
    const parDeptLoans = memberLoans.filter(
      (m) =>
        !turunParRowKeys.has(m.rowKey) &&
        m.mgKe - m.mgReal > 1 &&
        m.dept > 0 &&
        m.balance > 0
    );

    for (const loan of parDeptLoans) {
      const isDobel = Boolean(checkedDobelAngsuran[loan.rowKey]);
      findings.push({
        id: loan.rowKey,
        fileId: loan.fileId,
        fileName: loan.fileName,
        noCenter: loan.noCenter,
        namaCenter: loan.namaCenter,
        hariTanggal: loan.hariTanggal,
        namaStaf: loan.namaStaf,
        kelompok: loan.kelompok,
        noId: loan.noId,
        namaNasabah: loan.namaNasabah,
        jenis: loan.jenis,
        loanIndex: loanIndexByRowKey.get(loan.rowKey),
        totalMemberLoans,
        mgKe: loan.mgKe,
        mgReal: loan.mgReal,
        balance: loan.balance,
        dept: loan.dept,
        status: isDobel ? 'Turun PAR' : 'OS Berkurang',
        konteks: isDobel ? 'Dobel Angsuran' : undefined,
        canToggleDobelAngsuran: true,
        jumlahOs: isDobel ? loan.balance : loan.dept,
        keterangan: existingNotes[loan.rowKey] ?? '',
        rtl: existingRtls[loan.rowKey] ?? '',
      });
    }
  }

  return findings;
}

/**
 * Build a clean WhatsApp/message-ready recap following the exact PENURUNAN PAR & PENAMBAHAN PAR BARU format.
 * Rows with checkedTransfers[id] === true are excluded from active recap totals and line items.
 */
export function buildRecapText(
  items: FindingItem[],
  checkedTransfers: Record<string, boolean> = {}
): string {
  if (items.length === 0) return '';

  const penurunanItems = items.filter(
    (item) =>
      (item.status === 'OS Berkurang' || item.status === 'Turun PAR') &&
      !checkedTransfers[item.id]
  );
  const naikParItems = items.filter(
    (item) => item.status === 'Naik PAR' && !checkedTransfers[item.id]
  );

  const totalPenurunanOs = penurunanItems.reduce((sum, item) => sum + item.jumlahOs, 0);
  const totalNaikParOs = naikParItems.reduce((sum, item) => sum + item.jumlahOs, 0);

  const formatRecapRow = (row: FindingItem, idx: number): string => {
    const staf =
      row.namaStaf && row.namaStaf !== 'Tidak Terdeteksi' && row.namaStaf !== '-'
        ? ` (${row.namaStaf})`
        : '';
    const multiLoanTag =
      row.totalMemberLoans && row.totalMemberLoans > 1 && row.loanIndex
        ? row.jenis
          ? ` [Pinj ${row.loanIndex}/${row.totalMemberLoans} - ${row.jenis}]`
          : ` [Pinj ${row.loanIndex}/${row.totalMemberLoans}]`
        : '';

    const ket = row.keterangan.trim();
    const rtl = row.rtl.trim();
    const autoCategory =
      row.konteks === 'Pelunasan' || row.konteks === 'Anggota Keluar' ? row.konteks : '';

    let combinedKet = ket;
    if (autoCategory) {
      if (!ket) {
        combinedKet = autoCategory;
      } else if (!ket.toLowerCase().includes(autoCategory.toLowerCase())) {
        combinedKet = `${autoCategory} - ${ket}`;
      }
    }

    let detailSuffix = '';
    if (combinedKet && rtl) {
      detailSuffix = ` - (${combinedKet} | RTL: ${rtl})`;
    } else if (combinedKet) {
      detailSuffix = ` - (${combinedKet})`;
    } else if (rtl) {
      detailSuffix = ` - (RTL: ${rtl})`;
    }
    return `${idx + 1}. ${row.namaNasabah}${staf}${multiLoanTag} — ${formatRupiah(row.jumlahOs)}${detailSuffix}`;
  };

  const lines: string[] = [];

  lines.push('PENURUNAN PAR');
  lines.push(`TOTAL = ${penurunanItems.length} AGT`);
  lines.push(`OUTSTANDING : ${formatRupiah(totalPenurunanOs)}`);
  penurunanItems.forEach((row, idx) => {
    lines.push(formatRecapRow(row, idx));
  });

  lines.push('');

  lines.push('PENAMBAHAN PAR BARU');
  lines.push(`TOTAL = ${naikParItems.length} AGT`);
  lines.push(`OUTSTANDING : ${formatRupiah(totalNaikParOs)}`);
  naikParItems.forEach((row, idx) => {
    lines.push(formatRecapRow(row, idx));
  });

  return lines.join('\n').trim();
}

export function exportToExcel(
  items: FindingItem[],
  checkedTransfers: Record<string, boolean> = {},
  filePrefix = 'Rekap_PAR_OS_KOMIDA'
): void {
  const rows = items.map((item, index) => ({
    No: index + 1,
    'ID Nasabah': item.noId || '-',
    'Nama Nasabah': item.namaNasabah,
    'Jenis Pinjaman': formatFindingLoanIdentity(item) || '-',
    'No Center': item.noCenter,
    'Nama Center': item.namaCenter || '-',
    'Hari / Tanggal': item.hariTanggal,
    'Nama Staf': item.namaStaf,
    'MG Ke': item.mgKe,
    'MG Real': item.mgReal,
    Status: item.status,
    'Verifikasi Detail': item.konteks
      ? item.verifikasiDetail
        ? `${item.verifikasiDetail} (${item.konteks})`
        : item.konteks
      : item.verifikasiDetail || '-',
    'Verifikasi Transfer': checkedTransfers[item.id] ? 'Terverifikasi Transfer' : '-',
    'Jumlah OS (Rp)': item.jumlahOs,
    'Balance Pinjaman (Rp)': item.balance,
    'Dept Pokok (Rp)': item.dept,
    'Keterangan Manual': item.keterangan.trim(),
    'RTL (Rencana Tindak Lanjut)': item.rtl.trim(),
    'Nama File PDF': item.fileName,
  }));

  const worksheet = XLSX.utils.json_to_sheet(rows);
  worksheet['!cols'] = [
    { wch: 5 },
    { wch: 12 },
    { wch: 26 },
    { wch: 14 },
    { wch: 11 },
    { wch: 20 },
    { wch: 24 },
    { wch: 18 },
    { wch: 8 },
    { wch: 8 },
    { wch: 14 },
    { wch: 20 },
    { wch: 22 },
    { wch: 18 },
    { wch: 20 },
    { wch: 16 },
    { wch: 30 },
    { wch: 30 },
    { wch: 28 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Temuan PAR & OS');

  const dateStamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(workbook, `${filePrefix}_${dateStamp}.xlsx`);
}

export function exportToCsv(
  items: FindingItem[],
  checkedTransfers: Record<string, boolean> = {},
  filePrefix = 'Rekap_PAR_OS_KOMIDA'
): void {
  const headers = [
    'No',
    'ID Nasabah',
    'Nama Nasabah',
    'Jenis Pinjaman',
    'No Center',
    'Nama Center',
    'Hari / Tanggal',
    'Nama Staf',
    'MG Ke',
    'MG Real',
    'Status',
    'Verifikasi Detail',
    'Verifikasi Transfer',
    'Jumlah OS',
    'Balance Pinjaman',
    'Dept Pokok',
    'Keterangan Manual',
    'RTL (Rencana Tindak Lanjut)',
    'Nama File PDF',
  ];

  const escapeCsv = (val: string | number): string => {
    const str = String(val ?? '');
    if (/[",\n\r;]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = [headers.map(escapeCsv).join(',')];
  items.forEach((item, index) => {
    lines.push(
      [
        index + 1,
        item.noId || '-',
        item.namaNasabah,
        formatFindingLoanIdentity(item) || '-',
        item.noCenter,
        item.namaCenter || '-',
        item.hariTanggal,
        item.namaStaf,
        item.mgKe,
        item.mgReal,
        item.status,
        item.konteks
          ? item.verifikasiDetail
            ? `${item.verifikasiDetail} (${item.konteks})`
            : item.konteks
          : item.verifikasiDetail || '-',
        checkedTransfers[item.id] ? 'Terverifikasi Transfer' : '-',
        item.jumlahOs,
        item.balance,
        item.dept,
        item.keterangan.trim(),
        item.rtl.trim(),
        item.fileName,
      ]
        .map(escapeCsv)
        .join(',')
    );
  });

  const bom = '\uFEFF';
  const blob = new Blob([bom + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const dateStamp = new Date().toISOString().slice(0, 10);
  link.href = url;
  link.download = `${filePrefix}_${dateStamp}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

function cleanKelompokValue(rawKelompok: string): string {
  const trimmed = (rawKelompok || '').trim();
  if (!trimmed || trimmed === '-') return '';
  return trimmed.replace(/^KELOMPOK\s*[-–:]?\s*/i, '').trim();
}

/**
 * Export Data Transfer Excel file matching the exact DATA TRANSFER.xlsx column layout
 * so the downloaded file can be directly re-uploaded into the Data Transfer slot.
 * Merges any previously uploaded Data Transfer rows with newly checked Transfer rows,
 * deduplicating by normalized Center + right-to-left normalized ID.
 */
export function exportDataTransferExcel(
  items: FindingItem[],
  checkedTransfers: Record<string, boolean>,
  existingTransferRows: DataTransferRow[],
  filePrefix = 'DATA_TRANSFER'
): void {
  const headers = [
    'Nama Anggota',
    'ID',
    'Center',
    'Kelompok',
    'Nominal Cash',
    'Nominal TF',
    'Keterangan',
    'Staff',
  ];

  type TransferExportRow = {
    'Nama Anggota': string;
    ID: string;
    Center: string;
    Kelompok: string;
    'Nominal Cash': number;
    'Nominal TF': number;
    Keterangan: string;
    Staff: string;
  };

  const rows: TransferExportRow[] = [];
  const seenKeys = new Set<string>();

  const buildDedupKey = (center: string, id: string, name: string): string => {
    const nc = center && center !== '-' ? normalizeCenter(center) : '';
    const nid = normalizeMemberId(id);
    if (nid) return `${nc}::ID::${nid}`;
    return `${nc}::NAME::${normalizeName(name)}`;
  };

  for (const t of existingTransferRows) {
    const key = buildDedupKey(t.noCenter, t.noId, t.namaNasabah);
    if (seenKeys.has(key)) continue;
    seenKeys.add(key);

    rows.push({
      'Nama Anggota': t.namaNasabah,
      ID: t.noId || '',
      Center: t.noCenter && t.noCenter !== '-' ? t.noCenter : '',
      Kelompok: cleanKelompokValue(t.kelompok),
      'Nominal Cash': t.nominalCash,
      'Nominal TF': t.nominalTf,
      Keterangan: t.keterangan.trim() || 'TRANSFER',
      Staff: t.namaStaf && t.namaStaf !== '-' && t.namaStaf !== 'Tidak Terdeteksi' ? t.namaStaf : '',
    });
  }

  for (const item of items) {
    if (!checkedTransfers[item.id]) continue;
    const key = buildDedupKey(item.noCenter, item.noId, item.namaNasabah);
    if (seenKeys.has(key)) continue;
    seenKeys.add(key);

    rows.push({
      'Nama Anggota': item.namaNasabah,
      ID: item.noId || '',
      Center: item.noCenter && item.noCenter !== '-' ? item.noCenter : '',
      Kelompok: cleanKelompokValue(item.kelompok),
      'Nominal Cash': 0,
      'Nominal TF': item.jumlahOs,
      Keterangan: item.keterangan.trim() || 'TRANSFER',
      Staff:
        item.namaStaf && item.namaStaf !== '-' && item.namaStaf !== 'Tidak Terdeteksi'
          ? item.namaStaf
          : '',
    });
  }

  const worksheet = XLSX.utils.json_to_sheet(rows, { header: headers });
  worksheet['!cols'] = [
    { wch: 28 },
    { wch: 14 },
    { wch: 10 },
    { wch: 11 },
    { wch: 15 },
    { wch: 15 },
    { wch: 26 },
    { wch: 20 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Data Transfer');

  const dateStamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(workbook, `${filePrefix}_${dateStamp}.xlsx`);
}

const SUKARELA_LIMIT_THRESHOLD = 150000;

/**
 * Evaluate Sampling Tabungan (Simpanan Sukarela withdrawal) findings without rule conflicts:
 * - Included whenever sukarelaWithd > 0 AND (sukarelaWithd > 150.000 OR sukarelaWithd > totalDebet),
 *   where totalDebet = loansDept + wajibDept + hariRayaDept.
 * - Automatic remark:
 *   - sukarelaWithd > totalDebet -> "Pengambilan melebihi debet" (+ "> Rp 150.000" if > 150.000)
 *   - sukarelaWithd > 150.000 && sukarelaWithd <= totalDebet -> "Cukup angsuran" (+ "> Rp 150.000")
 */
export function evaluateSukarelaWithdrawals(
  savingsRows: PendapatanSavingsRow[],
  detilRows: DetilTransaksiRow[],
  existingNotes: Record<string, string> = {},
  existingRtls: Record<string, string> = {}
): SukarelaFindingItem[] {
  // Optional enrichment map from Detil Transaksi when a Sukarela withdrawal column is present
  const detilWithdByCenterId = new Map<string, number>();
  const detilWithdByCenterName = new Map<string, number>();

  for (const d of detilRows) {
    const withd = d.sukarelaWithd ? Math.abs(d.sukarelaWithd) : 0;
    if (withd <= 0) continue;
    if (d.normId) {
      const k = `${d.normCenter}::${d.normId}`;
      detilWithdByCenterId.set(k, (detilWithdByCenterId.get(k) || 0) + withd);
    }
    if (d.normName) {
      const k = `${d.normCenter}::${d.normName}`;
      detilWithdByCenterName.set(k, (detilWithdByCenterName.get(k) || 0) + withd);
    }
  }

  // Group savings rows per member within each file (handles page-break splits cleanly)
  const memberGroups = new Map<string, PendapatanSavingsRow[]>();
  for (const s of savingsRows) {
    const groupKey = `${s.fileId}::${s.normCenter}::${s.normId || s.normName}::${s.normName}`;
    const list = memberGroups.get(groupKey);
    if (list) list.push(s);
    else memberGroups.set(groupKey, [s]);
  }

  const results: SukarelaFindingItem[] = [];

  for (const group of memberGroups.values()) {
    const first = group[0];
    const loansDept = group.reduce((sum, r) => sum + Math.max(0, r.loansDept), 0);
    const wajibDept = group.reduce((sum, r) => sum + Math.max(0, r.wajibDept), 0);
    const hariRayaDept = group.reduce((sum, r) => sum + Math.max(0, r.hariRayaDept), 0);
    const sukarelaDept = group.reduce((sum, r) => sum + Math.max(0, r.sukarelaDept), 0);
    const sukarelaBalance = group.reduce(
      (max, r) => Math.max(max, Math.max(0, r.sukarelaBalance)),
      0
    );
    let jumlahPengambilan = group.reduce((sum, r) => sum + Math.abs(r.sukarelaWithd), 0);

    if (jumlahPengambilan <= 0) {
      const detilFallback =
        (first.normId
          ? detilWithdByCenterId.get(`${first.normCenter}::${first.normId}`)
          : undefined) ??
        (first.normName
          ? detilWithdByCenterName.get(`${first.normCenter}::${first.normName}`)
          : undefined) ??
        0;
      jumlahPengambilan = detilFallback;
    }

    if (jumlahPengambilan <= 0) continue;

    const totalDebet = loansDept + wajibDept + hariRayaDept;
    const overLimit150k = jumlahPengambilan > SUKARELA_LIMIT_THRESHOLD;
    const overTotalDebet = jumlahPengambilan > totalDebet;

    if (!overLimit150k && !overTotalDebet) continue;

    const keteranganOtomatis: SukarelaAutoStatus = overTotalDebet
      ? 'Pengambilan melebihi angsuran'
      : 'Cukup angsuran';

    const alasan: SukarelaRuleReason = overTotalDebet
      ? overLimit150k
        ? 'Pengambilan melebihi angsuran (> Rp 150.000)'
        : 'Pengambilan melebihi angsuran'
      : 'Cukup angsuran (> Rp 150.000)';

    const id = `${first.fileId}-suk-${first.normCenter}-${first.normId || first.normName}`;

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
      loansDept,
      wajibDept,
      hariRayaDept,
      totalDebet,
      sukarelaBalance,
      sukarelaDept,
      jumlahPengambilan,
      keteranganOtomatis,
      alasan,
      overLimit150k,
      overTotalDebet,
      keterangan: existingNotes[id] ?? '',
      rtl: existingRtls[id] ?? '',
    });
  }

  return results;
}

export function buildSukarelaRecapText(items: SukarelaFindingItem[]): string {
  if (items.length === 0) return '';

  const totalPengambilan = items.reduce((sum, item) => sum + item.jumlahPengambilan, 0);

  const lines: string[] = [
    'SAMPLING TABUNGAN (PENGAMBILAN SIMPANAN SUKARELA)',
    `TOTAL = ${items.length} AGT`,
    `NOMINAL : ${formatRupiah(totalPengambilan)}`,
  ];

  items.forEach((row, idx) => {
    const cleanCenter = (row.noCenter || '-')
      .trim()
      .replace(/^(?:CTR|CENTER)\s+/i, '');
    const cleanName = (row.namaNasabah || '').trim().toUpperCase();
    const cleanStaf = (row.namaStaf || '').trim();
    const hasStaf = Boolean(
      cleanStaf && cleanStaf !== 'Tidak Terdeteksi' && cleanStaf !== '-'
    );
    const identityParts = [
      `CTR ${cleanCenter}`,
      cleanName,
      hasStaf ? cleanStaf.toUpperCase() : '',
    ].filter(Boolean);
    const ket = row.keterangan.trim();
    const rtl = row.rtl.trim();
    let detailSuffix = '';
    if (ket && rtl) {
      detailSuffix = ` - (${ket} | RTL: ${rtl})`;
    } else if (ket) {
      detailSuffix = ` - (${ket})`;
    } else if (rtl) {
      detailSuffix = ` - (RTL: ${rtl})`;
    }
    lines.push(
      `${idx + 1}. ${identityParts.join(' - ')} — Tarik ${formatRupiah(row.jumlahPengambilan)} | Debet ${formatRupiah(row.totalDebet)} (ANG ${formatRupiah(row.loansDept)}, W ${formatRupiah(row.wajibDept)}, HR ${formatRupiah(row.hariRayaDept)}) [${row.keteranganOtomatis}]${detailSuffix}`
    );
  });

  return lines.join('\n').trim();
}

export function exportSukarelaToExcel(
  items: SukarelaFindingItem[],
  filePrefix = 'Rekap_Sampling_Tabungan_Sukarela'
): void {
  const rows = items.map((item, index) => ({
    No: index + 1,
    'ID Nasabah': item.noId || '-',
    'Nama Anggota': item.namaNasabah,
    'No Center': item.noCenter,
    'Nama Center': item.namaCenter || '-',
    'Hari / Tanggal': item.hariTanggal,
    'Nama Staf': item.namaStaf,
    'Keterangan Otomatis': item.alasan,
    'Status Otomatis': item.keteranganOtomatis,
    'Debet Loans (Rp)': item.loansDept,
    'Debet Wajib (Rp)': item.wajibDept,
    'Debet Hari Raya (Rp)': item.hariRayaDept,
    'Total Debet (Rp)': item.totalDebet,
    'Saldo Sukarela (Rp)': item.sukarelaBalance,
    'Debet Sukarela (Rp)': item.sukarelaDept,
    'Jumlah Pengambilan (Rp)': item.jumlahPengambilan,
    'Keterangan Manual': item.keterangan.trim(),
    'RTL (Rencana Tindak Lanjut)': item.rtl.trim(),
    'Nama File PDF': item.fileName,
  }));

  const worksheet = XLSX.utils.json_to_sheet(rows);
  worksheet['!cols'] = [
    { wch: 5 },
    { wch: 12 },
    { wch: 26 },
    { wch: 11 },
    { wch: 20 },
    { wch: 22 },
    { wch: 18 },
    { wch: 36 },
    { wch: 26 },
    { wch: 16 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
    { wch: 18 },
    { wch: 18 },
    { wch: 22 },
    { wch: 28 },
    { wch: 28 },
    { wch: 28 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Sampling Tabungan');

  const dateStamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(workbook, `${filePrefix}_${dateStamp}.xlsx`);
}

export function exportSukarelaToCsv(
  items: SukarelaFindingItem[],
  filePrefix = 'Rekap_Sampling_Tabungan_Sukarela'
): void {
  const headers = [
    'No',
    'ID Nasabah',
    'Nama Anggota',
    'No Center',
    'Nama Center',
    'Hari / Tanggal',
    'Nama Staf',
    'Keterangan Otomatis',
    'Status Otomatis',
    'Debet Loans',
    'Debet Wajib',
    'Debet Hari Raya',
    'Total Debet',
    'Saldo Sukarela',
    'Debet Sukarela',
    'Jumlah Pengambilan',
    'Keterangan Manual',
    'RTL (Rencana Tindak Lanjut)',
    'Nama File PDF',
  ];

  const escapeCsv = (val: string | number): string => {
    const str = String(val ?? '');
    if (/[",\n\r;]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = [headers.map(escapeCsv).join(',')];
  items.forEach((item, index) => {
    lines.push(
      [
        index + 1,
        item.noId || '-',
        item.namaNasabah,
        item.noCenter,
        item.namaCenter || '-',
        item.hariTanggal,
        item.namaStaf,
        item.alasan,
        item.keteranganOtomatis,
        item.loansDept,
        item.wajibDept,
        item.hariRayaDept,
        item.totalDebet,
        item.sukarelaBalance,
        item.sukarelaDept,
        item.jumlahPengambilan,
        item.keterangan.trim(),
        item.rtl.trim(),
        item.fileName,
      ]
        .map(escapeCsv)
        .join(',')
    );
  });

  const bom = '\uFEFF';
  const blob = new Blob([bom + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const dateStamp = new Date().toISOString().slice(0, 10);
  link.href = url;
  link.download = `${filePrefix}_${dateStamp}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

const INDONESIAN_MONTH_SHORT: Record<string, string> = {
  januari: 'Jan',
  january: 'Jan',
  jan: 'Jan',
  februari: 'Feb',
  february: 'Feb',
  pebruari: 'Feb',
  feb: 'Feb',
  peb: 'Feb',
  maret: 'Mar',
  march: 'Mar',
  mar: 'Mar',
  april: 'Apr',
  apr: 'Apr',
  mei: 'Mei',
  may: 'Mei',
  juni: 'Jun',
  june: 'Jun',
  jun: 'Jun',
  juli: 'Jul',
  july: 'Jul',
  jul: 'Jul',
  agustus: 'Agu',
  august: 'Agu',
  agu: 'Agu',
  agt: 'Agu',
  aug: 'Agu',
  september: 'Sep',
  sept: 'Sep',
  sep: 'Sep',
  oktober: 'Okt',
  october: 'Okt',
  okt: 'Okt',
  oct: 'Okt',
  november: 'Nov',
  nopember: 'Nov',
  nov: 'Nov',
  nop: 'Nov',
  desember: 'Des',
  december: 'Des',
  des: 'Des',
  dec: 'Des',
};

const MONTH_INDEX_SHORT = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
];

function shortenDatePart(rawDate: string): string {
  const cleaned = rawDate.trim();
  if (!cleaned) return '';

  // Format: "16 Desember 2026" or "16 Des 2026" or "16 Desember"
  const textMonthMatch = cleaned.match(/^(\d{1,2})\s+([A-Za-z]+)(?:\s+(\d{2,4}))?$/);
  if (textMonthMatch) {
    const day = parseInt(textMonthMatch[1], 10);
    const shortMonth = INDONESIAN_MONTH_SHORT[textMonthMatch[2].toLowerCase()];
    if (shortMonth) {
      const rawYear = textMonthMatch[3];
      const fullYear = rawYear ? (rawYear.length === 2 ? `20${rawYear}` : rawYear) : '';
      return fullYear ? `${day} ${shortMonth} ${fullYear}` : `${day} ${shortMonth}`;
    }
  }

  // Format: "DD-MM-YYYY" or "DD/MM/YYYY"
  const dmyMatch = cleaned.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (dmyMatch) {
    const day = parseInt(dmyMatch[1], 10);
    const monthIdx = parseInt(dmyMatch[2], 10) - 1;
    if (monthIdx >= 0 && monthIdx < 12) {
      const rawYear = dmyMatch[3];
      const fullYear = rawYear.length === 2 ? `20${rawYear}` : rawYear;
      return `${day} ${MONTH_INDEX_SHORT[monthIdx]} ${fullYear}`;
    }
  }

  // Format: "YYYY-MM-DD"
  const ymdMatch = cleaned.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (ymdMatch) {
    const monthIdx = parseInt(ymdMatch[2], 10) - 1;
    const day = parseInt(ymdMatch[3], 10);
    if (monthIdx >= 0 && monthIdx < 12) {
      return `${day} ${MONTH_INDEX_SHORT[monthIdx]} ${ymdMatch[1]}`;
    }
  }

  return cleaned;
}

/**
 * Format "Rabu, 16 Desember 2026" into compact 2-line parts: { hari: "Rabu", tanggal: "16 Des 2026" }.
 */
export function formatCompactHariTanggal(raw: string): { hari: string; tanggal: string | null } {
  const trimmed = (raw || '').trim();
  if (!trimmed || trimmed === '-') return { hari: '-', tanggal: null };

  const commaIdx = trimmed.indexOf(',');
  if (commaIdx > 0) {
    const dayPart = trimmed.slice(0, commaIdx).trim();
    const datePart = trimmed.slice(commaIdx + 1).trim();
    if (dayPart && datePart) {
      return { hari: dayPart, tanggal: shortenDatePart(datePart) };
    }
  }

  const spaceMatch = trimmed.match(
    /^(Senin|Selasa|Rabu|Kamis|Jumat|Jum'at|Sabtu|Minggu)\s+(.+)$/i
  );
  if (spaceMatch) {
    return { hari: spaceMatch[1], tanggal: shortenDatePart(spaceMatch[2]) };
  }

  const shortened = shortenDatePart(trimmed);
  return { hari: shortened, tanggal: null };
}

/**
 * Shorten "KELOMPOK - 001" into "KLPK - 001".
 */
export function formatShortKelompok(rawKelompok: string): string {
  const trimmed = (rawKelompok || '').trim();
  if (!trimmed || trimmed === '-') return '';
  return trimmed.replace(/^KELOMPOK\b/i, 'KLPK');
}


