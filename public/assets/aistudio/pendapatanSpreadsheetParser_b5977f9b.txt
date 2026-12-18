import * as XLSX from 'xlsx';
import type {
  ParsedPendapatanFile,
  PendapatanMemberRow,
  PendapatanSavingsRow,
} from '../types/report';
import {
  normalizeCenter,
  normalizeMemberId,
  normalizeName,
  parseAmount,
  parseStrictInt,
} from './formatters';

type SavingsBlockKind =
  | 'loans'
  | 'wajib'
  | 'sukarela'
  | 'hari_raya'
  | 'pensiun'
  | 'qurban'
  | 'pendidikan'
  | 'other'
  | null;

type SubRole = 'bal' | 'dept' | 'withd' | null;

function cleanCell(val: unknown): string {
  return String(val ?? '')
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function classifyParentBlock(raw: string): SavingsBlockKind {
  const upper = raw.toUpperCase().replace(/\s+/g, ' ').trim();
  const compact = upper.replace(/[^A-Z0-9]/g, '');
  if (!compact) return null;

  if (/\b(?:LOANS?|PINJAMAN)\b/.test(upper) || /^LOANS?$/.test(compact)) {
    return 'loans';
  }
  if (
    /\b(?:HARI\s*RAYA|H\.?\s*RAYA|HARIRAYA|LEBARAN|IDUL\s*FITRI|SHR|HR)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:HARIRAYA|HARI|RAYA|LEBARAN|HR|SHR|HRAYA)$/.test(compact)
  ) {
    return 'hari_raya';
  }
  if (
    /\b(?:SUKARELA|SUKA\s*RELA|VOLUNTARY|SS)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:SUKARELA|SUKA|RELA|VOLUNTARY|SS)$/.test(compact)
  ) {
    return 'sukarela';
  }
  if (
    /\b(?:WAJIB|WJB|SW)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:WAJIB|WJB|SW)$/.test(compact)
  ) {
    return 'wajib';
  }
  if (
    /\b(?:PENSIUN|SP)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:PENSIUN|SP)$/.test(compact)
  ) {
    return 'pensiun';
  }
  if (
    /\b(?:QURBAN|KURBAN)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:QURBAN|KURBAN)$/.test(compact)
  ) {
    return 'qurban';
  }
  if (
    /\b(?:PENDIDIKAN|PEND\.?)\b/.test(upper) ||
    /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:PENDIDIKAN|PEND)$/.test(compact)
  ) {
    return 'pendidikan';
  }
  if (/\b(?:SIMPANAN|SIMP\.?|DANA|RESIKO|KHUSUS|PERUMAHAN|KESEHATAN|POKOK|LAIN)\b/.test(upper)) {
    return 'other';
  }
  return null;
}

function classifySubRole(raw: string): SubRole {
  const upper = raw.toUpperCase().replace(/\s+/g, ' ').trim();
  const compact = upper.replace(/[\s./-]+/g, '');
  if (!compact) return null;

  if (/^(?:BAL|BALANCE|SALDO|SLD)$/.test(compact) || /\b(?:BAL|BALANCE|SALDO)\b/.test(upper)) {
    if (!/\b(?:DEPT|DEBET|DEBIT|WITHD|WITHDR|WD|TARIK)\b/.test(upper)) return 'bal';
  }
  if (
    /^(?:DEPT|DEBIT|DEBET|DEP|DEPO|DEPOSIT|DEPTPOKOK|SETOR|MASUK)$/.test(compact) ||
    /\b(?:DEPT|DEBET|DEBIT|SETOR)\b/.test(upper)
  ) {
    if (!/\b(?:WITHD|WITHDR|WD|TARIK)\b/.test(upper)) return 'dept';
  }
  if (
    /^(?:WITHD|WITHDR|WITH|WITHDRAW|WITHDRAWAL|WDRW|WTH|WD|TARIK|PENARIKAN|AMBIL|KELUAR|OUT)$/.test(
      compact
    ) ||
    /\b(?:WITHD|WITHDR|WITHDRAW|TARIK|PENARIKAN|AMBIL)\b/.test(upper)
  ) {
    return 'withd';
  }
  return null;
}

function extractCenterFromFileName(fileName: string): string {
  const base = fileName.replace(/\.[^.]+$/, '');
  const explicit = base.match(/(?:center|ctr|c)[_\-\s]*(\d{1,5})/i);
  if (explicit) return explicit[1];
  const segments = base.split(/[^0-9]+/).filter(Boolean);
  for (let i = segments.length - 1; i >= 0; i--) {
    const seg = segments[i];
    if (seg.length <= 4 && !/^20\d{2}$/.test(seg)) {
      return seg;
    }
  }
  return '-';
}

interface SpreadsheetHeaderMap {
  leafRowIdx: number;
  idCol: number;
  nasabahCol: number;
  keCol: number;
  realCol: number;
  jenisCol: number;
  loansBalCol: number;
  loansDeptCol: number;
  wajibDeptCol: number;
  sukarelaBalCol: number;
  sukarelaDeptCol: number;
  sukarelaWithdCol: number;
  hariRayaBalCol: number;
  hariRayaDeptCol: number;
  hariRayaWithdCol: number;
}

function detectSpreadsheetPendapatanHeaders(grid: string[][]): SpreadsheetHeaderMap | null {
  const maxScan = Math.min(grid.length, 30);
  let bestLeafRow = -1;
  let bestScore = 0;

  for (let r = 0; r < maxScan; r++) {
    const row = grid[r];
    if (!row || row.length === 0) continue;
    const joined = row.map((c) => c.toUpperCase()).join(' ');
    let score = 0;
    if (/\bNASABAH\b|\bNAMA\b/.test(joined)) score += 2;
    if (/\bKE\b/.test(joined)) score += 2;
    if (/\bREAL\b/.test(joined)) score += 2;
    if (/\bBAL(ANCE)?\b/.test(joined)) score += 3;
    if (/\bDEPT\b|\bDEBET\b|\bDEBIT\b/.test(joined)) score += 3;
    if (/\bWITHD\w*\b/.test(joined)) score += 2;
    if (/\bJENIS\b/.test(joined)) score += 1;

    if (score > bestScore) {
      bestScore = score;
      bestLeafRow = r;
    }
  }

  if (bestLeafRow === -1 || bestScore < 6) return null;

  const leafRow = grid[bestLeafRow];
  const parentRow = bestLeafRow > 0 ? grid[bestLeafRow - 1] : [];
  const grandParentRow = bestLeafRow > 1 ? grid[bestLeafRow - 2] : [];
  const colCount = Math.max(leafRow.length, parentRow.length, grandParentRow.length);

  // Build explicit parent block per column (supporting merged cells AND CSV forward-fill)
  const resolvedParent: SavingsBlockKind[] = Array(colCount).fill(null);
  let activeParent: SavingsBlockKind = null;

  for (let c = 0; c < colCount; c++) {
    const combinedParent = [grandParentRow[c] || '', parentRow[c] || '']
      .filter(Boolean)
      .join(' ')
      .trim();
    const explicitBlock = classifyParentBlock(combinedParent);
    const leafText = (leafRow[c] || '').toUpperCase();

    if (explicitBlock) {
      activeParent = explicitBlock;
      resolvedParent[c] = explicitBlock;
    } else if (classifySubRole(leafText) !== null || /^(?:JENIS|AMOUNT|PLAFOND)$/i.test(leafText)) {
      resolvedParent[c] = activeParent;
    } else if (/^(?:NO\.?\s*ID|ID|NASABAH|NAMA|KE|REAL|MG)$/i.test(leafText)) {
      activeParent = null;
      resolvedParent[c] = null;
    } else {
      resolvedParent[c] = activeParent;
    }
  }

  let idCol = -1;
  let nasabahCol = -1;
  let keCol = -1;
  let realCol = -1;
  let jenisCol = -1;
  let loansBalCol = -1;
  let loansDeptCol = -1;
  let wajibDeptCol = -1;
  let sukarelaBalCol = -1;
  let sukarelaDeptCol = -1;
  let sukarelaWithdCol = -1;
  let hariRayaBalCol = -1;
  let hariRayaDeptCol = -1;
  let hariRayaWithdCol = -1;

  for (let c = 0; c < colCount; c++) {
    const leaf = (leafRow[c] || '').toUpperCase().trim();
    const parent = (parentRow[c] || '').toUpperCase().trim();
    const combined = `${parent} ${leaf}`.trim();

    if (idCol === -1 && /^(?:NO\.?\s*)?ID$|ID\s*(?:NASABAH|ANGGOTA)|CLIENT\s*ID/.test(combined)) {
      idCol = c;
      continue;
    }
    if (
      nasabahCol === -1 &&
      (/^(?:NAMA\s*)?NASABAH$|^NAMA(?:\s*ANGGOTA)?$/.test(combined) ||
        (/\bNASABAH\b/.test(combined) && !/\bID\b/.test(combined)))
    ) {
      nasabahCol = c;
      continue;
    }
    if (keCol === -1 && /^(?:MG\s*)?KE\.?$/.test(combined)) {
      keCol = c;
      continue;
    }
    if (realCol === -1 && /^(?:MG\s*)?REAL\.?$/.test(combined)) {
      realCol = c;
      continue;
    }
    if (jenisCol === -1 && /\bJENIS\b/.test(combined)) {
      jenisCol = c;
      continue;
    }

    const block = classifyParentBlock(combined) ?? resolvedParent[c];
    const role = classifySubRole(leaf) ?? classifySubRole(combined);

    if (block === 'loans') {
      if (role === 'bal' && loansBalCol === -1) loansBalCol = c;
      else if (role === 'dept' && loansDeptCol === -1) loansDeptCol = c;
    } else if (block === 'wajib') {
      if (role === 'dept' && wajibDeptCol === -1) wajibDeptCol = c;
    } else if (block === 'sukarela') {
      if (role === 'bal' && sukarelaBalCol === -1) sukarelaBalCol = c;
      else if (role === 'dept' && sukarelaDeptCol === -1) sukarelaDeptCol = c;
      else if (role === 'withd' && sukarelaWithdCol === -1) sukarelaWithdCol = c;
    } else if (block === 'hari_raya') {
      if (role === 'bal' && hariRayaBalCol === -1) hariRayaBalCol = c;
      else if (role === 'dept' && hariRayaDeptCol === -1) hariRayaDeptCol = c;
      else if (role === 'withd' && hariRayaWithdCol === -1) hariRayaWithdCol = c;
    }
  }

  // Fallback for single-column standalone SIMPANAN HARI RAYA header without BALANCE/DEPT sub-row
  if (hariRayaDeptCol === -1) {
    for (let c = 0; c < colCount; c++) {
      const combined = `${parentRow[c] || ''} ${leafRow[c] || ''}`.trim();
      if (classifyParentBlock(combined) === 'hari_raya' && classifySubRole(leafRow[c] || '') === null) {
        hariRayaDeptCol = c;
        break;
      }
    }
  }

  if (nasabahCol === -1 || keCol === -1 || realCol === -1 || loansDeptCol === -1) {
    return null;
  }

  return {
    leafRowIdx: bestLeafRow,
    idCol,
    nasabahCol,
    keCol,
    realCol,
    jenisCol,
    loansBalCol,
    loansDeptCol,
    wajibDeptCol,
    sukarelaBalCol,
    sukarelaDeptCol,
    sukarelaWithdCol,
    hariRayaBalCol,
    hariRayaDeptCol,
    hariRayaWithdCol,
  };
}

export function parsePendapatanSpreadsheet(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): ParsedPendapatanFile {
  const workbook = XLSX.read(buffer, { type: 'array', raw: false });
  const members: PendapatanMemberRow[] = [];
  const savingsRows: PendapatanSavingsRow[] = [];

  let noCenter = '-';
  let namaCenter = '-';
  let hariTanggal = 'Tidak Terdeteksi';
  let namaStaf = 'Tidak Terdeteksi';
  let foundAnyHeader = false;

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;

    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      blankrows: false,
    });
    if (rawMatrix.length === 0) continue;

    // Build raw multiline grid (preserving \n) and cleaned single-line grid
    const rawLinesGrid: string[][] = rawMatrix.map((row) =>
      Array.isArray(row)
        ? row.map((cell) =>
            cell === null || cell === undefined
              ? ''
              : String(cell)
                  .replace(/\u00a0/g, ' ')
                  .replace(/\r\n/g, '\n')
                  .replace(/\r/g, '\n')
                  .trim()
          )
        : []
    );

    const grid: string[][] = rawLinesGrid.map((row) => row.map((cell) => cleanCell(cell)));

    const merges = sheet['!merges'] || [];
    for (const m of merges) {
      const topLeftVal = grid[m.s.r]?.[m.s.c] || '';
      const topLeftRaw = rawLinesGrid[m.s.r]?.[m.s.c] || '';
      if (!topLeftVal) continue;
      for (let r = m.s.r; r <= m.e.r && r < grid.length; r++) {
        if (!grid[r]) continue;
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (!grid[r][c]) grid[r][c] = topLeftVal;
          if (!rawLinesGrid[r][c]) rawLinesGrid[r][c] = topLeftRaw;
        }
      }
    }

    // Extract metadata from top rows
    for (let r = 0; r < Math.min(grid.length, 15); r++) {
      const line = grid[r].filter(Boolean).join(' ');
      if (!line) continue;

      if (noCenter === '-') {
        const ctrMatch = line.match(
          /\b(?:NO\.?\s*)?CENTER\s*[:\-]\s*(\d{1,5})(?:\s*[-–/]\s*([A-Za-z0-9 .,'/()-]+))?/i
        );
        if (ctrMatch) {
          noCenter = ctrMatch[1];
          if (ctrMatch[2]) namaCenter = ctrMatch[2].trim();
        }
      }
      if (hariTanggal === 'Tidak Terdeteksi') {
        const dateMatch = line.match(
          /\b(?:HARI\s*\/?\s*TANGGAL|TANGGAL|TGL)\s*[:\-]\s*(.+?)(?:\s{2,}|LOAN|STAFF|STAF|CENTER|$)/i
        );
        if (dateMatch && dateMatch[1].trim()) {
          hariTanggal = dateMatch[1].trim();
        }
      }
      if (namaStaf === 'Tidak Terdeteksi') {
        const stafMatch = line.match(
          /\b(?:LOAN\s*OFFICER|NAMA\s*STAF|STAF|STAFF|PETUGAS)\s*[:\-]\s*([A-Za-z .,'-]+?)(?:\s{2,}|HALAMAN|PAGE|CENTER|$)/i
        );
        if (stafMatch && stafMatch[1].trim()) {
          namaStaf = stafMatch[1].trim();
        }
      }
    }

    if (noCenter === '-') {
      noCenter = extractCenterFromFileName(fileName);
    }
    const normCenter = normalizeCenter(noCenter);

    const headerMap = detectSpreadsheetPendapatanHeaders(grid);
    if (!headerMap) continue;
    foundAnyHeader = true;

    let currentKelompok = '';
    let activeMember: {
      noId: string;
      namaNasabah: string;
      kelompok: string;
      loansDept: number;
      wajibDept: number;
      sukarelaBalance: number;
      sukarelaDept: number;
      sukarelaWithd: number;
      hariRayaBalance: number;
      hariRayaDept: number;
      hariRayaWithd: number;
    } | null = null;

    const flushActiveMember = () => {
      if (!activeMember || !activeMember.namaNasabah) return;
      const seq = savingsRows.length + 1;
      savingsRows.push({
        rowKey: `${fileId}-sav-xlsx-${seq}-${activeMember.noId}-${activeMember.namaNasabah}`,
        fileId,
        fileName,
        noCenter,
        normCenter,
        namaCenter,
        hariTanggal,
        namaStaf,
        kelompok: activeMember.kelompok || '-',
        noId: activeMember.noId,
        normId: normalizeMemberId(activeMember.noId),
        namaNasabah: activeMember.namaNasabah,
        normName: normalizeName(activeMember.namaNasabah),
        loansDept: activeMember.loansDept,
        wajibDept: activeMember.wajibDept,
        sukarelaBalance: activeMember.sukarelaBalance,
        sukarelaDept: activeMember.sukarelaDept,
        sukarelaWithd: activeMember.sukarelaWithd,
        hariRayaBalance: activeMember.hariRayaBalance,
        hariRayaDept: activeMember.hariRayaDept,
        hariRayaWithd: activeMember.hariRayaWithd,
      });
      activeMember = null;
    };

    const splitLoanValues = (rawVal: string, bySpaceIfMulti: boolean): string[] => {
      if (!rawVal) return [];
      if (rawVal.includes('\n')) {
        return rawVal
          .split('\n')
          .map((s) => s.trim())
          .filter(Boolean);
      }
      if (bySpaceIfMulti) {
        return rawVal
          .split(/\s+/)
          .map((s) => s.trim())
          .filter(Boolean);
      }
      return [rawVal.trim()];
    };

    for (let r = headerMap.leafRowIdx + 1; r < grid.length; r++) {
      const row = grid[r];
      const rawRow = rawLinesGrid[r] || [];
      if (!row || row.every((c) => !c)) continue;

      const joinedUpper = row.filter(Boolean).join(' ').toUpperCase();
      const kelompokMatch = row
        .filter(Boolean)
        .join(' ')
        .match(/KELOMPOK\s*[-–:]?\s*([A-Za-z0-9]+)/i);
      if (kelompokMatch && !/TOTAL\s+KELOMPOK/i.test(joinedUpper)) {
        flushActiveMember();
        currentKelompok = `KELOMPOK - ${kelompokMatch[1]}`;
        continue;
      }

      if (/TOTAL\s+CENTER|GRAND\s+TOTAL/i.test(joinedUpper)) {
        flushActiveMember();
        break;
      }
      if (
        /TOTAL\s+KELOMPOK|SUB\s*TOTAL|^TOTAL\b|^JUMLAH\b/i.test(joinedUpper) ||
        /^(?:NO\.?\s*ID|NASABAH|BALANCE|DEPT|LOANS|SIMPANAN)\b/i.test(joinedUpper)
      ) {
        flushActiveMember();
        continue;
      }

      const rawId = headerMap.idCol >= 0 ? row[headerMap.idCol] || '' : '';
      const rawNasabah = row[headerMap.nasabahCol] || '';
      const rawKeCell = rawRow[headerMap.keCol] || '';
      const rawRealCell = rawRow[headerMap.realCol] || '';
      const rawJenisCell = headerMap.jenisCol >= 0 ? (rawRow[headerMap.jenisCol] || '').toUpperCase() : '';
      const rawBalCell = headerMap.loansBalCol >= 0 ? rawRow[headerMap.loansBalCol] || '' : '';
      const rawDeptCell = rawRow[headerMap.loansDeptCol] || '';

      // Detect stacked multi-loan entries inside a single cell (newline-separated or aligned space-separated)
      const hasNewlineLoans =
        rawKeCell.includes('\n') ||
        rawRealCell.includes('\n') ||
        rawBalCell.includes('\n') ||
        rawDeptCell.includes('\n');
      const keSpaceTokens = rawKeCell.split(/\s+/).filter(Boolean);
      const realSpaceTokens = rawRealCell.split(/\s+/).filter(Boolean);
      const hasAlignedSpaceLoans =
        !hasNewlineLoans &&
        keSpaceTokens.length >= 2 &&
        keSpaceTokens.length === realSpaceTokens.length &&
        keSpaceTokens.every((t) => /^\d{1,3}$/.test(t)) &&
        realSpaceTokens.every((t) => /^\d{1,3}$/.test(t));

      const keParts = splitLoanValues(rawKeCell, hasAlignedSpaceLoans);
      const realParts = splitLoanValues(rawRealCell, hasAlignedSpaceLoans);
      const jenisParts = splitLoanValues(rawJenisCell, hasAlignedSpaceLoans);
      const balParts = splitLoanValues(rawBalCell, hasAlignedSpaceLoans);
      const deptParts = splitLoanValues(rawDeptCell, hasAlignedSpaceLoans);
      const loanSliceCount = Math.max(
        1,
        keParts.length,
        realParts.length,
        hasNewlineLoans || hasAlignedSpaceLoans ? Math.max(balParts.length, deptParts.length) : 1
      );

      interface ExtractedLoanEntry {
        ke: number;
        real: number;
        jenis: string;
        balance: number;
        dept: number;
      }

      const extractedLoans: ExtractedLoanEntry[] = [];
      let rowLoansDeptTotal = 0;

      for (let i = 0; i < loanSliceCount; i++) {
        const keVal = parseStrictInt(keParts[i] ?? '');
        let realVal = parseStrictInt(realParts[i] ?? '');
        const jenisVal = (jenisParts[i] ?? (loanSliceCount === 1 ? jenisParts[0] ?? '' : '')).toUpperCase();
        const balVal = parseAmount(balParts[i] ?? '');
        const deptVal = parseAmount(deptParts[i] ?? '');
        if (keVal !== null && realVal === null && (realParts[i] ?? '').trim() === '-' && (balVal > 0 || deptVal > 0)) {
          realVal = 0;
        }
        rowLoansDeptTotal += Math.max(0, deptVal);

        if (
          keVal !== null &&
          realVal !== null &&
          !(keVal === 0 && realVal === 0 && balVal === 0 && deptVal === 0)
        ) {
          extractedLoans.push({
            ke: keVal,
            real: realVal,
            jenis: jenisVal,
            balance: balVal,
            dept: deptVal,
          });
        }
      }

      const wajibDept =
        headerMap.wajibDeptCol >= 0 ? Math.max(0, parseAmount(row[headerMap.wajibDeptCol] || '')) : 0;
      const sukarelaBalance =
        headerMap.sukarelaBalCol >= 0
          ? Math.max(0, parseAmount(row[headerMap.sukarelaBalCol] || ''))
          : 0;
      const sukarelaDept =
        headerMap.sukarelaDeptCol >= 0
          ? Math.max(0, parseAmount(row[headerMap.sukarelaDeptCol] || ''))
          : 0;
      const sukarelaWithd =
        headerMap.sukarelaWithdCol >= 0
          ? Math.abs(parseAmount(row[headerMap.sukarelaWithdCol] || ''))
          : 0;
      const hariRayaBalance =
        headerMap.hariRayaBalCol >= 0
          ? Math.max(0, parseAmount(row[headerMap.hariRayaBalCol] || ''))
          : 0;
      const hariRayaDept =
        headerMap.hariRayaDeptCol >= 0
          ? Math.max(0, parseAmount(row[headerMap.hariRayaDeptCol] || ''))
          : 0;
      const hariRayaWithd =
        headerMap.hariRayaWithdCol >= 0
          ? Math.abs(parseAmount(row[headerMap.hariRayaWithdCol] || ''))
          : 0;

      let noId = rawId.trim();
      let namaNasabah = rawNasabah.trim();
      if (!noId && namaNasabah) {
        const leading = namaNasabah.match(/^(\d{3,8})\s+([A-Za-z].*)$/);
        if (leading) {
          noId = leading[1];
          namaNasabah = leading[2].trim();
        }
      }
      if (/^(?:TOTAL|JUMLAH|KELOMPOK|SUB\s*TOTAL)$/i.test(namaNasabah)) {
        namaNasabah = '';
      }

      const hasIdentity = Boolean(noId || (namaNasabah && /[A-Za-z]/.test(namaNasabah)));
      if (hasIdentity) {
        flushActiveMember();
        activeMember = {
          noId,
          namaNasabah,
          kelompok: currentKelompok || '-',
          loansDept: rowLoansDeptTotal,
          wajibDept,
          sukarelaBalance,
          sukarelaDept,
          sukarelaWithd,
          hariRayaBalance,
          hariRayaDept,
          hariRayaWithd,
        };
      } else if (activeMember) {
        activeMember.loansDept += rowLoansDeptTotal;
        activeMember.wajibDept += wajibDept;
        activeMember.sukarelaBalance = Math.max(activeMember.sukarelaBalance, sukarelaBalance);
        activeMember.sukarelaDept += sukarelaDept;
        activeMember.sukarelaWithd += sukarelaWithd;
        activeMember.hariRayaBalance = Math.max(activeMember.hariRayaBalance, hariRayaBalance);
        activeMember.hariRayaDept += hariRayaDept;
        activeMember.hariRayaWithd += hariRayaWithd;
      }

      if (extractedLoans.length > 0 && activeMember && activeMember.namaNasabah) {
        for (const loan of extractedLoans) {
          const seq = members.length + 1;
          members.push({
            rowKey: `${fileId}-xlsx-${seq}-${activeMember.noId}-${loan.jenis}-${activeMember.namaNasabah}`,
            fileId,
            fileName,
            noCenter,
            normCenter,
            namaCenter,
            hariTanggal,
            namaStaf,
            kelompok: activeMember.kelompok || '-',
            noId: activeMember.noId,
            normId: normalizeMemberId(activeMember.noId),
            namaNasabah: activeMember.namaNasabah,
            normName: normalizeName(activeMember.namaNasabah),
            jenis: loan.jenis,
            mgKe: loan.ke,
            mgReal: loan.real,
            balance: loan.balance,
            dept: loan.dept,
          });
        }
      }
    }

    flushActiveMember();
  }

  if (!foundAnyHeader) {
    throw new Error(
      'Struktur header REVIEW PENDAPATAN CENTER (LOANS, SIMPANAN WAJIB, SIMPANAN SUKARELA, SIMPANAN HARI RAYA) tidak ditemukan pada file Excel/CSV ini.'
    );
  }

  return {
    kind: 'pendapatan',
    fileId,
    fileName,
    noCenter,
    namaCenter,
    hariTanggal,
    namaStaf,
    members,
    savingsRows,
  };
}
