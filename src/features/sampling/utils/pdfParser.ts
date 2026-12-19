import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type {
  DetilTransaksiRow,
  ParsedDetilTransaksiFile,
  ParsedPendapatanFile,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  ReportKind,
} from '../types/report';
import {
  normalizeCenter,
  normalizeMemberId,
  normalizeName,
  parseAmount,
  parseStrictInt,
} from './formatters';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface PdfToken {
  text: string;
  x: number;
  xEnd: number;
  y: number;
  height: number;
}

interface PdfRow {
  y: number;
  tokens: PdfToken[];
  fullText: string;
}

interface ColumnInterval {
  key: string;
  xStart: number;
  xEnd: number;
  center: number;
}

interface HeaderCol {
  label: string;
  upper: string;
  x: number;
  xEnd: number;
  y: number;
  center: number;
}

interface PendapatanLayout {
  id: ColumnInterval | null;
  nasabah: ColumnInterval;
  ke: ColumnInterval;
  real: ColumnInterval;
  jenis: ColumnInterval | null;
  balance: ColumnInterval;
  dept: ColumnInterval;
  wajibDept: ColumnInterval | null;
  sukarelaBalance: ColumnInterval | null;
  sukarelaDept: ColumnInterval | null;
  sukarelaWithd: ColumnInterval | null;
  hariRayaBalance: ColumnInterval | null;
  hariRayaDept: ColumnInterval | null;
  hariRayaWithd: ColumnInterval | null;
  headerBottomY: number;
}

interface DetilTransaksiLayout {
  center: ColumnInterval | null;
  clientId: ColumnInterval;
  nama: ColumnInterval;
  pencairan: ColumnInterval;
  dnr: ColumnInterval | null;
  cicilan: ColumnInterval;
  pokok: ColumnInterval | null;
  wajib: ColumnInterval | null;
  sukarelaWithd: ColumnInterval | null;
  sukarelaIsNetColumn: boolean;
  headerBottomY: number;
}

export class IrrelevantPdfError extends Error {
  constructor(
    message = 'File bukan laporan Review Pendapatan Center maupun Detil Transaksi Center.'
  ) {
    super(message);
    this.name = 'IrrelevantPdfError';
  }
}

function splitSpacedItem(
  str: string,
  x: number,
  width: number,
  y: number,
  height: number
): PdfToken[] {
  const normalized = str.replace(/\u00a0/g, ' ');
  if (!/\S/.test(normalized)) return [];

  // Split single-space combined Client ID + Nama tokens (e.g. "AGT/332/002/003-001480 YESTI MAWAR WATI")
  const clientNameSingleSpace = normalized
    .trim()
    .match(/^((?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*-\s*\d{4,8})\s+([A-Za-z].*)$/i);
  if (clientNameSingleSpace && !/\S\s{2,}\S/.test(normalized)) {
    const trimmed = normalized.trim();
    const totalLen = Math.max(normalized.length, 1);
    const leadingSpaces = normalized.length - normalized.trimStart().length;
    const estWidth = Math.max(width || 0, trimmed.length * 3.2);
    const startX = x + (leadingSpaces / totalLen) * estWidth;
    const idLen = clientNameSingleSpace[1].length;
    const nameOffset = trimmed.indexOf(clientNameSingleSpace[2], idLen);
    const idWidth = (idLen / Math.max(trimmed.length, 1)) * estWidth;
    const nameStartX = startX + (nameOffset / Math.max(trimmed.length, 1)) * estWidth;
    const nameWidth =
      (clientNameSingleSpace[2].length / Math.max(trimmed.length, 1)) * estWidth;

    return [
      {
        text: clientNameSingleSpace[1].trim(),
        x: startX,
        xEnd: startX + Math.max(idWidth, 2),
        y,
        height,
      },
      {
        text: clientNameSingleSpace[2].trim(),
        x: nameStartX,
        xEnd: nameStartX + Math.max(nameWidth, 2),
        y,
        height,
      },
    ];
  }

  if (!/\S\s{2,}\S/.test(normalized)) {
    const trimmed = normalized.trim();
    const totalLen = Math.max(normalized.length, 1);
    const leadingSpaces = normalized.length - normalized.trimStart().length;
    const estWidth = Math.max(width || 0, trimmed.length * 3.2);
    const startX = x + (leadingSpaces / totalLen) * estWidth;
    const tokWidth = (trimmed.length / totalLen) * estWidth;
    return [
      {
        text: trimmed,
        x: startX,
        xEnd: startX + Math.max(tokWidth, 2),
        y,
        height,
      },
    ];
  }

  const tokens: PdfToken[] = [];
  const totalLen = Math.max(normalized.length, 1);
  const fullWidth = Math.max(width || 0, normalized.length * 3.2);
  const regex = /\S+(?: \S+)*/g;
  let match: RegExpExecArray | null;

  while ((match = regex.exec(normalized)) !== null) {
    const chunk = match[0];
    const startRatio = match.index / totalLen;
    const endRatio = (match.index + chunk.length) / totalLen;
    const tokX = x + startRatio * fullWidth;
    const tokXEnd = x + endRatio * fullWidth;
    tokens.push({
      text: chunk,
      x: tokX,
      xEnd: Math.max(tokXEnd, tokX + 2),
      y,
      height,
    });
  }

  return tokens;
}

function mergeKerningTokens(tokens: PdfToken[], maxGap = 1.2): PdfToken[] {
  if (tokens.length === 0) return [];
  const merged: PdfToken[] = [{ ...tokens[0] }];
  const clientIdEndPattern = /(?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*-\s*\d{4,8}$/i;
  const completeNumPattern = /^[-(]?[\d.,]+\)?-?$/;

  for (let i = 1; i < tokens.length; i++) {
    const prev = merged[merged.length - 1];
    const curr = tokens[i];
    const gap = curr.x - prev.xEnd;

    // Never fuse a Client ID token with an alphabetic Name token, or two adjacent numeric/dash columns
    const prevIsClientId = clientIdEndPattern.test(prev.text) || /^\d{2,5}-\d{4,8}$/.test(prev.text);
    const currStartsAlpha = /^[A-Za-z]/.test(curr.text);
    if (prevIsClientId && currStartsAlpha && gap > 0.2) {
      merged.push({ ...curr });
      continue;
    }

    const prevIsCompleteNum = completeNumPattern.test(prev.text) || prev.text === '-';
    const currIsNumOrDash = /^[-(]?\d|^-$/.test(curr.text);
    if (
      prevIsCompleteNum &&
      currIsNumOrDash &&
      gap > 0.45 &&
      !(prev.text === '-' && /^\d/.test(curr.text) && gap <= 0.8)
    ) {
      merged.push({ ...curr });
      continue;
    }

    if (gap <= maxGap) {
      prev.text = gap <= 0.7 ? `${prev.text}${curr.text}` : `${prev.text} ${curr.text}`;
      prev.xEnd = Math.max(prev.xEnd, curr.xEnd);
      prev.height = Math.max(prev.height, curr.height);
    } else {
      merged.push({ ...curr });
    }
  }
  return merged;
}

function groupItemsIntoRows(
  rawItems: Array<{ str: string; transform: number[]; width: number; height: number }>
): PdfRow[] {
  const tokens: PdfToken[] = [];

  for (const item of rawItems) {
    const x = item.transform[4];
    const y = item.transform[5];
    const width = item.width || 0;
    const height = Math.abs(item.height || item.transform[3] || 9);
    const split = splitSpacedItem(item.str, x, width, y, height);
    tokens.push(...split);
  }

  tokens.sort((a, b) => {
    if (Math.abs(b.y - a.y) > 1.8) return b.y - a.y;
    return a.x - b.x;
  });

  // Strict fixed-anchor Y clustering (no moving-average centroid drift)
  const clusters: Array<{ anchorY: number; minY: number; maxY: number; tokens: PdfToken[] }> = [];
  for (const token of tokens) {
    const last = clusters[clusters.length - 1];
    const tolerance = Math.min(2.6, Math.max(1.8, token.height * 0.28));
    if (
      last &&
      Math.abs(last.anchorY - token.y) <= tolerance &&
      Math.max(last.maxY, token.y) - Math.min(last.minY, token.y) <= 2.9
    ) {
      last.tokens.push(token);
      last.minY = Math.min(last.minY, token.y);
      last.maxY = Math.max(last.maxY, token.y);
    } else {
      clusters.push({
        anchorY: token.y,
        minY: token.y,
        maxY: token.y,
        tokens: [token],
      });
    }
  }

  return clusters.map((cluster) => {
    const sortedTokens = mergeKerningTokens(
      cluster.tokens.slice().sort((a, b) => a.x - b.x),
      1.1
    );
    const fullText = sortedTokens.map((t) => t.text).join(' ').replace(/\s+/g, ' ').trim();
    return {
      y: cluster.anchorY,
      tokens: sortedTokens,
      fullText,
    };
  });
}

/**
 * Extract No Center fallback from filenames like:
 * - pendapatan_332_011397_2026_065_2026-12-14.pdf -> 065
 * - detil_332_011397_2023_002_2026-12-14.pdf -> 002 (never 2023 or 2026 or 332)
 */
function extractCenterFromFileName(fileName: string): string {
  const base = fileName.replace(/\.pdf$/i, '');

  // Split by underscore ONLY so hyphenated date "2026-12-14" stays intact as a single trailing token
  const parts = base.split('_').filter(Boolean);
  if (parts.length >= 3 && /^(?:pendapatan|detil|detail)/i.test(parts[0])) {
    const lastPart = parts[parts.length - 1];
    const secondLast = parts[parts.length - 2];

    if (
      /\d{4}[-]\d{2}[-]\d{2}|\d{8}|\d{2}[-]\d{2}[-]\d{4}/.test(lastPart) &&
      /^\d{1,5}$/.test(secondLast) &&
      !/^(?:19|20)\d{2}$/.test(secondLast)
    ) {
      return secondLast;
    }

    // Also look for <tahun>_<noCenter>_<tanggal>
    for (let i = 1; i < parts.length - 1; i++) {
      if (/^(?:19|20)\d{2}$/.test(parts[i]) && /^\d{1,5}$/.test(parts[i + 1])) {
        if (!/^(?:19|20)\d{2}$/.test(parts[i + 1])) {
          return parts[i + 1];
        }
      }
    }
  }

  const explicitCtr = base.match(/(?:center|ctr)[_\-\s]*(\d{1,5})/i);
  if (explicitCtr) return explicitCtr[1];

  return '-';
}

function extractHeaderMetadata(
  allPagesRows: PdfRow[][],
  fileName: string
): {
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
} {
  let noCenter = '';
  let namaCenter = '';
  let hariTanggal = '';
  let namaStaf = '';

  const firstPageRows = allPagesRows[0] || [];
  const headerRows = firstPageRows.slice(0, Math.min(firstPageRows.length, 50));

  // Include footer rows from page 1 and last page (Detil Transaksi often puts center/officer in header or footer)
  const footerRows: PdfRow[] = [];
  if (firstPageRows.length > 0) {
    footerRows.push(...firstPageRows.slice(Math.max(0, firstPageRows.length - 15)));
  }
  if (allPagesRows.length > 1) {
    const lastPage = allPagesRows[allPagesRows.length - 1];
    footerRows.push(...lastPage.slice(Math.max(0, lastPage.length - 15)));
  }

  const headerAndFooterRows = [...headerRows, ...footerRows];

  // Pass 1: Explicit labeled fields ("Center :", "Hari/Tanggal :", "Loan Officer :")
  for (const row of headerAndFooterRows) {
    const line = row.fullText;

    if (!noCenter) {
      const explicitCenter = line.match(
        /\b(?:No\.?\s*)?Center\s*:\s*(\d{1,5})(?:\s*[-–]\s*([A-Za-z0-9\s.'\/()]+?))?(?=\s+(?:Hari|Tanggal|Loan\s*Officer|Cabang|Branch|Jam|Waktu|Hal|Page)\s*:|$)/i
      );
      if (explicitCenter && explicitCenter[1]) {
        noCenter = explicitCenter[1].trim();
        if (explicitCenter[2]) {
          namaCenter = explicitCenter[2].replace(/^[-–\s]+|[-–\s]+$/g, '').trim();
        }
      }
    }

    if (!hariTanggal) {
      const dateMatch = line.match(
        /Hari\s*\/?\s*Tanggal\s*:\s*(.+?)(?=\s+(?:Loan\s*Officer|Jam|Waktu|Center|Hal|Page|Cabang|Branch)\s*:|$)/i
      );
      if (dateMatch && dateMatch[1]) {
        hariTanggal = dateMatch[1].replace(/\s+/g, ' ').trim();
      } else {
        const altDateMatch = line.match(
          /\bTanggal\s*:\s*(.+?)(?=\s+(?:Loan\s*Officer|Jam|Waktu|Center|Hal|Page|Cabang|Branch)\s*:|$)/i
        );
        if (altDateMatch && altDateMatch[1]) {
          hariTanggal = altDateMatch[1].replace(/\s+/g, ' ').trim();
        }
      }
    }

    if (!namaStaf) {
      const loMatch = line.match(
        /Loan\s*Officer\s*:\s*(.+?)(?=\s+(?:Hari\s*\/?\s*Tanggal|Tanggal|Jam|Waktu|Center|Hal|Page|Cabang|Branch)\s*:|$)/i
      );
      if (loMatch && loMatch[1]) {
        const rawLo = loMatch[1].trim();
        const withoutCode = rawLo.replace(
          /^(?:\S*\d\S*(?:\s*\/\s*\S*\d\S*)?)(?:\s*[-–:]\s*|\s+)/,
          ''
        );
        const cleaned = withoutCode
          .replace(/^[-–:\s]+|[-–:\s]+$/g, '')
          .replace(/\s+/g, ' ')
          .trim();
        namaStaf = cleaned || rawLo.replace(/^[-–:\s]+|[-–:\s]+$/g, '').trim();
      }
    }
  }

  // Pass 2A: Compound header/footer lines used in DETIL TRANSAKSI CENTER
  // Priority: match officer-bearing lines BEFORE generic "NNN - TEXT" lines so "332 - BATULICIN" never shadows "147 - 014169/2026 - Dahlia - BATULICIN"
  if (!noCenter) {
    for (const row of headerAndFooterRows) {
      const line = row.fullText;
      if (/^KELOMPOK\s*[-–:]/i.test(line)) continue;
      if (/[A-Z]{2,5}\/\d+\/\d+\/\d+\s*-\s*\d+/i.test(line)) continue;

      // Pattern A: "<cabang 332> - <officerID 014169/2026> - <center 147>"
      const branchOfficerCenter = line.match(
        /\b\d{2,4}\s*[-–]\s*\d{4,8}\s*\/\s*\d{4}\s*[-–]\s*(\d{1,5})\b/
      );
      if (branchOfficerCenter && branchOfficerCenter[1]) {
        noCenter = branchOfficerCenter[1].trim();
        break;
      }

      // Pattern B: "<center 147> - <officerID 014169/2026> - <nama staf> - <cabang>"
      const centerOfficerBranch = line.match(
        /\b(\d{1,5})\s*[-–]\s*\d{4,8}\s*\/\s*\d{4}\b(?:\s*[-–]\s*([A-Za-z][A-Za-z\s.']+?))?(?=\s*[-–]\s*[A-Z]+|$)/
      );
      if (centerOfficerBranch && centerOfficerBranch[1]) {
        noCenter = centerOfficerBranch[1].trim();
        if (!namaStaf && centerOfficerBranch[2]) {
          namaStaf = centerOfficerBranch[2].replace(/^[-–:\s]+|[-–:\s]+$/g, '').trim();
        }
        break;
      }
    }
  }

  // Pass 2B: Standalone "147 - DATAR LAGA JAYA" (ignoring Cabang/Koperasi/Title lines)
  const fileParts = fileName.replace(/\.pdf$/i, '').split('_').filter(Boolean);
  const fileBranchCode =
    fileParts.length >= 4 && /^(?:pendapatan|detil|detail)/i.test(fileParts[0]) && /^\d{2,4}$/.test(fileParts[1])
      ? fileParts[1].replace(/^0+(?=\d)/, '')
      : '';

  if (!noCenter) {
    for (const row of headerAndFooterRows) {
      const line = row.fullText;
      if (/^KELOMPOK\s*[-–:]/i.test(line)) continue;
      if (/[A-Z]{2,5}\/\d+\/\d+\/\d+\s*-\s*\d+/i.test(line)) continue;
      if (
        /\b(Cabang|Branch|Loan\s*Officer|Hari\s*\/?\s*Tanggal|Tanggal|REVIEW\s+PENDAPATAN|DETIL\s+TRANSAKSI|DETAIL\s+TRANSAKSI|KOPERASI|KOMIDA|MITRA\s+DHUAFA)\b/i.test(
          line
        )
      ) {
        continue;
      }
      const standaloneCenter = line.match(/\b(\d{1,5})\s*[-–]\s*([A-Z][A-Z0-9\s.'\/()]{1,40})\b/);
      if (standaloneCenter && standaloneCenter[1]) {
        const candidateCenter = standaloneCenter[1].trim();
        const candidateNorm = candidateCenter.replace(/^0+(?=\d)/, '');
        const candidateName = standaloneCenter[2].trim();
        if (
          !/^\d{1,4}$/.test(candidateName) &&
          !/^CABANG\b/i.test(candidateName) &&
          (!fileBranchCode || candidateNorm !== fileBranchCode)
        ) {
          noCenter = candidateCenter;
          namaCenter = candidateName;
          break;
        }
      }
    }
  }

  // Pass 3: Filename fallback (ignoring years like 2023/2026)
  if (!noCenter || noCenter === '-') {
    noCenter = extractCenterFromFileName(fileName);
  }

  if (!hariTanggal) hariTanggal = 'Tidak Terdeteksi';
  if (!namaStaf) namaStaf = 'Tidak Terdeteksi';

  return { noCenter, namaCenter, hariTanggal, namaStaf };
}

function findDataGutterBoundary(
  leftCol: HeaderCol,
  rightCol: HeaderCol,
  dataRows: PdfRow[],
  textColPattern = /NASABAH|NAMA|CLIENT/,
  prevCol?: HeaderCol,
  nextCol?: HeaderCol
): number {
  const headerMid = (leftCol.xEnd + rightCol.x) / 2;
  const isTextLeftCol = textColPattern.test(leftCol.upper);

  const minAllowedCenter = isTextLeftCol
    ? Math.min(leftCol.x - 4, headerMid - 20)
    : prevCol
      ? Math.max(prevCol.xEnd + 1.5, (prevCol.xEnd + leftCol.x) / 2)
      : Math.min(leftCol.x - 6, headerMid - 20);
  const maxAllowedCenter = nextCol
    ? Math.max(rightCol.xEnd + 2, nextCol.x - 2)
    : Math.max(rightCol.xEnd + 20, headerMid + 20);

  const intervals: Array<{ start: number; end: number }> = [];
  for (const row of dataRows) {
    const upper = row.fullText.toUpperCase();
    if (
      /^(KELOMPOK|TOTAL|SUB\s*TOTAL|JUMLAH|GRAND\s+TOTAL)/.test(upper) ||
      /TOTAL\s+CENTER/.test(upper)
    ) {
      continue;
    }
    for (const tok of row.tokens) {
      const tokCenter = (tok.x + tok.xEnd) / 2;
      if (isTextLeftCol) {
        if (tok.xEnd >= minAllowedCenter && tok.x <= maxAllowedCenter) {
          intervals.push({ start: tok.x, end: tok.xEnd });
        }
      } else if (tokCenter >= minAllowedCenter && tokCenter <= maxAllowedCenter) {
        intervals.push({ start: tok.x, end: tok.xEnd });
      }
    }
  }

  if (intervals.length === 0) return headerMid;

  intervals.sort((a, b) => a.start - b.start);

  const mergeGap = isTextLeftCol ? 3.5 : 0.8;
  const minGutterWidth = isTextLeftCol ? 3.5 : 1.5;

  const occupied: Array<{ start: number; end: number }> = [];
  for (const iv of intervals) {
    const prev = occupied[occupied.length - 1];
    if (prev && iv.start <= prev.end + mergeGap) {
      prev.end = Math.max(prev.end, iv.end);
    } else {
      occupied.push({ ...iv });
    }
  }

  if (occupied.length < 2) {
    const only = occupied[0];
    if (only) {
      if (isTextLeftCol) {
        const onlyCenter = (only.start + only.end) / 2;
        const closerToRight =
          Math.abs(onlyCenter - rightCol.center) < Math.abs(onlyCenter - leftCol.center);
        if (closerToRight && only.start > leftCol.x) {
          return Math.max(leftCol.x - 4, Math.min(only.start - 1.5, rightCol.x - 1));
        }
        if (!closerToRight && only.end < rightCol.xEnd) {
          return Math.min(rightCol.xEnd + 4, Math.max(only.end + 1.5, leftCol.xEnd + 1));
        }
      } else {
        // Numeric columns are right-aligned; compare right edges to avoid slicing sparse DEPT values
        const distEndToRight = Math.abs(only.end - rightCol.xEnd);
        const distEndToLeft = Math.abs(only.end - leftCol.xEnd);
        const belongsToRight =
          only.start >= rightCol.x - 2 ||
          (distEndToRight < distEndToLeft && only.start > leftCol.xEnd);
        const belongsToLeft =
          !belongsToRight &&
          (only.end <= rightCol.x + 2 || distEndToLeft <= distEndToRight);

        if (belongsToRight && only.start > leftCol.x) {
          return Math.max(leftCol.xEnd + 1, Math.min(only.start - 1.5, rightCol.x - 1));
        }
        if (belongsToLeft && only.end < rightCol.xEnd) {
          return Math.min(rightCol.xEnd - 1, Math.max(only.end + 2, leftCol.xEnd + 1));
        }
      }
    }
    return headerMid;
  }

  let bestGapMid = headerMid;
  let bestScore = -Infinity;

  for (let i = 0; i < occupied.length - 1; i++) {
    const gapStart = occupied[i].end;
    const gapEnd = occupied[i + 1].start;
    const gapWidth = gapEnd - gapStart;
    if (gapWidth < minGutterWidth) continue;

    const gapMid =
      !isTextLeftCol && gapWidth > 10
        ? gapStart + Math.max(2, Math.min(gapWidth * 0.3, 8))
        : (gapStart + gapEnd) / 2;
    if (gapMid <= leftCol.x - 8 || gapMid >= rightCol.xEnd + 8) continue;

    const distPenalty = Math.abs(gapMid - headerMid) * 0.35;
    const score = gapWidth - distPenalty;
    if (score > bestScore) {
      bestScore = score;
      bestGapMid = gapMid;
    }
  }

  return bestGapMid;
}

const CONCAT_HEADER_PATTERNS: Array<{ re: RegExp; parts: string[] }> = [
  { re: /^BALANCEDEPT$/, parts: ['BALANCE', 'DEPT'] },
  { re: /^BALDEPT$/, parts: ['BAL', 'DEPT'] },
  { re: /^DEPTWITHD\.?$/, parts: ['DEPT', 'WITHD'] },
  { re: /^DEPTWITHDR\.?$/, parts: ['DEPT', 'WITHDR'] },
  { re: /^DEPTWD$/, parts: ['DEPT', 'WD'] },
  { re: /^BALANCEDEPTWITHD\.?$/, parts: ['BALANCE', 'DEPT', 'WITHD'] },
  { re: /^WITHD\.?BALANCE$/, parts: ['WITHD', 'BALANCE'] },
  { re: /^WITHD\.?BAL$/, parts: ['WITHD', 'BAL'] },
  { re: /^WITHDR\.?BALANCE$/, parts: ['WITHDR', 'BALANCE'] },
  { re: /^WDBALANCE$/, parts: ['WD', 'BALANCE'] },
  { re: /^WDBAL$/, parts: ['WD', 'BAL'] },
  { re: /^DEPTBALANCE$/, parts: ['DEPT', 'BALANCE'] },
  { re: /^DEPTBAL$/, parts: ['DEPT', 'BAL'] },
  { re: /^WITHD\.?DEPT$/, parts: ['WITHD', 'DEPT'] },
  { re: /^WDDEPT$/, parts: ['WD', 'DEPT'] },
  { re: /^BALANCEWITHD\.?$/, parts: ['BALANCE', 'WITHD'] },
  { re: /^BALWITHD\.?$/, parts: ['BAL', 'WITHD'] },
  { re: /^SIMPANANWAJIB$/, parts: ['SIMPANAN', 'WAJIB'] },
  { re: /^SIMPANANSUKARELA$/, parts: ['SIMPANAN', 'SUKARELA'] },
  { re: /^SIMPANANPENSIUN$/, parts: ['SIMPANAN', 'PENSIUN'] },
  { re: /^SIMPANANHARIRAYA$/, parts: ['SIMPANAN', 'HARI', 'RAYA'] },
  { re: /^SIMPANANHARI$/, parts: ['SIMPANAN', 'HARI'] },
  { re: /^SIMPANANHR$/, parts: ['SIMPANAN', 'HR'] },
  { re: /^SIMPANANQURBAN$/, parts: ['SIMPANAN', 'QURBAN'] },
  { re: /^SIMPANANPENDIDIKAN$/, parts: ['SIMPANAN', 'PENDIDIKAN'] },
  { re: /^HARIRAYA$/, parts: ['HARI', 'RAYA'] },
  { re: /^SIMP\.?WAJIB$/, parts: ['SIMP.', 'WAJIB'] },
  { re: /^SIMP\.?SUKARELA$/, parts: ['SIMP.', 'SUKARELA'] },
  { re: /^SIMP\.?PENSIUN$/, parts: ['SIMP.', 'PENSIUN'] },
  { re: /^SIMP\.?HARIRAYA$/, parts: ['SIMP.', 'HARI', 'RAYA'] },
  { re: /^SIMP\.?HARI$/, parts: ['SIMP.', 'HARI'] },
  { re: /^SIMP\.?H\.?RAYA$/, parts: ['SIMP.', 'HARI', 'RAYA'] },
  { re: /^SIMP\.?HR$/, parts: ['SIMP.', 'HR'] },
  { re: /^S\.WAJIB$/, parts: ['S.', 'WAJIB'] },
  { re: /^S\.SUKARELA$/, parts: ['S.', 'SUKARELA'] },
  { re: /^S\.PENSIUN$/, parts: ['S.', 'PENSIUN'] },
  { re: /^S\.HARIRAYA$/, parts: ['S.', 'HARI', 'RAYA'] },
  { re: /^S\.HARI$/, parts: ['S.', 'HARI'] },
  { re: /^S\.H\.?RAYA$/, parts: ['S.', 'HARI', 'RAYA'] },
  { re: /^S\.HR$/, parts: ['S.', 'HR'] },
  { re: /^H\.RAYA$/, parts: ['H.', 'RAYA'] },
  { re: /^WAJIBSIMPANAN$/, parts: ['WAJIB', 'SIMPANAN'] },
  { re: /^SUKARELASIMPANAN$/, parts: ['SUKARELA', 'SIMPANAN'] },
  { re: /^PENSIUNSIMPANAN$/, parts: ['PENSIUN', 'SIMPANAN'] },
  { re: /^RAYASIMPANAN$/, parts: ['RAYA', 'SIMPANAN'] },
  { re: /^HARIRAYASIMPANAN$/, parts: ['HARI', 'RAYA', 'SIMPANAN'] },
  { re: /^MARGINWAJIB$/, parts: ['MARGIN', 'WAJIB'] },
  { re: /^JASAWAJIB$/, parts: ['JASA', 'WAJIB'] },
  { re: /^POKOKWAJIB$/, parts: ['POKOK', 'WAJIB'] },
  { re: /^WAJIBSUKARELA$/, parts: ['WAJIB', 'SUKARELA'] },
  { re: /^POKOKMARGIN$/, parts: ['POKOK', 'MARGIN'] },
];

const GREEDY_SUBHEADER_RE =
  /^(?:BALANCE|BAL|SALDO|DEPT|DEBET|DEBIT|WITHDRAWAL|WITHDRAW|WITHDR|WITHD|WD)+$/;
const GREEDY_SUBHEADER_PART_RE =
  /(BALANCE|BAL|SALDO|DEPT|DEBET|DEBIT|WITHDRAWAL|WITHDRAW|WITHDR|WITHD|WD)/g;

function splitConcatenatedHeaderCol(col: HeaderCol): HeaderCol[] {
  const matched = CONCAT_HEADER_PATTERNS.find((p) => p.re.test(col.upper));
  let parts: string[] | null = matched ? matched.parts : null;

  if (!parts) {
    const compact = col.upper.replace(/[.]/g, '');
    if (GREEDY_SUBHEADER_RE.test(compact)) {
      const found = compact.match(GREEDY_SUBHEADER_PART_RE);
      if (found && found.length >= 2) {
        parts = found;
      }
    }
  }

  if (!parts) return [col];

  const totalChars = parts.reduce((sum, p) => sum + p.length, 0);
  const totalWidth = Math.max(col.xEnd - col.x, totalChars * 3);
  const out: HeaderCol[] = [];
  let charCursor = 0;

  for (const part of parts) {
    const px = col.x + (charCursor / totalChars) * totalWidth;
    const pxEnd = col.x + ((charCursor + part.length) / totalChars) * totalWidth;
    out.push({
      label: part,
      upper: part,
      x: px,
      xEnd: Math.max(pxEnd, px + 2),
      y: col.y,
      center: (px + Math.max(pxEnd, px + 2)) / 2,
    });
    charCursor += part.length;
  }

  return out;
}

function splitBandTokensToWordCols(bandRows: PdfRow[], mergeGap = 1.6): HeaderCol[] {
  const bandTokens: PdfToken[] = [];
  for (const r of bandRows) {
    const merged = mergeKerningTokens(r.tokens, mergeGap);
    bandTokens.push(...merged);
  }

  const wordTokens: HeaderCol[] = [];
  for (const t of bandTokens) {
    const parts = t.text.split(/\s+/).filter(Boolean);
    if (parts.length <= 1) {
      const baseCol: HeaderCol = {
        label: t.text,
        upper: t.text.toUpperCase(),
        x: t.x,
        xEnd: t.xEnd,
        y: t.y,
        center: (t.x + t.xEnd) / 2,
      };
      wordTokens.push(...splitConcatenatedHeaderCol(baseCol));
    } else {
      const totalChars = Math.max(t.text.length, 1);
      const totalWidth = Math.max(t.xEnd - t.x, totalChars * 3.2);
      let cursor = 0;
      for (const part of parts) {
        const idx = t.text.indexOf(part, cursor);
        const px = t.x + (idx / totalChars) * totalWidth;
        const pxEnd = t.x + ((idx + part.length) / totalChars) * totalWidth;
        const partCol: HeaderCol = {
          label: part,
          upper: part.toUpperCase(),
          x: px,
          xEnd: Math.max(pxEnd, px + 2),
          y: t.y,
          center: (px + Math.max(pxEnd, px + 2)) / 2,
        };
        wordTokens.push(...splitConcatenatedHeaderCol(partCol));
        cursor = idx + part.length;
      }
    }
  }
  return wordTokens;
}

function deduplicateStackedHeaders(rawLeafCols: HeaderCol[]): HeaderCol[] {
  const leafCols: HeaderCol[] = [];
  for (const col of rawLeafCols) {
    const stackedMatch = leafCols.find((existing) => {
      if (Math.abs(existing.y - col.y) <= 4) return false;
      const horizOverlap = Math.min(existing.xEnd, col.xEnd) - Math.max(existing.x, col.x);
      return horizOverlap >= -3 && Math.abs(existing.center - col.center) < 12;
    });
    if (stackedMatch) {
      stackedMatch.x = Math.min(stackedMatch.x, col.x);
      stackedMatch.xEnd = Math.max(stackedMatch.xEnd, col.xEnd);
      stackedMatch.y = Math.min(stackedMatch.y, col.y);
      stackedMatch.center = (stackedMatch.x + stackedMatch.xEnd) / 2;
      if (!stackedMatch.upper.includes(col.upper)) {
        stackedMatch.upper = `${stackedMatch.upper} ${col.upper}`;
        stackedMatch.label = `${stackedMatch.label} ${col.label}`;
      }
    } else {
      leafCols.push({ ...col });
    }
  }
  leafCols.sort((a, b) => a.x - b.x);
  return leafCols;
}

function getTextInColumn(tokens: PdfToken[], col: ColumnInterval, align: 'left' | 'right'): string {
  const matched = tokens.filter((t) => {
    const center = (t.x + t.xEnd) / 2;
    if (align === 'left') {
      return (
        (t.x >= col.xStart - 2 && t.x < col.xEnd) ||
        (center >= col.xStart && center < col.xEnd)
      );
    }
    return center >= col.xStart && center < col.xEnd;
  });

  if (matched.length === 0) return '';
  return matched
    .sort((a, b) => a.x - b.x)
    .map((t) => t.text)
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Extract numeric value from a right-aligned numeric column, tolerating wide
 * or signed numbers (e.g., "-156.000", "372.000", "257.200", "10.000", "5.000")
 * whose right edge aligns cleanly inside the column even if a leading minus
 * sign or left digits slightly cross col.xStart.
 */
function getNumericTextInColumn(tokens: PdfToken[], col: ColumnInterval): string {
  const isMinusToken = (t: PdfToken) => /^[-−–\u2012\u2013\u2014\u2015\u2212]$/.test(t.text.trim());
  const attachLeadingMinus = (anchorToken: PdfToken, rawText: string): string => {
    const trimmed = rawText.trim();
    if (!trimmed || /^[-+−–\u2012-\u2015\u2212(]/.test(trimmed)) return trimmed;
    const leadingMinus = tokens.find(
      (t) =>
        t !== anchorToken &&
        isMinusToken(t) &&
        anchorToken.x - t.xEnd >= -1.5 &&
        anchorToken.x - t.xEnd <= 7
    );
    return leadingMinus ? `-${trimmed}` : trimmed;
  };

  const directTokens = tokens
    .filter((t) => {
      const center = (t.x + t.xEnd) / 2;
      return center >= col.xStart && center < col.xEnd;
    })
    .sort((a, b) => a.x - b.x);

  if (directTokens.length > 0) {
    // Group tightly kerning numeric fragments, but never concatenate two distinct column values
    const groups: PdfToken[][] = [];
    for (const tok of directTokens) {
      const prevGroup = groups[groups.length - 1];
      const prevTok = prevGroup ? prevGroup[prevGroup.length - 1] : null;
      if (prevTok && tok.x - prevTok.xEnd <= 3.5) {
        prevGroup.push(tok);
      } else {
        groups.push([tok]);
      }
    }

    const numericGroups = groups
      .map((grp) => {
        const text = grp
          .map((t) => t.text)
          .join('')
          .replace(/\s+/g, '')
          .trim();
        const xStart = grp[0].x;
        const xEnd = grp[grp.length - 1].xEnd;
        const center = (xStart + xEnd) / 2;
        return { grp, text, center, xEnd };
      })
      .filter((g) => g.text && !/^[-−–\u2012-\u2015\u2212]+$/.test(g.text));

    if (numericGroups.length === 1) {
      return attachLeadingMinus(numericGroups[0].grp[0], numericGroups[0].text);
    }
    if (numericGroups.length > 1) {
      numericGroups.sort(
        (a, b) => Math.abs(a.center - col.center) - Math.abs(b.center - col.center)
      );
      return attachLeadingMinus(numericGroups[0].grp[0], numericGroups[0].text);
    }
  }

  const colWidth = Math.max(col.xEnd - col.xStart, 8);
  const minRightEdge = col.xStart + Math.min(8, colWidth * 0.35);
  const candidates = tokens.filter((t) => {
    if (!/^[-+−–\u2012-\u2015\u2212]?\(?[\d.,]+\)?[-−–]?$/.test(t.text.trim())) return false;
    return (
      t.xEnd >= minRightEdge &&
      t.xEnd <= col.xEnd + 2.5 &&
      t.x >= col.xStart - 30
    );
  });

  if (candidates.length === 0) return '';
  candidates.sort((a, b) => Math.abs(a.xEnd - col.xEnd) - Math.abs(b.xEnd - col.xEnd));
  const best = candidates[0];
  return attachLeadingMinus(best, best.text);
}

/* ============================================================================
 * PART 1: REVIEW PENDAPATAN CENTER PARSER (Dual-Mode + Multi-Pinjaman)
 * ============================================================================ */

function classifySavingsSubRole(rawUpper: string): 'bal' | 'dept' | 'withd' | null {
  const compact = rawUpper.replace(/[\s./-]+/g, '');
  if (!compact) return null;

  if (/^(?:BAL|BALANCE|SALDO|SLD)$/.test(compact)) {
    return 'bal';
  }
  if (/^(?:DEPT|DEBIT|DEBET|DEP|DEPO|DEPOSIT|DEPTPOKOK|SETOR|MASUK)$/.test(compact)) {
    return 'dept';
  }
  if (
    /^(?:WITHD|WITHDR|WITH|WITHDRAW|WITHDRAWAL|WDRW|WTH|WD|TARIK|PENARIKAN|AMBIL|KELUAR|OUT|KREDIT)$/.test(
      compact
    )
  ) {
    return 'withd';
  }

  // Fallback when a stacked token survived above/below the leaf label
  const words = rawUpper.split(/\s+/).filter(Boolean);
  for (const w of words) {
    const cw = w.replace(/[./-]+/g, '');
    if (/^(?:WITHD|WITHDR|WITHDRAW|WITHDRAWAL|WDRW|WD|TARIK|PENARIKAN|AMBIL)$/.test(cw)) {
      return 'withd';
    }
  }
  for (const w of words) {
    const cw = w.replace(/[./-]+/g, '');
    if (/^(?:DEPT|DEBIT|DEBET|DEPO|DEPOSIT|SETOR)$/.test(cw)) {
      return 'dept';
    }
  }
  for (const w of words) {
    const cw = w.replace(/[./-]+/g, '');
    if (/^(?:BAL|BALANCE|SALDO)$/.test(cw)) {
      return 'bal';
    }
  }

  return null;
}

function detectPendapatanLayout(rows: PdfRow[]): PendapatanLayout | null {
  let bestAnchorIdx = -1;
  let bestAnchorScore = 0;

  for (let i = 0; i < rows.length; i++) {
    const rowY = rows[i].y;
    const ownUpper = rows[i].fullText.toUpperCase();
    if (/^\s*(?:\d{1,3}\s+)?\d{5,8}\s+[A-Z]/.test(ownUpper)) {
      continue;
    }
    if (
      /(?:CABANG|CENTER|HARI\s*\/?\s*TANGGAL|LOAN\s*OFFICER|HALAMAN|PAGE)\s*:/i.test(ownUpper) ||
      /REVIEW\s+PENDAPATAN|KOPERASI\s+MITRA\s+DHUAFA/i.test(ownUpper)
    ) {
      continue;
    }

    const nearbyText = rows
      .filter((r) => Math.abs(r.y - rowY) <= 55)
      .map((r) => r.fullText.toUpperCase())
      .join(' ');

    let score = 0;
    if (/\bNASABAH\b/.test(nearbyText)) score += 2;
    if (/\bKE\b/.test(nearbyText)) score += 2;
    if (/\bREAL\b/.test(nearbyText)) score += 2;
    if (/\bLOANS?\b/.test(nearbyText)) score += 2;
    if (/\bBAL(ANCE)?\b/.test(nearbyText)) score += 2;
    if (/\bDEPT\b/.test(nearbyText)) score += 2;
    if (/\bAMOUNT\b/.test(nearbyText)) score += 1;
    if (/\bJENIS\b/.test(nearbyText)) score += 1;

    // Prefer landing directly on the leaf header row (NASABAH / BALANCE / DEPT / WITHD)
    if (/\bNASABAH\b/.test(ownUpper)) score += 2;
    if (/\bBAL(ANCE)?\b/.test(ownUpper)) score += 2;
    if (/\bDEPT\b/.test(ownUpper)) score += 2;
    if (/\bWITHD\w*\b/.test(ownUpper)) score += 1;
    if (/\bKE\b/.test(ownUpper) && /\bREAL\b/.test(ownUpper)) score += 2;

    if (score > bestAnchorScore) {
      bestAnchorScore = score;
      bestAnchorIdx = i;
    }
  }

  if (bestAnchorIdx === -1 || bestAnchorScore < 6) return null;

  const anchorY = rows[bestAnchorIdx].y;
  // Look generously upward (+48pt) so 2-line and 3-line group headers (SIMPANAN / WAJIB / SUKARELA / HARI RAYA) are never clipped
  const bandRows = rows.filter((r) => r.y >= anchorY - 18 && r.y <= anchorY + 48);
  const filteredBandRows = bandRows.filter((r) => {
    const u = r.fullText.toUpperCase();
    if (/^KELOMPOK\s*[-–:]/.test(u)) return false;
    if (/^\s*\d{1,8}\s+[A-Z]/.test(u)) return false;
    if (/\b\d{1,3}(?:[.,]\d{3})+\b/.test(u)) return false;
    if (/(?:^|\s)0(?:\s|$)/.test(u)) return false;
    if (
      /(?:CABANG|CENTER|HARI\s*\/?\s*TANGGAL|LOAN\s*OFFICER|HALAMAN|PAGE)\s*:/i.test(u) ||
      /REVIEW\s+PENDAPATAN|KOPERASI\s+MITRA\s+DHUAFA/i.test(u)
    ) {
      return false;
    }
    return true;
  });

  if (filteredBandRows.length === 0) return null;

  const headerBottomY = Math.min(...filteredBandRows.map((r) => r.y));
  const dataSampleRows = rows
    .filter((r) => {
      if (r.y >= headerBottomY - 2) return false;
      const u = r.fullText.toUpperCase();
      if (/TOTAL\s+CENTER|GRAND\s+TOTAL|TOTAL\s+KELOMPOK|^TOTAL\b|^JUMLAH\b/i.test(u)) {
        return false;
      }
      return true;
    })
    .slice(0, 150);

  const rawWordTokens = splitBandTokensToWordCols(filteredBandRows, 1.2);

  // Merge "NO" + "ID" on the same row so "NO ID" stays a single column header
  const wordTokens: HeaderCol[] = [];
  const sortedBandWords = rawWordTokens
    .slice()
    .sort((a, b) => (Math.abs(a.y - b.y) <= 3 ? a.x - b.x : b.y - a.y));
  for (let i = 0; i < sortedBandWords.length; i++) {
    const curr = sortedBandWords[i];
    const next = sortedBandWords[i + 1];
    if (
      /^NO\.?$/.test(curr.upper) &&
      next &&
      /^ID\.?$/.test(next.upper) &&
      Math.abs(curr.y - next.y) <= 3 &&
      next.x - curr.xEnd < 14
    ) {
      const x = Math.min(curr.x, next.x);
      const xEnd = Math.max(curr.xEnd, next.xEnd);
      wordTokens.push({
        label: `${curr.label} ${next.label}`,
        upper: 'NO ID',
        x,
        xEnd,
        y: curr.y,
        center: (x + xEnd) / 2,
      });
      i += 1;
    } else {
      wordTokens.push(curr);
    }
  }

  const isParentGroupWord = (u: string) =>
    /^(MG|LOANS?|PINJAMAN|SIMPANAN|SIMP\.?|S\.|TAB\.?|TABUNGAN|SAVINGS?|WAJIB|SW|SUKARELA|SUKA|RELA|SS|VOLUNTARY|PENSIUN|SP|HARI|RAYA|HARIRAYA|H\.|SHR|HR|LEBARAN|QURBAN|KURBAN|PENDIDIKAN|PEND\.?|DANA|RESIKO|KHUSUS|PERUMAHAN|KESEHATAN|LAIN|LAIN-LAIN|LAINNYA|ANGGOTA)$/.test(
      u
    );

  const loansParent = wordTokens.find((t) => /^LOANS?$/.test(t.upper));
  const simpananParent = wordTokens
    .filter((t) =>
      /^(SIMPANAN|SIMP\.?|S\.|SAVINGS?|TABUNGAN|WAJIB|SW|SUKARELA|SS|PENSIUN|SP)$/.test(t.upper)
    )
    .sort((a, b) => a.x - b.x)[0];

  const rawLeafCols = wordTokens
    .filter((t) => !isParentGroupWord(t.upper))
    .sort((a, b) => a.x - b.x);

  const leafCols = deduplicateStackedHeaders(rawLeafCols);

  const nasabahCol = leafCols.find((c) => /NASABAH|^NAMA$/i.test(c.upper));
  const idCol = leafCols.find(
    (c) =>
      (/^(?:NO\.?\s*)?ID$/i.test(c.upper) || /ID\s*NASABAH/i.test(c.upper)) &&
      (!nasabahCol || c.x < nasabahCol.x)
  );
  const keCol = leafCols.find(
    (c) => /^KE\.?$/.test(c.upper) && (!nasabahCol || c.x > nasabahCol.x)
  );
  const realCol = leafCols.find(
    (c) => /^REAL\.?$/.test(c.upper) && (!keCol || c.x > keCol.x)
  );

  if (!nasabahCol || !keCol || !realCol) {
    return null;
  }

  const postRealCols = leafCols.filter((c) => c.x > realCol.x + 1);
  const loansBalanceCol = postRealCols.find((c) => /^BAL(ANCE)?\.?$/.test(c.upper));
  if (!loansBalanceCol) {
    return null;
  }

  const jenisCol = postRealCols.find(
    (c) => c.x < loansBalanceCol.x && /^JENIS/i.test(c.upper)
  );

  const firstSimpananSubCol = postRealCols.find(
    (c) =>
      c.x > loansBalanceCol.x + 1 &&
      (/^(POKOK|WITHD|WITHDR|WITHDRAW|WAJIB|SUKARELA|PENSIUN)$/.test(c.upper) ||
        /^SIMP/.test(c.upper))
  );

  const maxLoansX = firstSimpananSubCol
    ? firstSimpananSubCol.x - 2
    : simpananParent && loansParent
      ? Math.max(loansBalanceCol.xEnd + 65, simpananParent.x)
      : Infinity;

  const loansDeptCol = postRealCols.find(
    (c) =>
      c.x > loansBalanceCol.x + 1 &&
      c.x < maxLoansX &&
      /^DEPT(\s*POKOK)?\.?$/.test(c.upper)
  );

  if (!loansDeptCol) {
    return null;
  }

  // Detect savings group sub-columns (WAJIB, SUKARELA, HARI RAYA, etc.) explicitly bound to their parent header block
  type SavingsGroupKind =
    | 'wajib'
    | 'sukarela'
    | 'hari_raya'
    | 'pensiun'
    | 'qurban'
    | 'pendidikan'
    | 'other';

  interface SavingsGroupAnchor {
    id: string;
    kind: SavingsGroupKind;
    text: string;
    x: number;
    xEnd: number;
    y: number;
    center: number;
  }

  // 1. Identify the actual leaf sub-header row Y from post-loan BALANCE/DEPT/WITHD tokens
  const rawPostLoanSubTokens = wordTokens.filter(
    (t) => t.x > loansDeptCol.x + 1 && classifySavingsSubRole(t.upper) !== null
  );
  const subYs = rawPostLoanSubTokens.map((t) => t.y).sort((a, b) => a - b);
  const savingsLeafY =
    subYs.length > 0
      ? subYs[Math.floor(subYs.length / 2)]
      : Math.min(loansBalanceCol.y, loansDeptCol.y);

  const postLoanSubCols = deduplicateStackedHeaders(
    rawPostLoanSubTokens
      .filter((t) => Math.abs(t.y - savingsLeafY) <= 10)
      .sort((a, b) => a.x - b.x)
  );

  // Keep pre-loan leaf columns untouched (NO ID, NASABAH, KE, REAL, JENIS, AMOUNT, LOANS BALANCE/DEPT)
  const preSavingsLeafCols = leafCols.filter((c) => c.x <= loansDeptCol.x + 1);

  // Include any genuine non-savings leaf column sitting strictly on the leaf row (e.g. trailing TOTAL)
  const extraPostLoanLeafCols = deduplicateStackedHeaders(
    wordTokens
      .filter(
        (t) =>
          t.x > loansDeptCol.x + 1 &&
          classifySavingsSubRole(t.upper) === null &&
          !isParentGroupWord(t.upper) &&
          Math.abs(t.y - savingsLeafY) <= 3.5
      )
      .sort((a, b) => a.x - b.x)
  ).filter(
    (extra) =>
      !postLoanSubCols.some(
        (sub) => Math.min(extra.xEnd, sub.xEnd) - Math.max(extra.x, sub.x) > -2
      )
  );

  const finalLeafCols = [...preSavingsLeafCols, ...postLoanSubCols, ...extraPostLoanLeafCols].sort(
    (a, b) => a.x - b.x
  );

  // 2. Build distinct multi-line parent header blocks strictly from tokens above the leaf sub-header row
  const parentCandidates = wordTokens.filter(
    (tok) =>
      tok.xEnd >= loansDeptCol.x - 10 &&
      tok.y > savingsLeafY + 2.0 &&
      classifySavingsSubRole(tok.upper) === null
  );
  const groupScanTokens =
    parentCandidates.length > 0
      ? parentCandidates
      : wordTokens.filter(
          (tok) =>
            tok.xEnd >= loansDeptCol.x - 10 && classifySavingsSubRole(tok.upper) === null
        );

  const isPrefixWord = (u: string) =>
    /^(?:SIMPANAN|SIMP\.?|S\.|TAB\.?|TABUNGAN|SAVINGS?)$/.test(u);

  const classifyParentPhrase = (
    phraseText: string
  ): SavingsGroupKind | 'prefix_only' => {
    const upper = phraseText.toUpperCase().replace(/\s+/g, ' ').trim();
    const compact = upper.replace(/[^A-Z0-9]/g, '');
    if (!compact) return 'prefix_only';

    if (
      /\b(?:HARI\s*RAYA|H\.?\s*RAYA|HARIRAYA|HARI|RAYA|LEBARAN|IDUL\s*FITRI|SHR|HR)\b/.test(
        upper
      ) ||
      /^(?:SIMP|SIMPANAN|TABUNGAN|TAB|S)?(?:HARIRAYA|HARI|RAYA|LEBARAN|HR|SHR|HRAYA)$/.test(
        compact
      )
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
    const words = upper.split(/\s+/).filter(Boolean);
    if (words.every((w) => isPrefixWord(w))) {
      return 'prefix_only';
    }
    return 'other';
  };

  // Group parent tokens by horizontal lines (within 4pt Y)
  const parentLines: Array<{ y: number; tokens: HeaderCol[] }> = [];
  const sortedParentTokens = groupScanTokens
    .slice()
    .sort((a, b) => (Math.abs(b.y - a.y) > 4 ? b.y - a.y : a.x - b.x));

  for (const tok of sortedParentTokens) {
    const line = parentLines.find((l) => Math.abs(l.y - tok.y) <= 4);
    if (line) {
      line.tokens.push(tok);
    } else {
      parentLines.push({ y: tok.y, tokens: [tok] });
    }
  }

  interface RawParentPhrase {
    text: string;
    kind: SavingsGroupKind | 'prefix_only';
    x: number;
    xEnd: number;
    y: number;
    center: number;
  }

  const rawPhrases: RawParentPhrase[] = [];
  for (const line of parentLines) {
    line.tokens.sort((a, b) => a.x - b.x);
    let curr: RawParentPhrase | null = null;

    const flushPhrase = () => {
      if (curr) {
        curr.kind = classifyParentPhrase(curr.text);
        curr.center = (curr.x + curr.xEnd) / 2;
        rawPhrases.push(curr);
        curr = null;
      }
    };

    for (const tok of line.tokens) {
      // Skip LOANS parent header itself if it crept in near loansDeptCol
      if (/^LOANS?$/.test(tok.upper) && tok.x < loansDeptCol.xEnd) continue;

      if (!curr) {
        curr = {
          text: tok.upper,
          kind: classifyParentPhrase(tok.upper),
          x: tok.x,
          xEnd: tok.xEnd,
          y: tok.y,
          center: tok.center,
        };
        continue;
      }

      const gap = tok.x - curr.xEnd;
      const currKind = classifyParentPhrase(curr.text);
      const tokKind = classifyParentPhrase(tok.upper);
      const startsNewPrefixBlock = isPrefixWord(tok.upper) && currKind !== 'prefix_only';
      const conflictingNamedKind =
        currKind !== 'prefix_only' &&
        currKind !== 'other' &&
        tokKind !== 'prefix_only' &&
        tokKind !== 'other' &&
        currKind !== tokKind;

      if (gap <= 22 && !startsNewPrefixBlock && !conflictingNamedKind) {
        curr.text = `${curr.text} ${tok.upper}`;
        curr.xEnd = Math.max(curr.xEnd, tok.xEnd);
        curr.kind = classifyParentPhrase(curr.text);
        curr.center = (curr.x + curr.xEnd) / 2;
      } else {
        flushPhrase();
        curr = {
          text: tok.upper,
          kind: classifyParentPhrase(tok.upper),
          x: tok.x,
          xEnd: tok.xEnd,
          y: tok.y,
          center: tok.center,
        };
      }
    }
    flushPhrase();
  }

  // Merge vertically stacked lines of the same parent header (e.g., SIMPANAN above HARI RAYA, HARI above RAYA)
  rawPhrases.sort((a, b) => (Math.abs(b.y - a.y) > 3 ? b.y - a.y : a.x - b.x));
  const mergedPhrases: RawParentPhrase[] = [];

  for (const phrase of rawPhrases) {
    let bestTarget: RawParentPhrase | null = null;
    let bestDist = Infinity;

    for (const existing of mergedPhrases) {
      if (Math.abs(existing.y - phrase.y) <= 2.5) continue;
      // Do not collapse a wide spanning "SIMPANAN" banner over multiple blocks into a single child
      if (existing.kind === 'prefix_only' && existing.xEnd - existing.x > 110) continue;

      const overlap = Math.min(existing.xEnd, phrase.xEnd) - Math.max(existing.x, phrase.x);
      const centerDist = Math.abs(existing.center - phrase.center);
      if (overlap < -6 && centerDist > 24) continue;

      const compatible =
        existing.kind === phrase.kind ||
        existing.kind === 'prefix_only' ||
        phrase.kind === 'prefix_only' ||
        (existing.kind === 'other' && phrase.kind === 'other' && overlap >= 0);
      if (!compatible) continue;

      if (centerDist < bestDist) {
        bestDist = centerDist;
        bestTarget = existing;
      }
    }

    if (bestTarget) {
      bestTarget.text = `${bestTarget.text} ${phrase.text}`;
      bestTarget.x = Math.min(bestTarget.x, phrase.x);
      bestTarget.xEnd = Math.max(bestTarget.xEnd, phrase.xEnd);
      bestTarget.center = (bestTarget.x + bestTarget.xEnd) / 2;
      bestTarget.kind = classifyParentPhrase(bestTarget.text);
    } else {
      mergedPhrases.push({ ...phrase });
    }
  }

  // Filter out standalone unattached prefix-only banners ("SIMPANAN") and build distinct anchors
  let otherSeq = 0;
  const groupAnchors: SavingsGroupAnchor[] = mergedPhrases
    .filter((p) => p.kind !== 'prefix_only')
    .map((p) => {
      const kind = p.kind as SavingsGroupKind;
      const id = kind === 'other' ? `other_${otherSeq++}` : kind;
      return {
        id,
        kind,
        text: p.text,
        x: p.x,
        xEnd: p.xEnd,
        y: p.y,
        center: p.center,
      };
    })
    .sort((a, b) => a.center - b.center);

  // Deduplicate if the same named kind (e.g. 'hari_raya') split into two adjacent pieces on the same block
  const dedupedAnchors: SavingsGroupAnchor[] = [];
  for (const anchor of groupAnchors) {
    const prev = dedupedAnchors[dedupedAnchors.length - 1];
    if (
      prev &&
      prev.kind === anchor.kind &&
      anchor.kind !== 'other' &&
      anchor.x - prev.xEnd <= 45
    ) {
      prev.x = Math.min(prev.x, anchor.x);
      prev.xEnd = Math.max(prev.xEnd, anchor.xEnd);
      prev.center = (prev.x + prev.xEnd) / 2;
      prev.text = `${prev.text} ${anchor.text}`;
    } else {
      dedupedAnchors.push(anchor);
    }
  }

  // 3. Build savings leaf clusters from postLoanSubCols (splitting on repeating roles OR distinct parent blocks)
  interface SavingsCluster {
    bal: HeaderCol | null;
    dept: HeaderCol | null;
    withd: HeaderCol | null;
    x: number;
    xEnd: number;
    center: number;
  }

  const findNearestParentIdx = (col: HeaderCol): number => {
    if (dedupedAnchors.length < 2) return -1;
    let bestIdx = -1;
    let bestDist = Infinity;
    for (let idx = 0; idx < dedupedAnchors.length; idx++) {
      const a = dedupedAnchors[idx];
      const dist =
        col.center >= a.x && col.center <= a.xEnd
          ? 0
          : Math.min(Math.abs(col.center - a.x), Math.abs(col.center - a.xEnd));
      if (dist < bestDist) {
        bestDist = dist;
        bestIdx = idx;
      }
    }
    return bestIdx;
  };

  const savingsClusters: SavingsCluster[] = [];
  let activeCluster: SavingsCluster | null = null;
  let activeParentIdx = -1;
  let firstClusterRole: 'bal' | 'dept' | 'withd' | null = null;

  const pushActiveCluster = () => {
    if (activeCluster) {
      activeCluster.center = (activeCluster.x + activeCluster.xEnd) / 2;
      savingsClusters.push(activeCluster);
      activeCluster = null;
      activeParentIdx = -1;
    }
  };

  for (const col of postLoanSubCols) {
    const role = classifySavingsSubRole(col.upper);
    if (!role) continue;

    if (!firstClusterRole) {
      firstClusterRole = role;
    }

    const colParentIdx = findNearestParentIdx(col);
    const crossedParentBoundary =
      activeCluster !== null &&
      activeParentIdx !== -1 &&
      colParentIdx > activeParentIdx &&
      col.center >= dedupedAnchors[colParentIdx].x &&
      col.x > dedupedAnchors[activeParentIdx].xEnd + 8 &&
      (role !== 'withd' || activeCluster.dept === null);

    const startsNew =
      !activeCluster ||
      activeCluster[role] !== null ||
      crossedParentBoundary ||
      (role === firstClusterRole &&
        (activeCluster.bal !== null ||
          activeCluster.dept !== null ||
          activeCluster.withd !== null));

    if (startsNew) {
      pushActiveCluster();
      activeCluster = {
        bal: null,
        dept: null,
        withd: null,
        x: col.x,
        xEnd: col.xEnd,
        center: col.center,
      };
      activeParentIdx = colParentIdx;
    }

    activeCluster![role] = col;
    activeCluster!.x = Math.min(activeCluster!.x, col.x);
    activeCluster!.xEnd = Math.max(activeCluster!.xEnd, col.xEnd);
  }
  pushActiveCluster();

  // 4. Order-preserving monotonic DP matching from parent blocks -> savings clusters
  const matchedClusters = new Map<SavingsGroupKind, SavingsCluster>();
  const usedClusters = new Set<number>();

  if (dedupedAnchors.length > 0 && savingsClusters.length > 0) {
    const m = dedupedAnchors.length;
    const n = savingsClusters.length;

    const scorePair = (a: SavingsGroupAnchor, cl: SavingsCluster): number => {
      const overlap = Math.min(a.xEnd, cl.xEnd) - Math.max(a.x, cl.x);
      const overlaps = overlap >= -20;
      const dist = Math.abs(a.center - cl.center);
      if (!overlaps && dist > 140) return -1e9;
      let score = (overlaps ? 1000 + Math.min(Math.max(overlap, -20), 80) : 250) - dist * 1.5;
      if (a.kind === 'sukarela' && cl.withd !== null) score += 45;
      return score;
    };

    // Fast path: exact 1-to-1 order-preserving match when counts match and every pair is valid
    let directAligned = m === n;
    if (directAligned) {
      for (let i = 0; i < m; i++) {
        if (scorePair(dedupedAnchors[i], savingsClusters[i]) <= -1e8) {
          directAligned = false;
          break;
        }
      }
    }

    if (directAligned) {
      for (let i = 0; i < m; i++) {
        const anchor = dedupedAnchors[i];
        if (anchor.kind !== 'other' && !matchedClusters.has(anchor.kind)) {
          matchedClusters.set(anchor.kind, savingsClusters[i]);
        }
        usedClusters.add(i);
      }
    } else {
      // Exact O(m*n) order-preserving DP allowing skipping unmatched anchors or extra clusters
      const dp: number[][] = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
      const choice: Array<Array<'skipA' | 'skipC' | 'match'>> = Array.from({ length: m + 1 }, () =>
        Array(n + 1).fill('skipA')
      );

      for (let i = 1; i <= m; i++) {
        for (let j = 1; j <= n; j++) {
          let best = dp[i - 1][j];
          let act: 'skipA' | 'skipC' | 'match' = 'skipA';

          if (dp[i][j - 1] > best) {
            best = dp[i][j - 1];
            act = 'skipC';
          }

          const pairScore = scorePair(dedupedAnchors[i - 1], savingsClusters[j - 1]);
          if (pairScore > -1e8 && dp[i - 1][j - 1] + pairScore > best) {
            best = dp[i - 1][j - 1] + pairScore;
            act = 'match';
          }

          dp[i][j] = best;
          choice[i][j] = act;
        }
      }

      let i = m;
      let j = n;
      while (i > 0 && j > 0) {
        const act = choice[i][j];
        if (act === 'match') {
          const anchor = dedupedAnchors[i - 1];
          if (anchor.kind !== 'other' && !matchedClusters.has(anchor.kind)) {
            matchedClusters.set(anchor.kind, savingsClusters[j - 1]);
          }
          usedClusters.add(j - 1);
          i -= 1;
          j -= 1;
        } else if (act === 'skipA') {
          i -= 1;
        } else {
          j -= 1;
        }
      }
    }
  }

  // Fallback mapping if a parent header label was clipped/abbreviated
  if (!matchedClusters.has('sukarela') && savingsClusters.length > 0) {
    const unmatchedWithdIdx = savingsClusters.findIndex(
      (cl, idx) => !usedClusters.has(idx) && cl.withd !== null
    );
    if (unmatchedWithdIdx !== -1) {
      matchedClusters.set('sukarela', savingsClusters[unmatchedWithdIdx]);
      usedClusters.add(unmatchedWithdIdx);
    } else if (savingsClusters.length >= 2 && !usedClusters.has(1)) {
      matchedClusters.set('sukarela', savingsClusters[1]);
      usedClusters.add(1);
    }
  }

  if (!matchedClusters.has('wajib') && savingsClusters.length > 0 && !usedClusters.has(0)) {
    matchedClusters.set('wajib', savingsClusters[0]);
    usedClusters.add(0);
  }

  const wajibCluster = matchedClusters.get('wajib') || null;
  const sukarelaCluster = matchedClusters.get('sukarela') || null;
  let hariRayaCluster = matchedClusters.get('hari_raya') || null;

  // Direct X-range recovery for SIMPANAN HARI RAYA (BALANCE, DEPT, WITHD) whenever a Hari Raya parent header exists
  let hariRayaBalCol: HeaderCol | null = hariRayaCluster?.bal || null;
  let hariRayaDeptCol: HeaderCol | null = hariRayaCluster?.dept || null;
  let hariRayaWithdCol: HeaderCol | null = hariRayaCluster?.withd || null;
  const hariRayaAnchorIdx = dedupedAnchors.findIndex((a) => a.kind === 'hari_raya');

  if (hariRayaAnchorIdx !== -1 && (!hariRayaBalCol || !hariRayaDeptCol || !hariRayaWithdCol)) {
    const hrAnchor = dedupedAnchors[hariRayaAnchorIdx];
    const prevAnchor = hariRayaAnchorIdx > 0 ? dedupedAnchors[hariRayaAnchorIdx - 1] : null;
    const nextAnchor =
      hariRayaAnchorIdx + 1 < dedupedAnchors.length ? dedupedAnchors[hariRayaAnchorIdx + 1] : null;

    const zoneLeft = prevAnchor ? (prevAnchor.xEnd + hrAnchor.x) / 2 : hrAnchor.x - 35;
    const zoneRight = nextAnchor ? (hrAnchor.xEnd + nextAnchor.x) / 2 : Infinity;

    const usedCols = new Set<HeaderCol>();
    if (wajibCluster?.bal) usedCols.add(wajibCluster.bal);
    if (wajibCluster?.dept) usedCols.add(wajibCluster.dept);
    if (wajibCluster?.withd) usedCols.add(wajibCluster.withd);
    if (sukarelaCluster?.bal) usedCols.add(sukarelaCluster.bal);
    if (sukarelaCluster?.dept) usedCols.add(sukarelaCluster.dept);
    if (sukarelaCluster?.withd) usedCols.add(sukarelaCluster.withd);

    const findBestHrSubCol = (role: 'bal' | 'dept' | 'withd'): HeaderCol | null => {
      const candidates = postLoanSubCols
        .filter(
          (c) =>
            classifySavingsSubRole(c.upper) === role &&
            !usedCols.has(c) &&
            c.center >= zoneLeft - 10 &&
            c.center <= zoneRight + 10
        )
        .sort((a, b) => Math.abs(a.center - hrAnchor.center) - Math.abs(b.center - hrAnchor.center));
      return candidates.length > 0 ? candidates[0] : null;
    };

    if (!hariRayaBalCol) hariRayaBalCol = findBestHrSubCol('bal');
    if (!hariRayaDeptCol) hariRayaDeptCol = findBestHrSubCol('dept');
    if (!hariRayaWithdCol) hariRayaWithdCol = findBestHrSubCol('withd');

    if (!hariRayaDeptCol) {
      // Standalone single-column SIMPANAN HARI RAYA header without a sub-header row
      const hasAnySubUnderHr = postLoanSubCols.some(
        (c) => c.center >= zoneLeft && c.center <= zoneRight
      );
      if (!hasAnySubUnderHr) {
        const standaloneHrCol: HeaderCol = {
          label: hrAnchor.text,
          upper: hrAnchor.text,
          x: hrAnchor.x,
          xEnd: hrAnchor.xEnd,
          y: savingsLeafY,
          center: hrAnchor.center,
        };
        finalLeafCols.push(standaloneHrCol);
        finalLeafCols.sort((a, b) => a.x - b.x);
        hariRayaDeptCol = standaloneHrCol;
      }
    }
  } else if (!hariRayaDeptCol && hariRayaAnchorIdx === -1 && savingsClusters.length >= 3) {
    // Only fall back when no explicit Hari Raya header was detected and an unclaimed cluster sits right of Sukarela
    const sukarelaRightX = sukarelaCluster ? sukarelaCluster.xEnd : loansDeptCol.xEnd;
    for (let idx = savingsClusters.length - 1; idx >= 0; idx--) {
      if (!usedClusters.has(idx) && savingsClusters[idx].x >= sukarelaRightX - 4) {
        const cl = savingsClusters[idx];
        const claimedByOtherHeader = dedupedAnchors.some(
          (a) => a.xEnd >= cl.x - 12 && a.x <= cl.xEnd + 12
        );
        if (!claimedByOtherHeader && cl.dept) {
          hariRayaCluster = cl;
          hariRayaBalCol = cl.bal;
          hariRayaDeptCol = cl.dept;
          hariRayaWithdCol = cl.withd;
          usedClusters.add(idx);
          break;
        }
      }
    }
  }

  // Direct X-range recovery for SIMPANAN SUKARELA BALANCE when cluster grouping missed it
  // (e.g. when SIMPANAN WAJIB has DEPT-only and absorbed Sukarela's BALANCE, or Sukarela's BALANCE sat left of its parent header)
  let sukarelaBalCol: HeaderCol | null = sukarelaCluster?.bal || null;
  const sukarelaDeptCol: HeaderCol | null = sukarelaCluster?.dept || null;
  const sukarelaWithdCol: HeaderCol | null = sukarelaCluster?.withd || null;
  const sukarelaRightBound =
    sukarelaDeptCol && sukarelaWithdCol
      ? Math.min(sukarelaDeptCol.x, sukarelaWithdCol.x)
      : (sukarelaDeptCol?.x ?? sukarelaWithdCol?.x ?? null);

  if (
    (!sukarelaBalCol || (sukarelaRightBound !== null && sukarelaBalCol.x > sukarelaRightBound)) &&
    (sukarelaDeptCol || sukarelaWithdCol || dedupedAnchors.some((a) => a.kind === 'sukarela'))
  ) {
    const sukarelaAnchor = dedupedAnchors.find((a) => a.kind === 'sukarela') || null;
    const leftBoundX = wajibCluster?.dept
      ? wajibCluster.dept.xEnd - 2
      : loansDeptCol.xEnd - 2;
    const rightBoundX =
      sukarelaRightBound !== null
        ? sukarelaRightBound + 2
        : sukarelaAnchor
          ? sukarelaAnchor.xEnd + 35
          : Infinity;

    const sukarelaBalCandidates = postLoanSubCols
      .filter(
        (c) =>
          classifySavingsSubRole(c.upper) === 'bal' &&
          c !== hariRayaBalCol &&
          c.x > leftBoundX &&
          c.x < rightBoundX
      )
      .sort((a, b) => b.x - a.x);

    if (sukarelaBalCandidates.length > 0) {
      sukarelaBalCol = sukarelaBalCandidates[0];
    }
  }

  const loansDeptLeafIdx = finalLeafCols.indexOf(loansDeptCol);
  const boundaries: number[] = [];
  for (let i = 0; i < finalLeafCols.length - 1; i++) {
    let b = findDataGutterBoundary(
      finalLeafCols[i],
      finalLeafCols[i + 1],
      dataSampleRows,
      /NASABAH|NAMA|CLIENT/,
      i > 0 ? finalLeafCols[i - 1] : undefined,
      i + 2 < finalLeafCols.length ? finalLeafCols[i + 2] : undefined
    );
    // Keep post-loan savings column boundaries strictly monotonic so sparse DEPT/WITHD columns never collapse
    if (i > loansDeptLeafIdx && i > 0 && b <= boundaries[i - 1] + 4) {
      b = Math.max(boundaries[i - 1] + 4, (finalLeafCols[i].xEnd + finalLeafCols[i + 1].x) / 2);
    }
    boundaries.push(b);
  }

  const getIntervalForCol = (target: HeaderCol, key: string): ColumnInterval => {
    const idx = finalLeafCols.indexOf(target);
    const xStart = idx > 0 ? boundaries[idx - 1] : Math.max(0, target.x - 20);
    const xEnd = idx < finalLeafCols.length - 1 ? boundaries[idx] : target.xEnd + 45;
    return {
      key,
      xStart,
      xEnd,
      center: target.center,
    };
  };

  return {
    id: idCol ? getIntervalForCol(idCol, 'id') : null,
    nasabah: getIntervalForCol(nasabahCol, 'nasabah'),
    ke: getIntervalForCol(keCol, 'ke'),
    real: getIntervalForCol(realCol, 'real'),
    jenis: jenisCol ? getIntervalForCol(jenisCol, 'jenis') : null,
    balance: getIntervalForCol(loansBalanceCol, 'balance'),
    dept: getIntervalForCol(loansDeptCol, 'dept'),
    wajibDept: wajibCluster?.dept ? getIntervalForCol(wajibCluster.dept, 'wajibDept') : null,
    sukarelaBalance: sukarelaBalCol
      ? getIntervalForCol(sukarelaBalCol, 'sukarelaBalance')
      : null,
    sukarelaDept: sukarelaDeptCol
      ? getIntervalForCol(sukarelaDeptCol, 'sukarelaDept')
      : null,
    sukarelaWithd: sukarelaWithdCol
      ? getIntervalForCol(sukarelaWithdCol, 'sukarelaWithd')
      : null,
    hariRayaBalance: hariRayaBalCol ? getIntervalForCol(hariRayaBalCol, 'hariRayaBalance') : null,
    hariRayaDept: hariRayaDeptCol ? getIntervalForCol(hariRayaDeptCol, 'hariRayaDept') : null,
    hariRayaWithd: hariRayaWithdCol ? getIntervalForCol(hariRayaWithdCol, 'hariRayaWithd') : null,
    headerBottomY,
  };
}

interface SectionRowCandidate {
  y: number;
  noId: string;
  namaNasabah: string;
  jenis: string;
  ke: number | null;
  real: number | null;
  balance: number;
  dept: number;
  hasLoan: boolean;
  wajibDept: number;
  sukarelaBalance: number;
  sukarelaDept: number;
  sukarelaWithd: number;
  hariRayaBalance: number;
  hariRayaDept: number;
  hariRayaWithd: number;
}

interface PageCarryOverMember {
  noId: string;
  namaNasabah: string;
  kelompok: string;
}

/**
 * Resolve a contiguous KELOMPOK section into member loan records without row drift.
 * Handles 1..N loans per customer (top-aligned, vertically-centered, wrapped 2nd-line names,
 * and cross-page continuations) so no loan #2, #3, or #N is dropped or mis-attached.
 */
function resolvePendapatanSection(
  sectionRows: SectionRowCandidate[],
  kelompok: string,
  pageIndex: number,
  metadata: { noCenter: string; namaCenter: string; hariTanggal: string; namaStaf: string },
  normCenter: string,
  fileName: string,
  fileId: string,
  outMembers: PendapatanMemberRow[],
  outSavingsRows: PendapatanSavingsRow[],
  carryOverMember: PageCarryOverMember | null = null
): PageCarryOverMember | null {
  if (sectionRows.length === 0) return carryOverMember;

  interface AnchorNode {
    y: number;
    lastY: number;
    noId: string;
    namaNasabah: string;
    hasOwnLoan: boolean;
    emittedMemberIndices: number[];
    loansDept: number;
    wajibDept: number;
    sukarelaBalance: number;
    sukarelaDept: number;
    sukarelaWithd: number;
    hariRayaBalance: number;
    hariRayaDept: number;
    hariRayaWithd: number;
  }

  const anchors: AnchorNode[] = [];
  const continuationRows: SectionRowCandidate[] = [];

  const hasSavingsActivity = (row: SectionRowCandidate) =>
    row.wajibDept !== 0 ||
    row.sukarelaBalance !== 0 ||
    row.sukarelaDept !== 0 ||
    row.sukarelaWithd !== 0 ||
    row.hariRayaBalance !== 0 ||
    row.hariRayaDept !== 0 ||
    row.hariRayaWithd !== 0;

  const emitLoanForAnchor = (anchor: AnchorNode, row: SectionRowCandidate) => {
    if (!row.hasLoan || row.ke === null || row.real === null || !anchor.namaNasabah) return;
    const seq = outMembers.length + 1;
    const memberIdx = outMembers.length;
    outMembers.push({
      rowKey: `${fileId}-${pageIndex}-${seq}-${anchor.noId}-${row.jenis}-${anchor.namaNasabah}`,
      fileId,
      fileName,
      noCenter: metadata.noCenter,
      normCenter,
      namaCenter: metadata.namaCenter,
      hariTanggal: metadata.hariTanggal,
      namaStaf: metadata.namaStaf,
      kelompok: kelompok || '-',
      noId: anchor.noId,
      normId: normalizeMemberId(anchor.noId),
      namaNasabah: anchor.namaNasabah,
      normName: normalizeName(anchor.namaNasabah),
      jenis: row.jenis,
      mgKe: row.ke,
      mgReal: row.real,
      balance: row.balance,
      dept: row.dept,
    });
    anchor.emittedMemberIndices.push(memberIdx);
  };

  for (const row of sectionRows) {
    const hasIdentity = Boolean(row.noId || (row.namaNasabah && /[A-Za-z]/.test(row.namaNasabah)));

    if (hasIdentity) {
      const prevAnchor = anchors[anchors.length - 1];
      // Check for wrapped 2nd line of a customer name directly below previous anchor
      // (even when loan #2/#3 or savings columns appear on that same wrapped line)
      if (
        !row.noId &&
        row.namaNasabah &&
        prevAnchor &&
        prevAnchor.noId &&
        prevAnchor.y - row.y > 0 &&
        prevAnchor.y - row.y <= 14
      ) {
        prevAnchor.namaNasabah = `${prevAnchor.namaNasabah} ${row.namaNasabah}`
          .replace(/\s+/g, ' ')
          .trim();
        const updatedNormName = normalizeName(prevAnchor.namaNasabah);
        for (const mIdx of prevAnchor.emittedMemberIndices) {
          if (outMembers[mIdx]) {
            outMembers[mIdx].namaNasabah = prevAnchor.namaNasabah;
            outMembers[mIdx].normName = updatedNormName;
          }
        }
        if (row.y < prevAnchor.lastY) {
          prevAnchor.lastY = row.y;
        }
        prevAnchor.loansDept += Math.max(0, row.dept);
        prevAnchor.wajibDept += Math.max(0, row.wajibDept);
        prevAnchor.sukarelaBalance = Math.max(
          prevAnchor.sukarelaBalance,
          Math.max(0, row.sukarelaBalance)
        );
        prevAnchor.sukarelaDept += Math.max(0, row.sukarelaDept);
        prevAnchor.sukarelaWithd += Math.abs(row.sukarelaWithd);
        prevAnchor.hariRayaBalance = Math.max(
          prevAnchor.hariRayaBalance,
          Math.max(0, row.hariRayaBalance)
        );
        prevAnchor.hariRayaDept += Math.max(0, row.hariRayaDept);
        prevAnchor.hariRayaWithd += Math.abs(row.hariRayaWithd);
        if (row.hasLoan) {
          emitLoanForAnchor(prevAnchor, row);
        }
        continue;
      }

      const anchor: AnchorNode = {
        y: row.y,
        lastY: row.y,
        noId: row.noId,
        namaNasabah: row.namaNasabah,
        hasOwnLoan: row.hasLoan,
        emittedMemberIndices: [],
        loansDept: Math.max(0, row.dept),
        wajibDept: Math.max(0, row.wajibDept),
        sukarelaBalance: Math.max(0, row.sukarelaBalance),
        sukarelaDept: Math.max(0, row.sukarelaDept),
        sukarelaWithd: Math.abs(row.sukarelaWithd),
        hariRayaBalance: Math.max(0, row.hariRayaBalance),
        hariRayaDept: Math.max(0, row.hariRayaDept),
        hariRayaWithd: Math.abs(row.hariRayaWithd),
      };
      anchors.push(anchor);

      if (row.hasLoan) {
        emitLoanForAnchor(anchor, row);
      }
    } else if (row.hasLoan || hasSavingsActivity(row)) {
      continuationRows.push(row);
    }
  }

  // If the page started with orphan continuation loan/savings rows from the previous page's
  // last customer (same KELOMPOK), synthesize a top anchor so those loans are not dropped.
  if (carryOverMember && carryOverMember.namaNasabah && continuationRows.length > 0) {
    const firstAnchor = anchors[0] ?? null;
    const leadingOrphans = continuationRows.filter((cr) => {
      if (!firstAnchor) return true;
      if (cr.y <= firstAnchor.y) return false;
      // Do not steal a vertically-centered row that clearly sits right above an un-loaned first anchor
      const distToFirst = cr.y - firstAnchor.y;
      if (!firstAnchor.hasOwnLoan && distToFirst <= 14) return false;
      if (distToFirst <= 11) return false;
      return true;
    });

    if (leadingOrphans.length > 0) {
      const topOrphanY = Math.max(...leadingOrphans.map((r) => r.y));
      anchors.unshift({
        y: topOrphanY + 1,
        lastY: topOrphanY + 1,
        noId: carryOverMember.noId,
        namaNasabah: carryOverMember.namaNasabah,
        hasOwnLoan: true,
        emittedMemberIndices: [],
        loansDept: 0,
        wajibDept: 0,
        sukarelaBalance: 0,
        sukarelaDept: 0,
        sukarelaWithd: 0,
        hariRayaBalance: 0,
        hariRayaDept: 0,
        hariRayaWithd: 0,
      });
    }
  }

  if (anchors.length === 0) return carryOverMember;

  // Bind any loan-only or savings-continuation rows using strict Y-bracket ownership
  for (const contRow of continuationRows) {
    let above: AnchorNode | null = null;
    let below: AnchorNode | null = null;

    for (const a of anchors) {
      if (a.y >= contRow.y) {
        if (!above || a.y - contRow.y < above.y - contRow.y) {
          above = a;
        }
      } else {
        if (!below || contRow.y - a.y < contRow.y - below.y) {
          below = a;
        }
      }
    }

    let owner: AnchorNode | null = null;

    // Case 0: Continuing an already-stacked top-aligned multi-loan block (e.g., 3rd/4th/Nth loan)
    if (
      above &&
      above.hasOwnLoan &&
      above.lastY < above.y &&
      above.lastY - contRow.y >= 0 &&
      above.lastY - contRow.y <= 16 &&
      !(below && !below.hasOwnLoan && contRow.y - below.y <= 14) &&
      (!below || above.lastY - contRow.y <= contRow.y - below.y + 1)
    ) {
      owner = above;
    }

    // Case 1: Check if NO ID + NASABAH below was vertically centered / offset below this row
    if (!owner && below && contRow.y - below.y <= 18) {
      const distBelow = contRow.y - below.y;
      if (!below.hasOwnLoan) {
        if (!above) {
          owner = below;
        } else {
          const distAbove = above.lastY - contRow.y;
          if (distBelow <= distAbove + 2 && (above.hasOwnLoan || distAbove >= 10)) {
            owner = below;
          }
        }
      } else if (!above && distBelow <= 14) {
        owner = below;
      } else if (above && above.hasOwnLoan) {
        const distAbove = above.lastY - contRow.y;
        if (distBelow <= 14 && distAbove >= distBelow + 1.5) {
          owner = below;
        }
      }
    }

    // Case 2: Standard top-aligned block — continuation sits directly below the active anchor
    if (!owner && above && (above.lastY - contRow.y <= 24 || above.y - contRow.y <= 60)) {
      owner = above;
    }

    if (!owner || !owner.namaNasabah) continue;

    if (contRow.y < owner.lastY) {
      owner.lastY = contRow.y;
    }

    owner.loansDept += Math.max(0, contRow.dept);
    owner.wajibDept += Math.max(0, contRow.wajibDept);
    owner.sukarelaBalance = Math.max(owner.sukarelaBalance, Math.max(0, contRow.sukarelaBalance));
    owner.sukarelaDept += Math.max(0, contRow.sukarelaDept);
    owner.sukarelaWithd += Math.abs(contRow.sukarelaWithd);
    owner.hariRayaBalance = Math.max(owner.hariRayaBalance, Math.max(0, contRow.hariRayaBalance));
    owner.hariRayaDept += Math.max(0, contRow.hariRayaDept);
    owner.hariRayaWithd += Math.abs(contRow.hariRayaWithd);

    if (contRow.hasLoan) {
      emitLoanForAnchor(owner, contRow);
    }
  }

  for (const anchor of anchors) {
    if (!anchor.namaNasabah) continue;
    const seq = outSavingsRows.length + 1;
    outSavingsRows.push({
      rowKey: `${fileId}-sav-${pageIndex}-${seq}-${anchor.noId}-${anchor.namaNasabah}`,
      fileId,
      fileName,
      noCenter: metadata.noCenter,
      normCenter,
      namaCenter: metadata.namaCenter,
      hariTanggal: metadata.hariTanggal,
      namaStaf: metadata.namaStaf,
      kelompok: kelompok || '-',
      noId: anchor.noId,
      normId: normalizeMemberId(anchor.noId),
      namaNasabah: anchor.namaNasabah,
      normName: normalizeName(anchor.namaNasabah),
      loansDept: anchor.loansDept,
      wajibDept: anchor.wajibDept,
      sukarelaBalance: anchor.sukarelaBalance,
      sukarelaDept: anchor.sukarelaDept,
      sukarelaWithd: anchor.sukarelaWithd,
      hariRayaBalance: anchor.hariRayaBalance,
      hariRayaDept: anchor.hariRayaDept,
      hariRayaWithd: anchor.hariRayaWithd,
    });
  }

  const lastAnchor = anchors[anchors.length - 1];
  return lastAnchor && lastAnchor.namaNasabah
    ? {
        noId: lastAnchor.noId,
        namaNasabah: lastAnchor.namaNasabah,
        kelompok: kelompok || '-',
      }
    : carryOverMember;
}

function parsePendapatanFallbackRows(
  allPagesRows: PdfRow[][],
  metadata: { noCenter: string; namaCenter: string; hariTanggal: string; namaStaf: string },
  fileName: string,
  fileId: string
): {
  members: PendapatanMemberRow[];
  savingsRows: PendapatanSavingsRow[];
  hasReportMarkers: boolean;
} {
  let currentKelompok = '';
  let reachedTotalCenter = false;
  let hasReportMarkers = false;
  const members: PendapatanMemberRow[] = [];
  const savingsRows: PendapatanSavingsRow[] = [];

  const isIntToken = (s: string) => /^\d{1,3}$/.test(s);
  const isAmountToken = (s: string) => /^[\d.,]+$/.test(s) || s === '-';
  const isLoanCodeToken = (s: string) =>
    /^(PU|MB|AR|PRR|PPD|SAN|PM|PI|PD|KP|KL|PRT|PMP|PKP|UM|MI|KPR|PK|PS|PB|PP|PT|P\d+|[A-Z]{2,5}(?:-[A-Z0-9]{1,2})?)$/.test(
      s
    ) && !/^(NO|ID|MG|KE|RP|IDR|TOTAL|SUB|SUM)$/.test(s);

  const normCenter = normalizeCenter(metadata.noCenter);

  let carryOverMember: PageCarryOverMember | null = null;

  for (let pIdx = 0; pIdx < allPagesRows.length; pIdx++) {
    let sectionBuffer: SectionRowCandidate[] = [];

    const flushSection = (resetCarryOver = false) => {
      carryOverMember = resolvePendapatanSection(
        sectionBuffer,
        currentKelompok,
        pIdx,
        metadata,
        normCenter,
        fileName,
        fileId,
        members,
        savingsRows,
        carryOverMember
      );
      if (resetCarryOver) {
        carryOverMember = null;
      }
      sectionBuffer = [];
    };

    for (const row of allPagesRows[pIdx]) {
      const upper = row.fullText.toUpperCase();
      if (/REVIEW\s+PENDAPATAN/i.test(upper)) hasReportMarkers = true;

      const kelompokMatch = row.fullText.match(/KELOMPOK\s*[-–:]?\s*([A-Za-z0-9]+)/i);
      if (kelompokMatch && !/TOTAL\s+KELOMPOK/i.test(upper)) {
        flushSection(true);
        currentKelompok = `KELOMPOK - ${kelompokMatch[1]}`;
        hasReportMarkers = true;
        continue;
      }

      if (/TOTAL\s+CENTER/i.test(upper) || /GRAND\s+TOTAL/i.test(upper)) {
        flushSection(true);
        reachedTotalCenter = true;
        hasReportMarkers = true;
        continue;
      }
      if (reachedTotalCenter) continue;

      if (
        /TOTAL\s+KELOMPOK/i.test(upper) ||
        /SUB\s*TOTAL/i.test(upper) ||
        /^TOTAL\b/i.test(upper) ||
        /^JUMLAH\b/i.test(upper) ||
        /^(DIBUAT|DIPERIKSA|MENGETAHUI|CATATAN|KETERANGAN)\b/i.test(upper) ||
        /\bNASABAH\b/i.test(upper)
      ) {
        flushSection(!/\bNASABAH\b/i.test(upper));
        continue;
      }

      const words = row.tokens
        .slice()
        .sort((a, b) => a.x - b.x)
        .flatMap((t) => t.text.split(/\s+/))
        .filter(Boolean);

      if (words.length < 2) continue;

      let idIdx = -1;
      if (/^(?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*[-/]\s*\d{2,8}$/i.test(words[0]) || /^\d{3,8}$/.test(words[0])) {
        idIdx = 0;
      } else if (/^\d{1,3}$/.test(words[0]) && (/^\d{3,8}$/.test(words[1]) || /[-/]\d{2,8}$/.test(words[1]))) {
        idIdx = 1;
      }

      if (idIdx !== -1) {
        const noId = words[idIdx];
        const nameStartIdx = idIdx + 1;

        let matchedTripletIdx = -1;
        for (let i = nameStartIdx + 1; i <= words.length - 5; i++) {
          if (
            isIntToken(words[i]) &&
            isIntToken(words[i + 1]) &&
            isLoanCodeToken(words[i + 2].toUpperCase()) &&
            isAmountToken(words[i + 3]) &&
            isAmountToken(words[i + 4])
          ) {
            matchedTripletIdx = i;
            break;
          }
        }

        if (matchedTripletIdx === -1) {
          const firstNumAfterName = words
            .slice(nameStartIdx)
            .findIndex((w) => /^[\d.,]+$/.test(w));
          const candidateName = (
            firstNumAfterName === -1
              ? words.slice(nameStartIdx)
              : words.slice(nameStartIdx, nameStartIdx + firstNumAfterName)
          )
            .join(' ')
            .trim();
          if (candidateName && /[A-Za-z]/.test(candidateName)) {
            sectionBuffer.push({
              y: row.y,
              noId,
              namaNasabah: candidateName,
              jenis: '',
              ke: null,
              real: null,
              balance: 0,
              dept: 0,
              hasLoan: false,
              wajibDept: 0,
              sukarelaBalance: 0,
              sukarelaDept: 0,
              sukarelaWithd: 0,
              hariRayaBalance: 0,
              hariRayaDept: 0,
              hariRayaWithd: 0,
            });
          }
          continue;
        }

        const namaNasabah = words.slice(nameStartIdx, matchedTripletIdx).join(' ').trim();
        if (!namaNasabah || !/[A-Za-z]/.test(namaNasabah)) continue;

        const ke = parseInt(words[matchedTripletIdx], 10);
        const real = parseInt(words[matchedTripletIdx + 1], 10);
        const jenis = words[matchedTripletIdx + 2].toUpperCase();
        const balance = parseAmount(words[matchedTripletIdx + 4]);
        const deptRaw = words[matchedTripletIdx + 5];
        const dept = deptRaw && isAmountToken(deptRaw) ? parseAmount(deptRaw) : 0;
        const hasLoan = !(ke === 0 && real === 0 && balance === 0 && dept === 0);

        hasReportMarkers = true;
        sectionBuffer.push({
          y: row.y,
          noId,
          namaNasabah,
          jenis,
          ke,
          real,
          balance,
          dept,
          hasLoan,
          wajibDept: 0,
          sukarelaBalance: 0,
          sukarelaDept: 0,
          sukarelaWithd: 0,
          hariRayaBalance: 0,
          hariRayaDept: 0,
          hariRayaWithd: 0,
        });
      } else if (words.length >= 5) {
        const wKe = words[0];
        const wReal = words[1];
        const wJenis = words[2].toUpperCase();
        const wAmt = words[3];
        const wBal = words[4];

        if (
          isIntToken(wKe) &&
          isIntToken(wReal) &&
          isLoanCodeToken(wJenis) &&
          isAmountToken(wAmt) &&
          isAmountToken(wBal)
        ) {
          const ke = parseInt(wKe, 10);
          const real = parseInt(wReal, 10);
          const balance = parseAmount(wBal);
          const deptRaw = words[5];
          const dept = deptRaw && isAmountToken(deptRaw) ? parseAmount(deptRaw) : 0;
          if (ke === 0 && real === 0 && balance === 0 && dept === 0) continue;

          hasReportMarkers = true;
          sectionBuffer.push({
            y: row.y,
            noId: '',
            namaNasabah: '',
            jenis: wJenis,
            ke,
            real,
            balance,
            dept,
            hasLoan: true,
            wajibDept: 0,
            sukarelaBalance: 0,
            sukarelaDept: 0,
            sukarelaWithd: 0,
            hariRayaBalance: 0,
            hariRayaDept: 0,
            hariRayaWithd: 0,
          });
        }
      }
    }

    flushSection();
  }

  return { members, savingsRows, hasReportMarkers };
}

function parsePendapatanDocument(
  allPagesRows: PdfRow[][],
  fileName: string,
  fileId: string
): ParsedPendapatanFile {
  const metadata = extractHeaderMetadata(allPagesRows, fileName);
  const normCenter = normalizeCenter(metadata.noCenter);

  let activeLayout: PendapatanLayout | null = null;
  let currentKelompok = '';
  let reachedTotalCenter = false;
  let hasReportMarkers = false;
  const members: PendapatanMemberRow[] = [];
  const savingsRows: PendapatanSavingsRow[] = [];

  let carryOverMember: PageCarryOverMember | null = null;

  for (let pIdx = 0; pIdx < allPagesRows.length; pIdx++) {
    const rows = allPagesRows[pIdx];
    const pageLayout = detectPendapatanLayout(rows);
    if (pageLayout) {
      if (activeLayout) {
        activeLayout = {
          ...pageLayout,
          wajibDept: pageLayout.wajibDept ?? activeLayout.wajibDept,
          sukarelaBalance: pageLayout.sukarelaBalance ?? activeLayout.sukarelaBalance,
          sukarelaDept: pageLayout.sukarelaDept ?? activeLayout.sukarelaDept,
          sukarelaWithd: pageLayout.sukarelaWithd ?? activeLayout.sukarelaWithd,
          hariRayaBalance: pageLayout.hariRayaBalance ?? activeLayout.hariRayaBalance,
          hariRayaDept: pageLayout.hariRayaDept ?? activeLayout.hariRayaDept,
          hariRayaWithd: pageLayout.hariRayaWithd ?? activeLayout.hariRayaWithd,
        };
      } else {
        activeLayout = pageLayout;
      }
    }

    if (!activeLayout) continue;

    let sectionBuffer: SectionRowCandidate[] = [];

    const flushSection = (resetCarryOver = false) => {
      carryOverMember = resolvePendapatanSection(
        sectionBuffer,
        currentKelompok,
        pIdx,
        metadata,
        normCenter,
        fileName,
        fileId,
        members,
        savingsRows,
        carryOverMember
      );
      if (resetCarryOver) {
        carryOverMember = null;
      }
      sectionBuffer = [];
    };

    for (const row of rows) {
      if (pageLayout && row.y >= pageLayout.headerBottomY - 2) {
        continue;
      }

      const upper = row.fullText.toUpperCase();

      const kelompokMatch = row.fullText.match(/KELOMPOK\s*[-–:]?\s*([A-Za-z0-9]+)/i);
      if (kelompokMatch && !/TOTAL\s+KELOMPOK/i.test(upper)) {
        flushSection(true);
        currentKelompok = `KELOMPOK - ${kelompokMatch[1]}`;
        hasReportMarkers = true;
        continue;
      }

      if (/TOTAL\s+CENTER/i.test(upper) || /GRAND\s+TOTAL/i.test(upper)) {
        flushSection(true);
        reachedTotalCenter = true;
        hasReportMarkers = true;
        continue;
      }
      if (reachedTotalCenter) continue;

      if (
        /TOTAL\s+KELOMPOK/i.test(upper) ||
        /SUB\s*TOTAL/i.test(upper) ||
        /^TOTAL\b/i.test(upper) ||
        /^JUMLAH\b/i.test(upper) ||
        /^(DIBUAT|DIPERIKSA|MENGETAHUI|CATATAN|KETERANGAN)\b/i.test(upper) ||
        /^(NASABAH|BALANCE|DEPT|POKOK|LOANS|SIMPANAN)\b/i.test(upper)
      ) {
        flushSection(!/^(NASABAH|BALANCE|DEPT|POKOK|LOANS|SIMPANAN)\b/i.test(upper));
        continue;
      }

      const rawId = activeLayout.id
        ? getTextInColumn(row.tokens, activeLayout.id, 'left')
        : '';
      const rawNasabah = getTextInColumn(row.tokens, activeLayout.nasabah, 'left');
      const rawKe = getTextInColumn(row.tokens, activeLayout.ke, 'right');
      const rawReal = getTextInColumn(row.tokens, activeLayout.real, 'right');
      const rawJenis = activeLayout.jenis
        ? getTextInColumn(row.tokens, activeLayout.jenis, 'left')
        : '';
      const rawBalance = getTextInColumn(row.tokens, activeLayout.balance, 'right');
      const rawDept = getTextInColumn(row.tokens, activeLayout.dept, 'right');
      const rawWajibDept = activeLayout.wajibDept
        ? getNumericTextInColumn(row.tokens, activeLayout.wajibDept)
        : '';
      const rawSukarelaBalance = activeLayout.sukarelaBalance
        ? getNumericTextInColumn(row.tokens, activeLayout.sukarelaBalance)
        : '';
      const rawSukarelaDept = activeLayout.sukarelaDept
        ? getNumericTextInColumn(row.tokens, activeLayout.sukarelaDept)
        : '';
      const rawSukarelaWithd = activeLayout.sukarelaWithd
        ? getNumericTextInColumn(row.tokens, activeLayout.sukarelaWithd)
        : '';
      const rawHariRayaBalance = activeLayout.hariRayaBalance
        ? getNumericTextInColumn(row.tokens, activeLayout.hariRayaBalance)
        : '';
      const rawHariRayaDept = activeLayout.hariRayaDept
        ? getNumericTextInColumn(row.tokens, activeLayout.hariRayaDept)
        : '';
      const rawHariRayaWithd = activeLayout.hariRayaWithd
        ? getNumericTextInColumn(row.tokens, activeLayout.hariRayaWithd)
        : '';

      // Extract NO ID for the current row (if present, read rightmost digits after '-' or '/')
      let noId = '';
      const idMatch = rawId.match(/(\d{3,8})\s*$/);
      if (idMatch) {
        noId = rawId.trim();
      } else if (rawNasabah) {
        const leadingIdMatch = rawNasabah.match(/^(\d{3,8})\s+(?=[A-Za-z])/);
        if (leadingIdMatch) {
          noId = leadingIdMatch[1];
        } else {
          const leftDigits = row.tokens
            .filter((t) => t.xEnd <= activeLayout!.nasabah.xStart + 2 && /^\d{3,8}$/.test(t.text))
            .pop();
          if (leftDigits) noId = leftDigits.text;
        }
      }

      let namaNasabah = rawNasabah.replace(/^\d{1,8}\s+(?=[A-Za-z])/, '').trim();
      if (/^(TOTAL|JUMLAH|KELOMPOK|SUB\s*TOTAL)$/i.test(namaNasabah)) {
        namaNasabah = '';
      }

      let ke = parseStrictInt(rawKe);
      let real = parseStrictInt(rawReal);
      if (ke !== null && real === null) {
        const mergedKeReal = rawKe.trim().match(/^(\d{1,3})\s+(\d{1,3})$/);
        if (mergedKeReal) {
          ke = parseInt(mergedKeReal[1], 10);
          real = parseInt(mergedKeReal[2], 10);
        }
      } else if (ke === null && real !== null) {
        const mergedKeReal = rawReal.trim().match(/^(\d{1,3})\s+(\d{1,3})$/);
        if (mergedKeReal) {
          ke = parseInt(mergedKeReal[1], 10);
          real = parseInt(mergedKeReal[2], 10);
        }
      }
      const balance = parseAmount(rawBalance);
      const dept = parseAmount(rawDept);
      if (ke !== null && real === null && rawReal.trim() === '-' && (balance > 0 || dept > 0)) {
        real = 0;
      }
      const jenis = rawJenis.trim().toUpperCase();
      const wajibDept = Math.max(0, parseAmount(rawWajibDept));
      const sukarelaBalance = Math.max(0, parseAmount(rawSukarelaBalance));
      const sukarelaDept = Math.max(0, parseAmount(rawSukarelaDept));
      const sukarelaWithd = Math.abs(parseAmount(rawSukarelaWithd));
      const hariRayaBalance = Math.max(0, parseAmount(rawHariRayaBalance));
      const hariRayaDept = Math.max(0, parseAmount(rawHariRayaDept));
      const hariRayaWithd = Math.abs(parseAmount(rawHariRayaWithd));

      const hasLoan =
        ke !== null && real !== null && !(ke === 0 && real === 0 && balance === 0 && dept === 0);
      const hasSavings =
        wajibDept > 0 ||
        sukarelaBalance > 0 ||
        sukarelaDept > 0 ||
        sukarelaWithd > 0 ||
        hariRayaBalance > 0 ||
        hariRayaDept > 0 ||
        hariRayaWithd > 0;

      if (!noId && !namaNasabah && !hasLoan && !hasSavings) {
        continue;
      }

      sectionBuffer.push({
        y: row.y,
        noId,
        namaNasabah,
        jenis,
        ke,
        real,
        balance,
        dept,
        hasLoan,
        wajibDept,
        sukarelaBalance,
        sukarelaDept,
        sukarelaWithd,
        hariRayaBalance,
        hariRayaDept,
        hariRayaWithd,
      });
    }

    flushSection();
  }

  if (!activeLayout || members.length === 0) {
    const fallback = parsePendapatanFallbackRows(allPagesRows, metadata, fileName, fileId);
    if (fallback.members.length > 0 || fallback.hasReportMarkers) {
      return {
        kind: 'pendapatan',
        fileId,
        fileName,
        noCenter: metadata.noCenter,
        namaCenter: metadata.namaCenter,
        hariTanggal: metadata.hariTanggal,
        namaStaf: metadata.namaStaf,
        members: fallback.members,
        savingsRows: fallback.savingsRows,
      };
    }
  }

  if (!activeLayout && !hasReportMarkers) {
    throw new Error(
      'Struktur tabel maupun baris data nasabah REVIEW PENDAPATAN CENTER tidak ditemukan pada PDF ini.'
    );
  }

  return {
    kind: 'pendapatan',
    fileId,
    fileName,
    noCenter: metadata.noCenter,
    namaCenter: metadata.namaCenter,
    hariTanggal: metadata.hariTanggal,
    namaStaf: metadata.namaStaf,
    members,
    savingsRows,
  };
}

/* ============================================================================
 * PART 2: DETIL TRANSAKSI CENTER PARSER (Dual-Mode)
 * ============================================================================ */

function detectDetilTransaksiLayout(rows: PdfRow[]): DetilTransaksiLayout | null {
  let bestAnchorIdx = -1;
  let bestAnchorScore = 0;

  for (let i = 0; i < rows.length; i++) {
    const rowY = rows[i].y;
    const upperLine = rows[i].fullText.toUpperCase();
    if (/(?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*-\s*\d+/i.test(upperLine)) continue;
    if (/\b\d{1,3}(?:[.,]\d{3})+\b/.test(upperLine)) continue;
    if (
      /(?:CABANG|CENTER|HARI\s*\/?\s*TANGGAL|LOAN\s*OFFICER|HALAMAN|PAGE)\s*:/i.test(upperLine) ||
      /(?:DETIL|DETAIL)\s+TRANSAKSI|KOPERASI\s+MITRA\s+DHUAFA/i.test(upperLine)
    ) {
      continue;
    }

    const nearbyText = rows
      .filter((r) => Math.abs(r.y - rowY) <= 45)
      .map((r) => r.fullText.toUpperCase())
      .join(' ');

    let score = 0;
    if (/\bCLIENT\b/.test(nearbyText) || /\bID\b/.test(nearbyText)) score += 2;
    if (/\bNAMA\b/.test(nearbyText) || /\bNASABAH\b/.test(nearbyText)) score += 2;
    if (/\bPENCAIRAN\b/.test(nearbyText)) score += 3;
    if (/\bDNR\b/.test(nearbyText)) score += 3;
    if (/\bCICILAN\b/.test(nearbyText)) score += 3;
    if (/\bPOKOK\b/.test(nearbyText)) score += 2;

    // Prefer landing directly on the leaf header row containing Pencairan / Cicilan / Wajib
    if (/\bPENCAIRAN\b/.test(upperLine)) score += 2;
    if (/\bCICILAN\b/.test(upperLine)) score += 2;
    if (/\bWAJIB\b/.test(upperLine)) score += 1;
    if (/\bNAMA\b|\bCLIENT\b/.test(upperLine)) score += 1;

    if (score > bestAnchorScore) {
      bestAnchorScore = score;
      bestAnchorIdx = i;
    }
  }

  if (bestAnchorIdx === -1 || bestAnchorScore < 8) return null;

  const anchorY = rows[bestAnchorIdx].y;
  const bandRows = rows.filter((r) => r.y >= anchorY - 22 && r.y <= anchorY + 38);
  const filteredBandRows = bandRows.filter((r) => {
    const u = r.fullText.toUpperCase();
    if (/(?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*-\s*\d+/i.test(u)) return false;
    if (/^\s*(?:\d{1,3}\s+)?\d{2,5}-\d{4,8}\b/.test(u)) return false;
    if (/\b\d{1,3}(?:[.,]\d{3})+\b/.test(u)) return false;
    if (/(?:^|\s)0(?:\s|$)/.test(u)) return false;
    if (/^(?:KELOMPOK|TOTAL|SUB\s*TOTAL|JUMLAH|GRAND\s+TOTAL)\b/.test(u)) return false;
    if (/TOTAL\s+(?:CENTER|KELOMPOK)/i.test(u)) return false;
    if (
      /(?:CABANG|CENTER|HARI\s*\/?\s*TANGGAL|LOAN\s*OFFICER|HALAMAN|PAGE)\s*:/i.test(u) ||
      /(?:DETIL|DETAIL)\s+TRANSAKSI|KOPERASI\s+MITRA\s+DHUAFA/i.test(u)
    ) {
      return false;
    }
    return true;
  });

  if (filteredBandRows.length === 0) return null;

  const headerBottomY = Math.min(...filteredBandRows.map((r) => r.y));
  const dataSampleRows = rows.filter((r) => {
    if (r.y >= headerBottomY - 2) return false;
    const u = r.fullText.toUpperCase();
    if (/TOTAL\s+CENTER|GRAND\s+TOTAL|^TOTAL\b|^JUMLAH\b/i.test(u)) return false;
    return true;
  });
  const rawWords = splitBandTokensToWordCols(filteredBandRows, 1.2);

  const mergedWords: HeaderCol[] = [];
  rawWords.sort((a, b) => (Math.abs(a.y - b.y) <= 4 ? a.x - b.x : b.y - a.y));

  for (let i = 0; i < rawWords.length; i++) {
    const curr = rawWords[i];
    const next = rawWords[i + 1];
    if (
      curr.upper === 'CLIENT' &&
      next &&
      next.upper === 'ID' &&
      Math.abs(curr.y - next.y) <= 4 &&
      next.x - curr.xEnd < 18
    ) {
      const x = Math.min(curr.x, next.x);
      const xEnd = Math.max(curr.xEnd, next.xEnd);
      mergedWords.push({
        label: `${curr.label} ${next.label}`,
        upper: 'CLIENT ID',
        x,
        xEnd,
        y: curr.y,
        center: (x + xEnd) / 2,
      });
      i += 1;
    } else {
      mergedWords.push({ ...curr });
    }
  }

  const isDetilGroupWord = (u: string) =>
    /^(PINJAMAN|SIMPANAN|SIMP\.?|S\.|TAB\.?|TABUNGAN|SAVINGS?|ANGSURAN|TRANSAKSI|DETIL|DETAIL)$/.test(
      u
    );

  const rawLeafCols = mergedWords
    .filter((w) => !isDetilGroupWord(w.upper))
    .sort((a, b) => a.x - b.x);
  const leafCols = deduplicateStackedHeaders(rawLeafCols);

  const clientIdCol = leafCols.find((c) =>
    /CLIENT\s*ID|^CLIENT$|^ID$|ID\s*NASABAH|NO\.?\s*AGT/i.test(c.upper)
  );
  const namaCol = leafCols.find(
    (c) =>
      c !== clientIdCol &&
      (/^NAMA$|NAMA\s*NASABAH|CLIENT\s*NAME|NASABAH|ANGGOTA/i.test(c.upper) ||
        (/NAMA/.test(c.upper) && !/CENTER/.test(c.upper)))
  );
  const centerCol = leafCols.find((c) => /^(?:NO\.?\s*)?CENTER$/i.test(c.upper));

  const pencairanCol = leafCols.find((c) => /PENCAIRAN|CAIR/i.test(c.upper));
  const dnrCol = leafCols.find((c) => /\bDNR\b/i.test(c.upper));
  const cicilanCol = leafCols.find((c) => /CICILAN|ANGSURAN/i.test(c.upper));

  const minPokokX = cicilanCol
    ? cicilanCol.x
    : dnrCol
      ? dnrCol.x
      : pencairanCol
        ? pencairanCol.x
        : 0;
  const pokokCol = leafCols.find(
    (c) => c.x >= minPokokX && /(?:^|\s)(?:ANGS\.?\s*)?POKOK$/i.test(c.upper)
  );
  const wajibCol = leafCols.find(
    (c) =>
      c !== clientIdCol &&
      c !== namaCol &&
      c !== centerCol &&
      c !== pencairanCol &&
      c !== dnrCol &&
      c !== cicilanCol &&
      c !== pokokCol &&
      (/^(?:(?:SIMP|S)\.?\s*)?(?:WAJIB|WJB)$|^S\.?W\.?$/i.test(c.upper) ||
        /\b(?:WAJIB|WJB)\b/i.test(c.upper))
  );
  const sukarelaWithdCol = leafCols.find(
    (c) =>
      c !== clientIdCol &&
      c !== namaCol &&
      c !== centerCol &&
      c !== pencairanCol &&
      c !== dnrCol &&
      c !== cicilanCol &&
      c !== pokokCol &&
      c !== wajibCol &&
      /(?:SUKARELA|WITHD|WITHDRAW|TARIK\s*SUKARELA|TARIK\s*SS)/i.test(c.upper)
  );

  if (!clientIdCol || !namaCol || !pencairanCol || !cicilanCol) {
    return null;
  }

  const boundaries: number[] = [];
  for (let i = 0; i < leafCols.length - 1; i++) {
    let b = findDataGutterBoundary(leafCols[i], leafCols[i + 1], dataSampleRows, /NAMA|NASABAH|CLIENT/);
    if (i > 0 && b <= boundaries[i - 1] + 4) {
      b = Math.max(boundaries[i - 1] + 4, (leafCols[i].xEnd + leafCols[i + 1].x) / 2);
    }
    boundaries.push(b);
  }

  const getIntervalForCol = (target: HeaderCol, key: string): ColumnInterval => {
    const idx = leafCols.indexOf(target);
    const xStart = idx > 0 ? boundaries[idx - 1] : Math.max(0, target.x - 20);
    const xEnd = idx < leafCols.length - 1 ? boundaries[idx] : target.xEnd + 55;
    return {
      key,
      xStart,
      xEnd,
      center: target.center,
    };
  };

  const sukarelaIsNetColumn = Boolean(
    sukarelaWithdCol &&
      !/WITHD|WITHDR|WITHDRAW|TARIK|AMBIL|WD/i.test(sukarelaWithdCol.upper)
  );

  return {
    center: centerCol ? getIntervalForCol(centerCol, 'center') : null,
    clientId: getIntervalForCol(clientIdCol, 'clientId'),
    nama: getIntervalForCol(namaCol, 'nama'),
    pencairan: getIntervalForCol(pencairanCol, 'pencairan'),
    dnr: dnrCol ? getIntervalForCol(dnrCol, 'dnr') : null,
    cicilan: getIntervalForCol(cicilanCol, 'cicilan'),
    pokok: pokokCol ? getIntervalForCol(pokokCol, 'pokok') : null,
    wajib: wajibCol ? getIntervalForCol(wajibCol, 'wajib') : null,
    sukarelaWithd: sukarelaWithdCol ? getIntervalForCol(sukarelaWithdCol, 'sukarelaWithd') : null,
    sukarelaIsNetColumn,
    headerBottomY,
  };
}

function extractCenterFromClientId(clientId: string): string | null {
  const m = clientId.match(/\/(\d{1,5})\s*-\s*\d+\s*$/);
  return m ? m[1] : null;
}

const DETIL_CLIENT_ID_FULL_RE =
  /^(?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*[-/]\s*\d{2,8}$/i;
const DETIL_CLIENT_ID_SHORT_RE = /^\d{2,5}[-/]\d{3,8}$/;
const DETIL_NUM_TOKEN_RE = /^(?:\(?-?[\d.,]+-?\)?|-)$/;

function parseDetilTransaksiFallbackRows(
  allPagesRows: PdfRow[][],
  metadata: { noCenter: string; namaCenter: string; hariTanggal: string; namaStaf: string },
  fileName: string,
  fileId: string
): { rows: DetilTransaksiRow[]; hasReportMarkers: boolean } {
  const rowsOut: DetilTransaksiRow[] = [];
  let hasReportMarkers = false;
  let currentCenter = metadata.noCenter;

  let wajibNumOffset = -1;
  for (const pageRows of allPagesRows) {
    for (const row of pageRows) {
      const upper = row.fullText.toUpperCase();
      if (/\bPENCAIRAN\b/.test(upper) && /\bWAJIB\b/.test(upper)) {
        const headerWords = upper
          .split(/\s+/)
          .filter((w) => !/^(SIMPANAN|SIMP\.?|S\.|TAB\.?)$/.test(w));
        const pencIdx = headerWords.findIndex((w) => /PENCAIRAN|CAIR/.test(w));
        const wajibIdx = headerWords.findIndex((w, idx) => idx > pencIdx && /WAJIB|WJB/.test(w));
        if (pencIdx !== -1 && wajibIdx > pencIdx) {
          wajibNumOffset = wajibIdx - pencIdx;
          break;
        }
      }
    }
    if (wajibNumOffset !== -1) break;
  }

  for (const pageRows of allPagesRows) {
    for (const row of pageRows) {
      const upper = row.fullText.toUpperCase();
      if (/(?:DETIL|DETAIL)\s+TRANSAKSI/i.test(upper)) hasReportMarkers = true;

      const centerSwitch = row.fullText.match(/\b(?:No\.?\s*)?Center\s*:\s*(\d{1,5})\b/i);
      if (centerSwitch) {
        currentCenter = centerSwitch[1];
        continue;
      }

      if (
        /^(?:GRAND\s+|SUB\s*)?T\s*O\s*T\s*A\s*L\b/i.test(upper) ||
        /^JUMLAH\b/i.test(upper) ||
        /TOTAL\s+(?:CENTER|KELOMPOK|TRANSAKSI)/i.test(upper)
      ) {
        continue;
      }

      const words = row.tokens
        .slice()
        .sort((a, b) => a.x - b.x)
        .flatMap((t) => t.text.split(/\s+/))
        .filter(Boolean);

      const clientIdx = words.findIndex(
        (w) => DETIL_CLIENT_ID_FULL_RE.test(w) || DETIL_CLIENT_ID_SHORT_RE.test(w)
      );
      if (clientIdx === -1) continue;

      const clientId = words[clientIdx];
      const embeddedCenter = extractCenterFromClientId(clientId);
      const rowCenter = (currentCenter !== '-' ? currentCenter : '') || embeddedCenter || '-';

      const afterClient = words.slice(clientIdx + 1);
      const firstNumAfterIdx = afterClient.findIndex((w) => DETIL_NUM_TOKEN_RE.test(w));

      let namaNasabah = '';
      let numTokens: string[] = [];

      if (firstNumAfterIdx > 0) {
        namaNasabah = afterClient.slice(0, firstNumAfterIdx).join(' ').trim();
        numTokens = afterClient.slice(firstNumAfterIdx);
      } else {
        // Check if Nama appeared BEFORE Client ID ("No Nama ClientID Pencairan DNR Cicilan Pokok")
        const beforeClient = words.slice(0, clientIdx);
        const nameBefore = beforeClient
          .filter((w) => !/^\d{1,4}\.?$/.test(w) && /[A-Za-z]/.test(w))
          .join(' ')
          .trim();
        if (nameBefore) {
          namaNasabah = nameBefore;
          numTokens = afterClient.filter((w) => DETIL_NUM_TOKEN_RE.test(w));
        } else if (firstNumAfterIdx === -1) {
          namaNasabah = afterClient.join(' ').trim();
        }
      }

      if (!namaNasabah || !/[A-Za-z]/.test(namaNasabah)) continue;

      const pencairan = parseAmount(numTokens[0] || '0');
      const dnr = parseAmount(numTokens[1] || '0');
      const cicilan = parseAmount(numTokens[2] || '0');
      const pokok = parseAmount(numTokens[3] || '0');
      const wajib =
        wajibNumOffset > 0 && numTokens[wajibNumOffset]
          ? parseAmount(numTokens[wajibNumOffset])
          : 0;

      hasReportMarkers = true;
      rowsOut.push({
        fileId,
        fileName,
        noCenter: rowCenter,
        normCenter: normalizeCenter(rowCenter),
        clientId,
        normId: normalizeMemberId(clientId),
        namaNasabah,
        normName: normalizeName(namaNasabah),
        pencairan,
        dnr,
        cicilan,
        pokok,
        wajib: wajib !== 0 ? wajib : undefined,
      });
    }
  }

  return { rows: rowsOut, hasReportMarkers };
}

function parseDetilTransaksiDocument(
  allPagesRows: PdfRow[][],
  fileName: string,
  fileId: string
): ParsedDetilTransaksiFile {
  const metadata = extractHeaderMetadata(allPagesRows, fileName);

  let activeLayout: DetilTransaksiLayout | null = null;
  let currentCenter = metadata.noCenter;
  let hasReportMarkers = false;
  const rowsOut: DetilTransaksiRow[] = [];

  for (let pIdx = 0; pIdx < allPagesRows.length; pIdx++) {
    const rows = allPagesRows[pIdx];
    const pageLayout = detectDetilTransaksiLayout(rows);
    if (pageLayout) {
      if (activeLayout) {
        activeLayout = {
          ...pageLayout,
          wajib: pageLayout.wajib ?? activeLayout.wajib,
          sukarelaWithd: pageLayout.sukarelaWithd ?? activeLayout.sukarelaWithd,
          sukarelaIsNetColumn: pageLayout.sukarelaWithd
            ? pageLayout.sukarelaIsNetColumn
            : activeLayout.sukarelaIsNetColumn,
        };
      } else {
        activeLayout = pageLayout;
      }
    }

    if (!activeLayout) continue;

    const firstNumColX = Math.min(
      activeLayout.pencairan.xStart,
      activeLayout.dnr ? activeLayout.dnr.xStart : Infinity,
      activeLayout.cicilan.xStart
    );

    let lastRowMeta: {
      y: number;
      noCenter: string;
      clientId: string;
      namaNasabah: string;
    } | null = null;

    for (const row of rows) {
      if (pageLayout && row.y >= pageLayout.headerBottomY - 2) {
        continue;
      }

      const upper = row.fullText.toUpperCase();

      const centerSwitch = row.fullText.match(/\b(?:No\.?\s*)?Center\s*:\s*(\d{1,5})\b/i);
      if (centerSwitch) {
        currentCenter = centerSwitch[1];
        lastRowMeta = null;
        hasReportMarkers = true;
        continue;
      }

      if (
        /TOTAL\s+(?:CENTER|KELOMPOK|TRANSAKSI|KESELURUHAN)/i.test(upper) ||
        /SUB\s*TOTAL/i.test(upper) ||
        /^(?:GRAND\s+)?T\s*O\s*T\s*A\s*L\b/i.test(upper) ||
        /^JUMLAH\b/i.test(upper) ||
        /^(DIBUAT|DIPERIKSA|MENGETAHUI|CATATAN|KETERANGAN)\b/i.test(upper) ||
        /^(CLIENT|NAMA|PENCAIRAN|DNR|CICILAN|POKOK)\b/i.test(upper)
      ) {
        lastRowMeta = null;
        continue;
      }

      const rawCenter = activeLayout.center
        ? getTextInColumn(row.tokens, activeLayout.center, 'left')
        : '';
      let rawClientId = getTextInColumn(row.tokens, activeLayout.clientId, 'left');
      let rawNama = getTextInColumn(row.tokens, activeLayout.nama, 'left');

      // Recover if Client ID absorbed part of Nama or tokens straddled the Client ID / Nama gutter
      const combinedIdSplit = rawClientId.match(
        /^((?:[A-Z]{1,6}\/)?\d{2,5}\/\d{1,5}\/\d{1,5}\s*-\s*\d{4,8}|\d{2,5}-\d{4,8})\s+([A-Za-z].*)$/i
      );
      if (combinedIdSplit) {
        rawClientId = combinedIdSplit[1].trim();
        rawNama = rawNama
          ? `${combinedIdSplit[2].trim()} ${rawNama}`.trim()
          : combinedIdSplit[2].trim();
      }

      if (!rawClientId || !rawNama || !/[A-Za-z]/.test(rawNama) || !/\d/.test(rawClientId)) {
        const leftWords = row.tokens
          .filter((t) => (t.x + t.xEnd) / 2 < firstNumColX)
          .sort((a, b) => a.x - b.x)
          .flatMap((t) => t.text.split(/\s+/))
          .filter(Boolean);
        const foundClientIdx = leftWords.findIndex(
          (w) => DETIL_CLIENT_ID_FULL_RE.test(w) || DETIL_CLIENT_ID_SHORT_RE.test(w)
        );
        if (foundClientIdx !== -1) {
          rawClientId = leftWords[foundClientIdx];
          const remaining = leftWords.filter((_, idx) => idx !== foundClientIdx);
          const alphaOnly = remaining.filter((w) => /[A-Za-z]/.test(w)).join(' ').trim();
          if (alphaOnly) {
            rawNama = alphaOnly;
          }
        }
      }

      const rawPencairan = getNumericTextInColumn(row.tokens, activeLayout.pencairan);
      const rawDnr = activeLayout.dnr
        ? getNumericTextInColumn(row.tokens, activeLayout.dnr)
        : '';
      const rawCicilan = getNumericTextInColumn(row.tokens, activeLayout.cicilan);
      const rawPokok = activeLayout.pokok
        ? getNumericTextInColumn(row.tokens, activeLayout.pokok)
        : '';
      const rawWajib = activeLayout.wajib
        ? getNumericTextInColumn(row.tokens, activeLayout.wajib)
        : '';
      const rawSukarelaWithd = activeLayout.sukarelaWithd
        ? getNumericTextInColumn(row.tokens, activeLayout.sukarelaWithd)
        : '';

      const parsedPencairan = parseAmount(rawPencairan);
      const parsedDnr = parseAmount(rawDnr);
      const parsedCicilan = parseAmount(rawCicilan);
      const parsedPokok = parseAmount(rawPokok);
      const parsedWajib = rawWajib ? parseAmount(rawWajib) : 0;
      const rawSukarelaAmount = rawSukarelaWithd ? parseAmount(rawSukarelaWithd) : 0;
      const parsedSukarelaWithd = activeLayout.sukarelaIsNetColumn
        ? rawSukarelaAmount < 0
          ? Math.abs(rawSukarelaAmount)
          : 0
        : Math.abs(rawSukarelaAmount);

      const hasTransactionValue =
        parsedPencairan !== 0 ||
        parsedCicilan !== 0 ||
        parsedPokok !== 0 ||
        parsedWajib !== 0 ||
        parsedSukarelaWithd > 0;

      // Support continuation transaction rows (e.g., 2nd/3rd loan row below same customer without repeated ID/Nama)
      let isContinuationRow = false;
      if (
        (!rawClientId || !rawNama) &&
        !rawClientId &&
        !rawNama &&
        lastRowMeta &&
        lastRowMeta.y - row.y > 0 &&
        lastRowMeta.y - row.y <= 16 &&
        hasTransactionValue
      ) {
        rawClientId = lastRowMeta.clientId;
        rawNama = lastRowMeta.namaNasabah;
        isContinuationRow = true;
      }

      if (!rawClientId || !rawNama || !/[A-Za-z]/.test(rawNama)) {
        continue;
      }
      if (!/\d/.test(rawClientId)) {
        continue;
      }

      const embeddedCenter = extractCenterFromClientId(rawClientId);
      const rowCenter: string = isContinuationRow
        ? lastRowMeta!.noCenter
        : rawCenter.replace(/\D/g, '') ||
          (currentCenter !== '-' ? currentCenter : '') ||
          embeddedCenter ||
          '-';

      lastRowMeta = {
        y: row.y,
        noCenter: rowCenter,
        clientId: rawClientId,
        namaNasabah: rawNama,
      };

      hasReportMarkers = true;
      rowsOut.push({
        fileId,
        fileName,
        noCenter: rowCenter,
        normCenter: normalizeCenter(rowCenter),
        clientId: rawClientId,
        normId: normalizeMemberId(rawClientId),
        namaNasabah: rawNama,
        normName: normalizeName(rawNama),
        pencairan: parsedPencairan,
        dnr: parsedDnr,
        cicilan: parsedCicilan,
        pokok: parsedPokok,
        wajib: parsedWajib !== 0 ? parsedWajib : undefined,
        sukarelaWithd: parsedSukarelaWithd > 0 ? parsedSukarelaWithd : undefined,
      });
    }
  }

  if (!activeLayout || rowsOut.length === 0) {
    const fallback = parseDetilTransaksiFallbackRows(allPagesRows, metadata, fileName, fileId);
    if (fallback.rows.length > 0 || fallback.hasReportMarkers) {
      const resolvedCenter =
        metadata.noCenter !== '-'
          ? metadata.noCenter
          : fallback.rows[0]?.noCenter || '-';
      return {
        kind: 'detil_transaksi',
        fileId,
        fileName,
        noCenter: resolvedCenter,
        namaCenter: metadata.namaCenter,
        hariTanggal: metadata.hariTanggal,
        namaStaf: metadata.namaStaf,
        rows: fallback.rows,
      };
    }
  }

  if (!activeLayout && !hasReportMarkers) {
    throw new Error(
      'Struktur tabel DETIL TRANSAKSI CENTER (Client ID, Nama, Pencairan, DNR, Cicilan, Pokok) tidak ditemukan.'
    );
  }

  const resolvedCenter =
    metadata.noCenter !== '-' ? metadata.noCenter : rowsOut[0]?.noCenter || '-';

  return {
    kind: 'detil_transaksi',
    fileId,
    fileName,
    noCenter: resolvedCenter,
    namaCenter: metadata.namaCenter,
    hariTanggal: metadata.hariTanggal,
    namaStaf: metadata.namaStaf,
    rows: rowsOut,
  };
}

/* ============================================================================
 * PART 3: REPORT CLASSIFIER & ENTRYPOINT
 * ============================================================================ */

function classifyReport(allPagesRows: PdfRow[][], fileName: string): ReportKind | null {
  const firstPageTop = (allPagesRows[0] || [])
    .slice(0, 25)
    .map((r) => r.fullText)
    .join(' ');

  if (/detil\s+transaksi|detail\s+transaksi/i.test(firstPageTop)) {
    return 'detil_transaksi';
  }
  if (/review\s+pendapatan|pendapatan/i.test(firstPageTop)) {
    return 'pendapatan';
  }

  const allText = allPagesRows
    .flat()
    .map((r) => r.fullText)
    .join(' ');

  if (/detil\s+transaksi|detail\s+transaksi/i.test(allText)) {
    return 'detil_transaksi';
  }
  if (/pendapatan/i.test(allText)) {
    return 'pendapatan';
  }

  if (/detil[\s_\-]*transaksi|detail[\s_\-]*transaksi|^detil[_\-]/i.test(fileName)) {
    return 'detil_transaksi';
  }
  if (/pendapatan/i.test(fileName)) {
    return 'pendapatan';
  }

  return null;
}

export async function parseKomidaPdf(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string,
  expectedKind?: ReportKind
): Promise<ParsedPendapatanFile | ParsedDetilTransaksiFile> {
  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(buffer),
    verbosity: 0,
  });

  const pdf = await loadingTask.promise;

  try {
    const allPagesRows: PdfRow[][] = [];

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const textContent = await page.getTextContent();
      const rawItems = textContent.items
        .filter(
          (
            item
          ): item is {
            str: string;
            dir: string;
            transform: number[];
            width: number;
            height: number;
            fontName: string;
            hasEOL: boolean;
          } => 'str' in item && Array.isArray((item as { transform?: unknown }).transform)
        )
        .map((item) => ({
          str: item.str,
          transform: item.transform,
          width: item.width,
          height: item.height,
        }));
      const rows = groupItemsIntoRows(rawItems);
      allPagesRows.push(rows);
      page.cleanup();
    }

    const totalExtractedTokens = allPagesRows.reduce((sum, rows) => sum + rows.length, 0);
    if (totalExtractedTokens === 0) {
      throw new Error('PDF tidak memiliki lapisan teks (kemungkinan hasil scan gambar).');
    }

    const kind = classifyReport(allPagesRows, fileName);
    if (!kind || (expectedKind && kind !== expectedKind)) {
      throw new IrrelevantPdfError();
    }

    if (kind === 'detil_transaksi') {
      return parseDetilTransaksiDocument(allPagesRows, fileName, fileId);
    }

    return parsePendapatanDocument(allPagesRows, fileName, fileId);
  } finally {
    await pdf.cleanup();
    await loadingTask.destroy();
  }
}
