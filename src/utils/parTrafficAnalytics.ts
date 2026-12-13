import type { GenericSheetRow } from '../types/branch';
import { formatNumberID, formatRupiah } from './formatters';

export interface ParsedCalendarDate {
  year: number;
  monthIndex: number; // 0-11
  day: number; // 1-31
}

export type ParMovementType = 'NAIK' | 'TURUN' | 'OS_BERKURANG' | 'OTHER';

export interface ParTrafficInputRow {
  ketPar: string;
  totalBalance: number;
  rawTotalBalance?: unknown;
  rawTanggal: unknown;
  alasanPar: string;
  officerName?: string;
}

export interface MasterWeekDefinition {
  weekNumber: number; // 1..5
  weekKey: string; // e.g. 'M1'
  shortLabel: string; // e.g. 'M1'
  label: string; // e.g. 'Minggu ke-1'
  dateRangeLabel: string; // e.g. '1–5 Des'
  fullDateRangeLabel: string; // e.g. '1–5 Des 2026'
  fullLabel: string; // e.g. 'Minggu ke-1 (1–5 Des)'
  startDate: ParsedCalendarDate;
  endDate: ParsedCalendarDate;
  startEpoch: number;
  endEpoch: number;
}

export interface WeeklyParTrafficBucket {
  weekNumber: number;
  weekKey: string; // e.g. 'M1'
  shortLabel: string; // e.g. 'M1'
  label: string; // e.g. 'Minggu ke-1'
  dateRangeLabel: string; // e.g. '1–5 Des'
  fullDateRangeLabel: string; // e.g. '1–5 Des 2026'
  fullLabel: string; // e.g. 'Minggu ke-1 (1–5 Des)'
  totalCases: number;
  totalOsAbs: number;
  naikCases: number;
  naikOs: number;
  naikOsSigned: number;
  turunCases: number;
  turunOs: number;
  turunOsSigned: number;
  osBerkurangCases: number;
  osBerkurangOs: number;
  osBerkurangOsSigned: number;
  totalPenurunanCases: number;
  totalPenurunanOs: number;
  totalPenurunanOsSigned: number;
  otherCases: number;
  netCases: number;
  netOs: number;
}

export interface WeeklyParTrafficResult {
  hasDatedRows: boolean;
  sourceMode: 'MASTER' | 'CALENDAR_FALLBACK';
  activeYear: number | null;
  activeMonthIndex: number | null;
  activeMonthLabel: string;
  totalDatedCases: number;
  undatedCases: number;
  outOfRangeCases: number;
  totalNaikCases: number;
  totalNaikOs: number;
  totalTurunCases: number;
  totalTurunOs: number;
  totalOsBerkurangCases: number;
  totalOsBerkurangOs: number;
  totalPenurunanCases: number;
  totalPenurunanOs: number;
  totalPenurunanOsSigned: number;
  totalNetCases: number;
  totalNetOs: number;
  weeks: WeeklyParTrafficBucket[];
  peakNaikWeek: WeeklyParTrafficBucket | null;
  peakRecoveryWeek: WeeklyParTrafficBucket | null;
  latestActiveWeek: WeeklyParTrafficBucket | null;
  summaryText: string;
}

export interface ParRootCauseItem {
  key: string;
  label: string;
  cases: number;
  sharePct: number;
  totalOs: number;
  netOs: number;
  naikCases: number;
  turunCases: number;
  osBerkurangCases: number;
}

export interface ParRootCauseAnalysis {
  hasData: boolean;
  totalCategorizedCases: number;
  totalRows: number;
  totalOs: number;
  items: ParRootCauseItem[];
  top3: ParRootCauseItem[];
  dominant: ParRootCauseItem | null;
  conclusionText: string;
}

const ID_SHORT_MONTHS = [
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

const ID_FULL_MONTHS = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

const MONTH_NAME_TO_INDEX: Record<string, number> = {
  jan: 0,
  januari: 0,
  january: 0,
  feb: 1,
  februari: 1,
  february: 1,
  mar: 2,
  maret: 2,
  march: 2,
  apr: 3,
  april: 3,
  mei: 4,
  may: 4,
  jun: 5,
  juni: 5,
  june: 5,
  jul: 6,
  juli: 6,
  july: 6,
  agu: 7,
  ags: 7,
  agt: 7,
  agustus: 7,
  aug: 7,
  august: 7,
  sep: 8,
  sept: 8,
  september: 8,
  okt: 9,
  oct: 9,
  oktober: 9,
  october: 9,
  nov: 10,
  november: 10,
  des: 11,
  dec: 11,
  desember: 11,
  december: 11,
};

const ROMAN_WEEK_TO_NUMBER: Record<string, number> = {
  I: 1,
  II: 2,
  III: 3,
  IV: 4,
  V: 5,
};

function makeValidCalendarDate(
  year: number,
  monthIndex: number,
  day: number
): ParsedCalendarDate | null {
  if (
    !Number.isInteger(year) ||
    !Number.isInteger(monthIndex) ||
    !Number.isInteger(day)
  ) {
    return null;
  }
  if (
    year < 1990 ||
    year > 2100 ||
    monthIndex < 0 ||
    monthIndex > 11 ||
    day < 1 ||
    day > 31
  ) {
    return null;
  }
  const dt = new Date(Date.UTC(year, monthIndex, day));
  if (
    Number.isNaN(dt.getTime()) ||
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() !== monthIndex ||
    dt.getUTCDate() !== day
  ) {
    return null;
  }
  return { year, monthIndex, day };
}

export function calendarDateToEpoch(d: ParsedCalendarDate): number {
  return Date.UTC(d.year, d.monthIndex, d.day);
}

function formatDateRangeShort(
  start: ParsedCalendarDate,
  end: ParsedCalendarDate
): string {
  const startMon = ID_SHORT_MONTHS[start.monthIndex] || '';
  const endMon = ID_SHORT_MONTHS[end.monthIndex] || '';
  if (
    start.year === end.year &&
    start.monthIndex === end.monthIndex &&
    start.day === end.day
  ) {
    return `${start.day} ${startMon}`;
  }
  if (start.year === end.year && start.monthIndex === end.monthIndex) {
    return `${start.day}–${end.day} ${startMon}`;
  }
  return `${start.day} ${startMon}–${end.day} ${endMon}`;
}

function formatDateRangeFull(
  start: ParsedCalendarDate,
  end: ParsedCalendarDate
): string {
  const startMon = ID_SHORT_MONTHS[start.monthIndex] || '';
  const endMon = ID_SHORT_MONTHS[end.monthIndex] || '';
  if (
    start.year === end.year &&
    start.monthIndex === end.monthIndex &&
    start.day === end.day
  ) {
    return `${start.day} ${startMon} ${start.year}`;
  }
  if (start.year === end.year && start.monthIndex === end.monthIndex) {
    return `${start.day}–${end.day} ${startMon} ${start.year}`;
  }
  if (start.year === end.year) {
    return `${start.day} ${startMon} – ${end.day} ${endMon} ${end.year}`;
  }
  return `${start.day} ${startMon} ${start.year} – ${end.day} ${endMon} ${end.year}`;
}

/**
 * Mem-parsing nilai tanggal transaksi PAR (Kolom AV) maupun tanggal rentang minggu di sheet MASTER (Kolom E & F).
 * Mendukung Excel serial date (angka maupun string), Date object, ISO YYYY-MM-DD(THH:mm...),
 * DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, serta teks bulan Indonesia/Inggris (mis. "08 Des 2025", "Des 8, 2025").
 */
export function parseParTransactionDate(val: unknown): ParsedCalendarDate | null {
  if (val === null || val === undefined || val === '') return null;

  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return makeValidCalendarDate(
      val.getFullYear(),
      val.getMonth(),
      val.getDate()
    );
  }

  if (typeof val === 'number' && Number.isFinite(val)) {
    if (val > 20000 && val < 90000) {
      const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return makeValidCalendarDate(
          dt.getUTCFullYear(),
          dt.getUTCMonth(),
          dt.getUTCDate()
        );
      }
    }
    return null;
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (
    !raw ||
    raw === '-' ||
    raw === '—' ||
    raw === '0' ||
    raw.startsWith('=')
  ) {
    return null;
  }

  // Numeric Excel serial string (e.g. "45996" or "45996.5")
  if (/^\d{5}(?:\.\d+)?$/.test(raw)) {
    const serial = parseFloat(raw);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return makeValidCalendarDate(
          dt.getUTCFullYear(),
          dt.getUTCMonth(),
          dt.getUTCDate()
        );
      }
    }
  }

  // Strip optional leading weekday name e.g. "Senin, 08 Des 2025" or "Jum'at / 05 Des 2026"
  const withoutWeekday = raw.replace(/^[A-Za-z']+[\s,/-]+(?=\d|[A-Za-z]{3,}\s+\d)/, '');

  // ISO format YYYY-MM-DD or YYYY/MM/DD (optionally with time e.g. T00:00:00Z)
  const isoMatch = withoutWeekday.match(/^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    return makeValidCalendarDate(
      parseInt(isoMatch[1], 10),
      parseInt(isoMatch[2], 10) - 1,
      parseInt(isoMatch[3], 10)
    );
  }

  // DD/MM/YYYY or D/M/YYYY or DD-MM-YYYY or DD.MM.YYYY (with 2 or 4 digit year)
  const dmyMatch = withoutWeekday.match(
    /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})(?:\s.*)?$/
  );
  if (dmyMatch) {
    const p1 = parseInt(dmyMatch[1], 10);
    const p2 = parseInt(dmyMatch[2], 10);
    let year = parseInt(dmyMatch[3], 10);
    if (year < 100) year += 2000;
    // Prioritize Indonesian DD/MM/YYYY; fallback to MM/DD/YYYY only if p2 > 12
    if (p2 >= 1 && p2 <= 12) {
      return makeValidCalendarDate(year, p2 - 1, p1);
    }
    if (p1 >= 1 && p1 <= 12 && p2 >= 1 && p2 <= 31) {
      return makeValidCalendarDate(year, p1 - 1, p2);
    }
  }

  // Text month format: "08 Des 2025", "8-Dec-2025", "8 Desember 25", "08 Des 2025 10:30"
  const textMatch = withoutWeekday.match(
    /^(\d{1,2})[\s/.,-]+([A-Za-z]{3,})[\s/.,-]+(\d{2,4})(?:\s.*)?$/
  );
  if (textMatch) {
    const day = parseInt(textMatch[1], 10);
    const monStr = textMatch[2].toLowerCase();
    const monIdx =
      MONTH_NAME_TO_INDEX[monStr] ?? MONTH_NAME_TO_INDEX[monStr.slice(0, 3)];
    let year = parseInt(textMatch[3], 10);
    if (year < 100) year += 2000;
    if (monIdx !== undefined) {
      return makeValidCalendarDate(year, monIdx, day);
    }
  }

  // US/Month-first text format: "Dec 08, 2025" or "Desember 8 2025"
  const mdyTextMatch = withoutWeekday.match(
    /^([A-Za-z]{3,})[\s/.,-]+(\d{1,2})[\s,/-]+(\d{2,4})(?:\s.*)?$/
  );
  if (mdyTextMatch) {
    const monStr = mdyTextMatch[1].toLowerCase();
    const monIdx =
      MONTH_NAME_TO_INDEX[monStr] ?? MONTH_NAME_TO_INDEX[monStr.slice(0, 3)];
    const day = parseInt(mdyTextMatch[2], 10);
    let year = parseInt(mdyTextMatch[3], 10);
    if (year < 100) year += 2000;
    if (monIdx !== undefined) {
      return makeValidCalendarDate(year, monIdx, day);
    }
  }

  return null;
}

/**
 * Mengidentifikasi nomor minggu (1 s.d. 5) dari label di Kolom D sheet MASTER,
 * misal "Minggu ke-1", "minggu ke 2", "Minggu 3", "M4", "Pekan 5", "Minggu I".
 */
function parseMasterWeekNumber(rawLabel: unknown): number | null {
  if (rawLabel === null || rawLabel === undefined || rawLabel === '') return null;
  if (typeof rawLabel === 'number' && Number.isInteger(rawLabel)) {
    return rawLabel >= 1 && rawLabel <= 5 ? rawLabel : null;
  }

  const text = String(rawLabel)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!text) return null;

  // Match plain "1".."5" or "ke-1".."ke-5"
  const plainMatch = text.match(/^(?:ke\s*[-.:]?\s*)?([1-5])$/i);
  if (plainMatch) {
    return parseInt(plainMatch[1], 10);
  }

  // Match "minggu ke-1", "minggu ke 1", "minggu 1", "mgg 1", "pekan 1", "week 1", "m1", "w1"
  const digitMatch = text.match(
    /^(?:(?:minggu|mgg|pekan|week)\s*(?:ke)?\s*[-.:]?\s*|[mw]\s*[-.:]?\s*)([1-5])(?:\b|$)/i
  );
  if (digitMatch) {
    return parseInt(digitMatch[1], 10);
  }

  // Match Roman numerals e.g. "Minggu ke-I", "Minggu II", "Pekan IV"
  const romanMatch = text.match(
    /^(?:minggu|mgg|pekan|week)\s*(?:ke)?\s*[-.:]?\s*(I{1,3}|IV|V)\b/i
  );
  if (romanMatch) {
    const num = ROMAN_WEEK_TO_NUMBER[romanMatch[1].toUpperCase()];
    if (num) return num;
  }

  // Fallback: any phrase containing "minggu"/"pekan"/"week" and a single digit 1..5
  if (/(?:minggu|mgg|pekan|week)/i.test(text)) {
    const anyDigit = text.match(/\b([1-5])\b/);
    if (anyDigit) {
      return parseInt(anyDigit[1], 10);
    }
  }

  return null;
}

/**
 * Membaca daftar rentang minggu (minggu ke-1 s.d. minggu ke-5) dari sheet MASTER:
 * - Kolom D (index 3): nama/definisi minggu (minggu ke-1 .. minggu ke-5)
 * - Kolom E (index 4): tanggal awal minggu
 * - Kolom F (index 5): tanggal akhir minggu
 *
 * Baris minggu yang tanggal awal atau tanggal akhirnya masih kosong / tidak valid diabaikan secara otomatis.
 */
export function extractMasterWeekDefinitions(
  masterRows?: GenericSheetRow[] | null
): MasterWeekDefinition[] {
  if (!masterRows || masterRows.length === 0) return [];

  const candidateTuples: [unknown, unknown, unknown][] = [];

  // Sertakan Row 1 (_colHeaders) bila sheet MASTER langsung dimulai dari baris 1 tanpa judul
  const firstHeaders = masterRows[0]?._colHeaders;
  if (Array.isArray(firstHeaders) && firstHeaders.length >= 6) {
    candidateTuples.push([firstHeaders[3], firstHeaders[4], firstHeaders[5]]);
  }

  for (const row of masterRows) {
    const cols = row?._cols;
    if (Array.isArray(cols) && cols.length >= 6) {
      candidateTuples.push([cols[3], cols[4], cols[5]]);
    }
  }

  const byWeekNum = new Map<number, MasterWeekDefinition>();

  for (const [rawWeekLabel, rawStart, rawEnd] of candidateTuples) {
    const weekNumber = parseMasterWeekNumber(rawWeekLabel);
    if (!weekNumber || weekNumber < 1 || weekNumber > 5) continue;
    if (byWeekNum.has(weekNumber)) continue;

    const parsedStart = parseParTransactionDate(rawStart);
    const parsedEnd = parseParTransactionDate(rawEnd);
    // Abaikan baris minggu yang tanggal awal atau tanggal akhirnya masih kosong
    if (!parsedStart || !parsedEnd) continue;

    const e1 = calendarDateToEpoch(parsedStart);
    const e2 = calendarDateToEpoch(parsedEnd);
    const startDate = e1 <= e2 ? parsedStart : parsedEnd;
    const endDate = e1 <= e2 ? parsedEnd : parsedStart;
    const startEpoch = Math.min(e1, e2);
    const endEpoch = Math.max(e1, e2);

    const weekKey = `M${weekNumber}`;
    const label = `Minggu ke-${weekNumber}`;
    const dateRangeLabel = formatDateRangeShort(startDate, endDate);
    const fullDateRangeLabel = formatDateRangeFull(startDate, endDate);

    byWeekNum.set(weekNumber, {
      weekNumber,
      weekKey,
      shortLabel: weekKey,
      label,
      dateRangeLabel,
      fullDateRangeLabel,
      fullLabel: `${label} (${dateRangeLabel})`,
      startDate,
      endDate,
      startEpoch,
      endEpoch,
    });
  }

  return Array.from(byWeekNum.values()).sort(
    (a, b) => a.weekNumber - b.weekNumber
  );
}

/**
 * Menentukan weekKey ('M1'..'M5') untuk sebuah tanggal transaksi PAR.
 * Bila definisi rentang minggu dari sheet MASTER tersedia, pencocokan dilakukan
 * berdasarkan rentang [startEpoch, endEpoch] sheet MASTER; bila belum ada,
 * otomatis fallback ke rumus kalender kerja Senin–Jumat.
 */
export function resolveParTransactionWeekKey(
  parsedDate: ParsedCalendarDate | null,
  masterWeeks?: MasterWeekDefinition[] | null
): string | null {
  if (!parsedDate) return null;

  if (masterWeeks && masterWeeks.length > 0) {
    const txEpoch = calendarDateToEpoch(parsedDate);
    const matched = masterWeeks.find(
      (w) => txEpoch >= w.startEpoch && txEpoch <= w.endEpoch
    );
    return matched ? matched.weekKey : null;
  }

  return `M${getCalendarWorkweekNumber(
    parsedDate.year,
    parsedDate.monthIndex,
    parsedDate.day
  )}`;
}

/**
 * Rumus kalender kerja asli berbasis awal pekan hari Senin (digunakan hanya sebagai fallback bila sheet MASTER belum tersedia):
 * offset = (hariTanggal1 === 0 ? 7 : hariTanggal1) - 1
 * mingguKe = Math.ceil((tanggal + offset) / 7)
 */
export function getCalendarWorkweekNumber(
  year: number,
  monthIndex: number,
  day: number
): number {
  const hariTanggal1 = new Date(Date.UTC(year, monthIndex, 1)).getUTCDay();
  const offset = (hariTanggal1 === 0 ? 7 : hariTanggal1) - 1;
  return Math.ceil((day + offset) / 7);
}

export function getMonthWorkweekDefinitions(
  year: number,
  monthIndex: number
): {
  weekNumber: number;
  weekKey: string;
  shortLabel: string;
  label: string;
  dateRangeLabel: string;
  fullDateRangeLabel: string;
  fullLabel: string;
}[] {
  const daysInMonth = new Date(Date.UTC(year, monthIndex + 1, 0)).getUTCDate();
  const totalWeeks = getCalendarWorkweekNumber(year, monthIndex, daysInMonth);
  const shortMonth = ID_SHORT_MONTHS[monthIndex] || '';

  const result: {
    weekNumber: number;
    weekKey: string;
    shortLabel: string;
    label: string;
    dateRangeLabel: string;
    fullDateRangeLabel: string;
    fullLabel: string;
  }[] = [];

  for (let weekNo = 1; weekNo <= totalWeeks; weekNo++) {
    const allDays: number[] = [];
    const workdays: number[] = [];
    for (let d = 1; d <= daysInMonth; d++) {
      if (getCalendarWorkweekNumber(year, monthIndex, d) === weekNo) {
        allDays.push(d);
        const dow = new Date(Date.UTC(year, monthIndex, d)).getUTCDay();
        if (dow >= 1 && dow <= 5) {
          workdays.push(d);
        }
      }
    }

    const spanDays = workdays.length > 0 ? workdays : allDays;
    const startDay = spanDays[0] ?? 1;
    const endDay = spanDays[spanDays.length - 1] ?? startDay;
    const dateRangeLabel =
      startDay === endDay
        ? `${startDay} ${shortMonth}`
        : `${startDay}–${endDay} ${shortMonth}`;
    const fullDateRangeLabel = `${dateRangeLabel} ${year}`;
    const weekKey = `M${weekNo}`;
    const label = `Minggu ke-${weekNo}`;

    result.push({
      weekNumber: weekNo,
      weekKey,
      shortLabel: weekKey,
      label,
      dateRangeLabel,
      fullDateRangeLabel,
      fullLabel: `${label} (${dateRangeLabel})`,
    });
  }

  return result;
}

/**
 * Normalisasi nama staf (Kolom AM) dengan trim + collapse spasi + case-insensitive key
 * agar variasi penulisan seperti "Dahlia" dan "DAHLIA" selalu digabung menjadi satu staf.
 */
export function normalizeParStaffKey(rawName: unknown): string {
  const cleaned = String(rawName ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || cleaned === '-' || cleaned === '—') return '';
  return cleaned.toUpperCase();
}

export function formatCanonicalParStaffName(rawName: unknown): string {
  const cleaned = String(rawName ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || cleaned === '-' || cleaned === '—') return '-';
  // Jika seluruh huruf kapital atau seluruh huruf kecil, rapikan ke Title Case agar konsisten
  if (cleaned === cleaned.toUpperCase() || cleaned === cleaned.toLowerCase()) {
    return cleaned
      .toLowerCase()
      .replace(/(^|[\s./-])([a-z])/g, (_, sep: string, ch: string) => sep + ch.toUpperCase());
  }
  return cleaned;
}

export function isEmptyParKeterangan(ketPar: unknown): boolean {
  const cleaned = String(ketPar ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return (
    !cleaned ||
    cleaned === '-' ||
    cleaned === '—' ||
    cleaned === '--' ||
    cleaned === '0'
  );
}

export function isEmptyParNominal(rawVal: unknown): boolean {
  if (rawVal === null || rawVal === undefined) return true;
  if (typeof rawVal === 'number') return !Number.isFinite(rawVal);
  const text = String(rawVal)
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2212\u2013\u2014]/g, '-')
    .trim();
  if (!text || text === '-' || text === '--' || text.startsWith('=')) {
    return true;
  }
  return !/\d/.test(text);
}

/**
 * Memastikan baris transaksi PAR memiliki keterangan PAR (Kolom AJ) dan nominal (Kolom AI) yang valid.
 * Baris dengan nominal kosong atau keterangan kosong diabaikan secara konsisten.
 */
export function hasValidParChangeRow(
  ketPar: unknown,
  rawTotalBalance?: unknown,
  fallbackBalance?: number
): boolean {
  if (isEmptyParKeterangan(ketPar)) return false;
  if (rawTotalBalance !== undefined) {
    if (isEmptyParNominal(rawTotalBalance)) return false;
  } else if (
    fallbackBalance === undefined ||
    !Number.isFinite(fallbackBalance)
  ) {
    return false;
  }
  return true;
}

export function classifyParMovement(
  ketPar: string,
  totalBalance: number
): ParMovementType {
  if (isEmptyParKeterangan(ketPar)) {
    return 'OTHER';
  }
  const upper = String(ketPar || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();

  if (
    upper.includes('OS BERKURANG') ||
    upper.includes('BERKURANG') ||
    upper.includes('ANGSUR') ||
    upper.includes('BAYAR SEBAGIAN')
  ) {
    return 'OS_BERKURANG';
  }
  if (
    upper.includes('TURUN') ||
    upper.includes('SELESAI') ||
    upper.includes('LUNAS')
  ) {
    return 'TURUN';
  }
  if (upper.includes('NAIK') || upper.includes('BARU')) {
    return 'NAIK';
  }
  if (totalBalance > 0) return 'NAIK';
  if (totalBalance < 0) return 'OS_BERKURANG';
  return 'OTHER';
}

/**
 * Mem-parsing nilai nominal Kolom AI secara aman (angka Excel, format negatif "-1.500.000",
 * format akuntansi "(1.500.000)", maupun angka berkoma) agar besaran Math.abs(nominal) selalu akurat.
 */
export function parseParSignedAmount(
  rawVal: unknown,
  fallbackNumber: number
): number {
  if (typeof rawVal === 'number') {
    return Number.isFinite(rawVal) ? rawVal : 0;
  }
  if (rawVal === null || rawVal === undefined || rawVal === '') {
    return Number.isFinite(fallbackNumber) ? fallbackNumber : 0;
  }

  const text = String(rawVal)
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2212\u2013\u2014]/g, '-')
    .trim();
  if (!text || text === '-') return 0;

  const isAccountingNeg = /^\(.*\)$/.test(text);
  const hasLeadingMinus =
    /(?:^|\s)-\s*(?:rp\.?\s*)?\d/i.test(text) || /^rp\.?\s*-/i.test(text);
  const isNeg = isAccountingNeg || hasLeadingMinus;

  let digitsPart = text.replace(/[^\d.,]/g, '');
  if (!digitsPart) {
    return Number.isFinite(fallbackNumber) ? fallbackNumber : 0;
  }

  // Handle Indonesian thousands dots (e.g. "1.500.000" or "1.500.000,50") vs US commas ("1,500,000.50")
  if (digitsPart.includes('.') && digitsPart.includes(',')) {
    if (digitsPart.lastIndexOf(',') > digitsPart.lastIndexOf('.')) {
      digitsPart = digitsPart.replace(/\./g, '').replace(',', '.');
    } else {
      digitsPart = digitsPart.replace(/,/g, '');
    }
  } else if (digitsPart.includes('.')) {
    // Multiple dots or dot followed by exactly 3 digits -> thousands separator
    if ((digitsPart.match(/\./g) || []).length > 1 || /\.\d{3}$/.test(digitsPart)) {
      digitsPart = digitsPart.replace(/\./g, '');
    }
  } else if (digitsPart.includes(',')) {
    if ((digitsPart.match(/,/g) || []).length > 1 || /,\d{3}$/.test(digitsPart)) {
      digitsPart = digitsPart.replace(/,/g, '');
    } else {
      digitsPart = digitsPart.replace(',', '.');
    }
  }

  const parsed = parseFloat(digitsPart);
  if (!Number.isFinite(parsed)) {
    return Number.isFinite(fallbackNumber) ? fallbackNumber : 0;
  }
  return isNeg ? -Math.abs(parsed) : Math.abs(parsed);
}

function accumulateRowIntoBucket(
  bucket: WeeklyParTrafficBucket,
  row: ParTrafficInputRow
): void {
  const signedBal =
    row.rawTotalBalance !== undefined
      ? parseParSignedAmount(row.rawTotalBalance, row.totalBalance)
      : Number.isFinite(row.totalBalance)
      ? row.totalBalance
      : 0;
  const absBal = Math.abs(signedBal);

  bucket.totalCases += 1;
  bucket.totalOsAbs += absBal;
  bucket.netOs += signedBal;

  const movement = classifyParMovement(row.ketPar, signedBal);
  if (movement === 'NAIK') {
    bucket.naikCases += 1;
    bucket.naikOs += absBal;
    bucket.naikOsSigned += signedBal;
  } else if (movement === 'TURUN') {
    bucket.turunCases += 1;
    bucket.turunOs += absBal;
    bucket.turunOsSigned += signedBal;
  } else if (movement === 'OS_BERKURANG') {
    bucket.osBerkurangCases += 1;
    bucket.osBerkurangOs += absBal;
    bucket.osBerkurangOsSigned += signedBal;
  } else {
    bucket.otherCases += 1;
  }

  bucket.totalPenurunanCases = bucket.turunCases + bucket.osBerkurangCases;
  bucket.totalPenurunanOs = bucket.turunOs + bucket.osBerkurangOs;
  bucket.totalPenurunanOsSigned =
    bucket.turunOsSigned + bucket.osBerkurangOsSigned;
  bucket.netCases = bucket.naikCases - bucket.turunCases;
}

function finalizeTrafficSummary(params: {
  sourceMode: 'MASTER' | 'CALENDAR_FALLBACK';
  activeYear: number | null;
  activeMonthIndex: number | null;
  activeMonthLabel: string;
  totalDatedCases: number;
  undatedCases: number;
  outOfRangeCases: number;
  buckets: WeeklyParTrafficBucket[];
}): WeeklyParTrafficResult {
  const {
    sourceMode,
    activeYear,
    activeMonthIndex,
    activeMonthLabel,
    totalDatedCases,
    undatedCases,
    outOfRangeCases,
    buckets,
  } = params;

  const naikCandidates = buckets.filter((b) => b.naikCases > 0 || b.naikOs > 0);
  const peakNaikWeek =
    naikCandidates.length > 0
      ? [...naikCandidates].sort((a, b) => {
          if (b.naikCases !== a.naikCases) return b.naikCases - a.naikCases;
          return b.naikOs - a.naikOs;
        })[0]
      : null;

  const recoveryCandidates = buckets.filter(
    (b) => b.turunCases + b.osBerkurangCases > 0
  );
  const peakRecoveryWeek =
    recoveryCandidates.length > 0
      ? [...recoveryCandidates].sort((a, b) => {
          const scoreB = b.turunCases + b.osBerkurangCases;
          const scoreA = a.turunCases + a.osBerkurangCases;
          if (scoreB !== scoreA) return scoreB - scoreA;
          return b.turunOs + b.osBerkurangOs - (a.turunOs + a.osBerkurangOs);
        })[0]
      : null;

  const activeWeeks = buckets.filter((b) => b.totalCases > 0);
  const latestActiveWeek =
    activeWeeks.length > 0 ? activeWeeks[activeWeeks.length - 1] : null;

  const summaryParts: string[] = [];
  if (peakNaikWeek) {
    summaryParts.push(
      `lonjakan Naik PAR tertinggi terjadi pada ${peakNaikWeek.fullLabel} (${formatNumberID(
        peakNaikWeek.naikCases
      )} kasus · ${formatRupiah(peakNaikWeek.naikOs)})`
    );
  }
  if (peakRecoveryWeek) {
    summaryParts.push(
      `pemulihan terbaik (Turun PAR & OS Berkurang) pada ${peakRecoveryWeek.fullLabel} (${formatNumberID(
        peakRecoveryWeek.turunCases + peakRecoveryWeek.osBerkurangCases
      )} kasus · ${formatRupiah(
        peakRecoveryWeek.turunOs + peakRecoveryWeek.osBerkurangOs
      )})`
    );
  }

  const totalNaikCases = buckets.reduce((s, b) => s + b.naikCases, 0);
  const totalNaikOs = buckets.reduce((s, b) => s + b.naikOs, 0);
  const totalTurunCases = buckets.reduce((s, b) => s + b.turunCases, 0);
  const totalTurunOs = buckets.reduce((s, b) => s + b.turunOs, 0);
  const totalOsBerkurangCases = buckets.reduce(
    (s, b) => s + b.osBerkurangCases,
    0
  );
  const totalOsBerkurangOs = buckets.reduce((s, b) => s + b.osBerkurangOs, 0);
  const totalPenurunanCases = totalTurunCases + totalOsBerkurangCases;
  const totalPenurunanOs = totalTurunOs + totalOsBerkurangOs;
  const totalPenurunanOsSigned = buckets.reduce(
    (s, b) => s + b.totalPenurunanOsSigned,
    0
  );
  const totalNetCases = totalNaikCases - totalTurunCases;
  const totalNetOs = buckets.reduce((s, b) => s + b.netOs, 0);

  const periodDesc = activeMonthLabel ? `periode ${activeMonthLabel}` : 'periode berjalan';
  const summaryText =
    summaryParts.length > 0
      ? `Traffic PAR ${periodDesc} (${formatNumberID(
          totalDatedCases
        )} transaksi · Naik Kotor ${formatRupiah(totalNaikOs)}, Penurunan ${formatRupiah(
          totalPenurunanOs === 0 ? 0 : -totalPenurunanOs
        )}, Net ${totalNetOs > 0 ? '+' : ''}${formatRupiah(totalNetOs)}): ${summaryParts.join('; ')}.`
      : totalDatedCases > 0
      ? `Traffic PAR ${periodDesc} mencatat ${formatNumberID(
          totalDatedCases
        )} transaksi mingguan (Net ${totalNetOs > 0 ? '+' : ''}${formatRupiah(totalNetOs)}).`
      : `Belum ada transaksi PAR yang masuk dalam rentang minggu ${periodDesc}.`;

  return {
    hasDatedRows: buckets.length > 0,
    sourceMode,
    activeYear,
    activeMonthIndex,
    activeMonthLabel,
    totalDatedCases,
    undatedCases,
    outOfRangeCases,
    totalNaikCases,
    totalNaikOs,
    totalTurunCases,
    totalTurunOs,
    totalOsBerkurangCases,
    totalOsBerkurangOs,
    totalPenurunanCases,
    totalPenurunanOs,
    totalPenurunanOsSigned,
    totalNetCases,
    totalNetOs,
    weeks: buckets,
    peakNaikWeek,
    peakRecoveryWeek,
    latestActiveWeek,
    summaryText,
  };
}

function buildMasterPeriodLabel(masterWeeks: MasterWeekDefinition[]): {
  activeYear: number | null;
  activeMonthIndex: number | null;
  activeMonthLabel: string;
} {
  if (masterWeeks.length === 0) {
    return { activeYear: null, activeMonthIndex: null, activeMonthLabel: '' };
  }

  // Hitung bulan dominan berdasarkan tanggal awal & akhir minggu
  const monthVotes = new Map<
    string,
    { year: number; monthIndex: number; count: number }
  >();
  masterWeeks.forEach((w) => {
    [w.startDate, w.endDate].forEach((d) => {
      const k = `${d.year}-${String(d.monthIndex).padStart(2, '0')}`;
      const existing = monthVotes.get(k);
      if (existing) existing.count += 1;
      else monthVotes.set(k, { year: d.year, monthIndex: d.monthIndex, count: 1 });
    });
  });

  const dominant = Array.from(monthVotes.values()).sort((a, b) => {
    if (b.count !== a.count) return b.count - a.count;
    if (b.year !== a.year) return b.year - a.year;
    return b.monthIndex - a.monthIndex;
  })[0];

  const first = masterWeeks[0].startDate;
  const last = masterWeeks[masterWeeks.length - 1].endDate;

  let activeMonthLabel: string;
  if (first.year === last.year && first.monthIndex === last.monthIndex) {
    activeMonthLabel = `${ID_FULL_MONTHS[first.monthIndex]} ${first.year}`;
  } else if (first.year === last.year) {
    activeMonthLabel = `${ID_SHORT_MONTHS[first.monthIndex]}–${ID_SHORT_MONTHS[last.monthIndex]} ${last.year}`;
  } else {
    activeMonthLabel = `${ID_SHORT_MONTHS[first.monthIndex]} ${first.year} – ${ID_SHORT_MONTHS[last.monthIndex]} ${last.year}`;
  }

  return {
    activeYear: dominant?.year ?? first.year,
    activeMonthIndex: dominant?.monthIndex ?? first.monthIndex,
    activeMonthLabel,
  };
}

export function buildWeeklyParTraffic(
  rows: ParTrafficInputRow[],
  masterRows?: GenericSheetRow[] | null
): WeeklyParTrafficResult {
  // Abaikan baris transaksi yang nominal (Kolom AI) atau keterangan PAR (Kolom AJ)-nya kosong
  const validRows = rows.filter((row) =>
    hasValidParChangeRow(row.ketPar, row.rawTotalBalance, row.totalBalance)
  );

  const parsedWithRows = validRows.map((row) => ({
    row,
    parsedDate: parseParTransactionDate(row.rawTanggal),
  }));

  // 1. Prioritas Utama: Gunakan rentang minggu dari sheet MASTER (Kolom D, E, F)
  const masterWeeks = extractMasterWeekDefinitions(masterRows);
  if (masterWeeks.length > 0) {
    const buckets: WeeklyParTrafficBucket[] = masterWeeks.map((def) => ({
      weekNumber: def.weekNumber,
      weekKey: def.weekKey,
      shortLabel: def.shortLabel,
      label: def.label,
      dateRangeLabel: def.dateRangeLabel,
      fullDateRangeLabel: def.fullDateRangeLabel,
      fullLabel: def.fullLabel,
      totalCases: 0,
      totalOsAbs: 0,
      naikCases: 0,
      naikOs: 0,
      naikOsSigned: 0,
      turunCases: 0,
      turunOs: 0,
      turunOsSigned: 0,
      osBerkurangCases: 0,
      osBerkurangOs: 0,
      osBerkurangOsSigned: 0,
      totalPenurunanCases: 0,
      totalPenurunanOs: 0,
      totalPenurunanOsSigned: 0,
      otherCases: 0,
      netCases: 0,
      netOs: 0,
    }));

    let totalDatedCases = 0;
    let undatedCases = 0;
    let outOfRangeCases = 0;

    parsedWithRows.forEach(({ row, parsedDate }) => {
      if (!parsedDate) {
        undatedCases += 1;
        return;
      }

      const txEpoch = calendarDateToEpoch(parsedDate);
      const matchedIdx = masterWeeks.findIndex(
        (w) => txEpoch >= w.startEpoch && txEpoch <= w.endEpoch
      );
      if (matchedIdx < 0) {
        outOfRangeCases += 1;
        return;
      }

      totalDatedCases += 1;
      accumulateRowIntoBucket(buckets[matchedIdx], row);
    });

    const periodInfo = buildMasterPeriodLabel(masterWeeks);

    return finalizeTrafficSummary({
      sourceMode: 'MASTER',
      activeYear: periodInfo.activeYear,
      activeMonthIndex: periodInfo.activeMonthIndex,
      activeMonthLabel: periodInfo.activeMonthLabel,
      totalDatedCases,
      undatedCases,
      outOfRangeCases,
      buckets,
    });
  }

  // 2. Fallback: Kalender kerja Senin–Jumat bila sheet MASTER belum tersedia / kosong
  const monthCounts = new Map<
    string,
    { year: number; monthIndex: number; count: number }
  >();

  parsedWithRows.forEach(({ parsedDate }) => {
    if (!parsedDate) return;
    const key = `${parsedDate.year}-${String(parsedDate.monthIndex).padStart(2, '0')}`;
    const existing = monthCounts.get(key);
    if (existing) {
      existing.count += 1;
    } else {
      monthCounts.set(key, {
        year: parsedDate.year,
        monthIndex: parsedDate.monthIndex,
        count: 1,
      });
    }
  });

  if (monthCounts.size === 0) {
    return {
      hasDatedRows: false,
      sourceMode: 'CALENDAR_FALLBACK',
      activeYear: null,
      activeMonthIndex: null,
      activeMonthLabel: '',
      totalDatedCases: 0,
      undatedCases: validRows.length,
      outOfRangeCases: 0,
      totalNaikCases: 0,
      totalNaikOs: 0,
      totalTurunCases: 0,
      totalTurunOs: 0,
      totalOsBerkurangCases: 0,
      totalOsBerkurangOs: 0,
      totalPenurunanCases: 0,
      totalPenurunanOs: 0,
      totalPenurunanOsSigned: 0,
      totalNetCases: 0,
      totalNetOs: 0,
      weeks: [],
      peakNaikWeek: null,
      peakRecoveryWeek: null,
      latestActiveWeek: null,
      summaryText:
        'Belum ada data tanggal transaksi PAR yang tercatat untuk membentuk grafik mingguan.',
    };
  }

  // Pick dominant active month (tie-breaking by most recent year-month)
  const activeMonth = Array.from(monthCounts.values()).sort((a, b) => {
    if (b.count !== a.count) return b.count - a.count;
    if (b.year !== a.year) return b.year - a.year;
    return b.monthIndex - a.monthIndex;
  })[0];

  const weekDefs = getMonthWorkweekDefinitions(
    activeMonth.year,
    activeMonth.monthIndex
  );

  const buckets: WeeklyParTrafficBucket[] = weekDefs.map((def) => ({
    ...def,
    totalCases: 0,
    totalOsAbs: 0,
    naikCases: 0,
    naikOs: 0,
    naikOsSigned: 0,
    turunCases: 0,
    turunOs: 0,
    turunOsSigned: 0,
    osBerkurangCases: 0,
    osBerkurangOs: 0,
    osBerkurangOsSigned: 0,
    totalPenurunanCases: 0,
    totalPenurunanOs: 0,
    totalPenurunanOsSigned: 0,
    otherCases: 0,
    netCases: 0,
    netOs: 0,
  }));

  let totalDatedCases = 0;
  let undatedCases = 0;
  let outOfRangeCases = 0;

  parsedWithRows.forEach(({ row, parsedDate }) => {
    if (!parsedDate) {
      undatedCases += 1;
      return;
    }

    const weekNo = getCalendarWorkweekNumber(
      parsedDate.year,
      parsedDate.monthIndex,
      parsedDate.day
    );
    const bucket = buckets[weekNo - 1];
    if (!bucket) {
      outOfRangeCases += 1;
      return;
    }

    totalDatedCases += 1;
    accumulateRowIntoBucket(bucket, row);
  });

  const activeMonthLabel = `${ID_FULL_MONTHS[activeMonth.monthIndex]} ${activeMonth.year}`;

  return finalizeTrafficSummary({
    sourceMode: 'CALENDAR_FALLBACK',
    activeYear: activeMonth.year,
    activeMonthIndex: activeMonth.monthIndex,
    activeMonthLabel,
    totalDatedCases,
    undatedCases,
    outOfRangeCases,
    buckets,
  });
}

function isEmptyReason(val: string): boolean {
  const s = val.replace(/\s+/g, ' ').trim().toLowerCase();
  return (
    !s ||
    s === '-' ||
    s === '—' ||
    s === '--' ||
    s === '0' ||
    s === 'nihil' ||
    s === 'tidak ada' ||
    s === 'none' ||
    s === 'n/a'
  );
}

function formatDisplayReason(raw: string): string {
  const cleaned = raw.replace(/\s+/g, ' ').trim();
  if (!cleaned) return '';
  // If all lowercase or all uppercase, format cleanly with Sentence case / Title words preserved
  if (cleaned === cleaned.toLowerCase() || cleaned === cleaned.toUpperCase()) {
    return cleaned.charAt(0).toUpperCase() + cleaned.slice(1).toLowerCase();
  }
  return cleaned;
}

export function buildParRootCauseAnalysis(
  rows: ParTrafficInputRow[]
): ParRootCauseAnalysis {
  const groupMap = new Map<
    string,
    {
      labelVotes: Map<string, number>;
      cases: number;
      totalOs: number;
      netOs: number;
      naikCases: number;
      turunCases: number;
      osBerkurangCases: number;
    }
  >();

  let totalCategorizedCases = 0;
  let totalOs = 0;

  rows.forEach((row) => {
    const cleaned = String(row.alasanPar || '')
      .replace(/\s+/g, ' ')
      .trim();
    if (isEmptyReason(cleaned)) return;

    const normKey = cleaned.toLowerCase();
    const absOs = Math.abs(row.totalBalance);
    const movement = classifyParMovement(row.ketPar, row.totalBalance);

    totalCategorizedCases += 1;
    totalOs += absOs;

    let entry = groupMap.get(normKey);
    if (!entry) {
      entry = {
        labelVotes: new Map<string, number>(),
        cases: 0,
        totalOs: 0,
        netOs: 0,
        naikCases: 0,
        turunCases: 0,
        osBerkurangCases: 0,
      };
      groupMap.set(normKey, entry);
    }

    const displayCandidate = formatDisplayReason(cleaned);
    entry.labelVotes.set(
      displayCandidate,
      (entry.labelVotes.get(displayCandidate) || 0) + 1
    );
    entry.cases += 1;
    entry.totalOs += absOs;
    entry.netOs += row.totalBalance;
    if (movement === 'NAIK') entry.naikCases += 1;
    else if (movement === 'TURUN') entry.turunCases += 1;
    else if (movement === 'OS_BERKURANG') entry.osBerkurangCases += 1;
  });

  if (totalCategorizedCases === 0) {
    return {
      hasData: false,
      totalCategorizedCases: 0,
      totalRows: rows.length,
      totalOs: 0,
      items: [],
      top3: [],
      dominant: null,
      conclusionText:
        'Belum ada catatan alasan PAR yang tercatat untuk cakupan ini.',
    };
  }

  const items: ParRootCauseItem[] = Array.from(groupMap.entries())
    .map(([key, data]) => {
      const bestLabel =
        Array.from(data.labelVotes.entries()).sort(
          (a, b) => b[1] - a[1]
        )[0]?.[0] || key;

      return {
        key,
        label: bestLabel,
        cases: data.cases,
        sharePct: (data.cases / totalCategorizedCases) * 100,
        totalOs: data.totalOs,
        netOs: data.netOs,
        naikCases: data.naikCases,
        turunCases: data.turunCases,
        osBerkurangCases: data.osBerkurangCases,
      };
    })
    .sort((a, b) => {
      if (b.cases !== a.cases) return b.cases - a.cases;
      return b.totalOs - a.totalOs;
    });

  const dominant = items[0] || null;
  const pctFormatted = dominant
    ? dominant.sharePct.toFixed(1).replace('.', ',')
    : '0';

  const conclusionText = dominant
    ? `Alasan PAR terbanyak saat ini: ${dominant.label} (${formatNumberID(
        dominant.cases
      )} kasus / ${pctFormatted}% · OS ${formatRupiah(
        dominant.totalOs
      )}). Yuk fokus benahi faktor ini langsung di lapangan!`
    : '';

  return {
    hasData: true,
    totalCategorizedCases,
    totalRows: rows.length,
    totalOs,
    items,
    top3: items.slice(0, 3),
    dominant,
    conclusionText,
  };
}
