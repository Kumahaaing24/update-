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
  rawTanggal: unknown;
  alasanPar: string;
}

export interface WeeklyParTrafficBucket {
  weekNumber: number;
  weekKey: string; // e.g. 'M1'
  shortLabel: string; // e.g. 'M1'
  dateRangeLabel: string; // e.g. '1–5 Des'
  fullLabel: string; // e.g. 'M1 (1–5 Des)'
  totalCases: number;
  naikCases: number;
  naikOs: number;
  naikOsSigned: number;
  turunCases: number;
  turunOs: number;
  turunOsSigned: number;
  osBerkurangCases: number;
  osBerkurangOs: number;
  osBerkurangOsSigned: number;
  netCases: number;
  netOs: number;
}

export interface WeeklyParTrafficResult {
  hasDatedRows: boolean;
  activeYear: number | null;
  activeMonthIndex: number | null;
  activeMonthLabel: string;
  totalDatedCases: number;
  undatedCases: number;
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
  if (year < 1990 || year > 2100 || monthIndex < 0 || monthIndex > 11 || day < 1 || day > 31) {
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

/**
 * Mem-parsing nilai tanggal transaksi PAR (Kolom AV).
 * Mendukung Excel serial date (angka maupun string), DD/MM/YYYY, DD-MM-YYYY,
 * YYYY-MM-DD, serta teks bulan Indonesia/Inggris (mis. "08 Des 2025").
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
  if (!raw || raw === '-' || raw === '—') return null;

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

  // Strip optional leading weekday name e.g. "Senin, 08 Des 2025"
  const withoutWeekday = raw.replace(/^[A-Za-z]+,\s*/, '');

  // ISO format YYYY-MM-DD or YYYY/MM/DD (optionally with time)
  const isoMatch = withoutWeekday.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/);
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

  // Text month format: "08 Des 2025" or "8-Dec-2025" or "8 Desember 25"
  const textMatch = withoutWeekday.match(
    /^(\d{1,2})[\s/-]+([A-Za-z]{3,})[\s/-]+(\d{2,4})/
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

  return null;
}

/**
 * Rumus kalender kerja asli berbasis awal pekan hari Senin:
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
  dateRangeLabel: string;
  fullLabel: string;
}[] {
  const daysInMonth = new Date(Date.UTC(year, monthIndex + 1, 0)).getUTCDate();
  const totalWeeks = getCalendarWorkweekNumber(year, monthIndex, daysInMonth);
  const shortMonth = ID_SHORT_MONTHS[monthIndex] || '';

  const result: {
    weekNumber: number;
    weekKey: string;
    shortLabel: string;
    dateRangeLabel: string;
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
    const weekKey = `M${weekNo}`;

    result.push({
      weekNumber: weekNo,
      weekKey,
      shortLabel: weekKey,
      dateRangeLabel,
      fullLabel: `${weekKey} (${dateRangeLabel})`,
    });
  }

  return result;
}

export function classifyParMovement(
  ketPar: string,
  totalBalance: number
): ParMovementType {
  const upper = String(ketPar || '')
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

export function buildWeeklyParTraffic(
  rows: ParTrafficInputRow[]
): WeeklyParTrafficResult {
  const parsedWithRows = rows.map((row) => ({
    row,
    parsedDate: parseParTransactionDate(row.rawTanggal),
  }));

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
      activeYear: null,
      activeMonthIndex: null,
      activeMonthLabel: '',
      totalDatedCases: 0,
      undatedCases: rows.length,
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
    naikCases: 0,
    naikOs: 0,
    naikOsSigned: 0,
    turunCases: 0,
    turunOs: 0,
    turunOsSigned: 0,
    osBerkurangCases: 0,
    osBerkurangOs: 0,
    osBerkurangOsSigned: 0,
    netCases: 0,
    netOs: 0,
  }));

  let totalDatedCases = 0;
  let undatedCases = 0;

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
      undatedCases += 1;
      return;
    }

    totalDatedCases += 1;
    bucket.totalCases += 1;
    bucket.netOs += row.totalBalance;

    const movement = classifyParMovement(row.ketPar, row.totalBalance);
    const absBal = Math.abs(row.totalBalance);

    if (movement === 'NAIK') {
      bucket.naikCases += 1;
      bucket.naikOs += absBal;
      bucket.naikOsSigned += row.totalBalance;
    } else if (movement === 'TURUN') {
      bucket.turunCases += 1;
      bucket.turunOs += absBal;
      bucket.turunOsSigned += row.totalBalance;
    } else if (movement === 'OS_BERKURANG') {
      bucket.osBerkurangCases += 1;
      bucket.osBerkurangOs += absBal;
      bucket.osBerkurangOsSigned += row.totalBalance;
    }
    bucket.netCases = bucket.naikCases - bucket.turunCases;
  });

  const activeMonthLabel = `${ID_FULL_MONTHS[activeMonth.monthIndex]} ${activeMonth.year}`;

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

  const summaryText =
    summaryParts.length > 0
      ? `Traffic PAR periode ${activeMonthLabel} (${formatNumberID(
          totalDatedCases
        )} transaksi tercatat): ${summaryParts.join('; ')}.`
      : `Traffic PAR periode ${activeMonthLabel} mencatat ${formatNumberID(
          totalDatedCases
        )} transaksi mingguan.`;

  return {
    hasDatedRows: true,
    activeYear: activeMonth.year,
    activeMonthIndex: activeMonth.monthIndex,
    activeMonthLabel,
    totalDatedCases,
    undatedCases,
    weeks: buckets,
    peakNaikWeek,
    peakRecoveryWeek,
    latestActiveWeek,
    summaryText,
  };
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
      const bestLabel = Array.from(data.labelVotes.entries()).sort(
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
    ? `Penyebab PAR paling dominan adalah ${dominant.label} sebesar ${formatNumberID(
        dominant.cases
      )} kasus (${pctFormatted}%) dengan nominal OS ${formatRupiah(
        dominant.totalOs
      )} — perlu evaluasi & pencegahan pada faktor tersebut.`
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
