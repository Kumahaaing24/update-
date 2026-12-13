import type { ScheduleRow } from '../types/branch';

export function formatRupiah(num: number | null | undefined, prefix = 'Rp '): string {
  if (num === null || num === undefined || Number.isNaN(num)) return `${prefix}0`;
  const rounded = Math.round(num);
  const sign = rounded < 0 ? '-' : '';
  return `${sign}${prefix}${Math.abs(rounded).toLocaleString('id-ID')}`;
}

export function formatNumberID(num: number | null | undefined, decimals = 0): string {
  if (num === null || num === undefined || Number.isNaN(num)) return '0';
  return Number(num).toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

export function parseNumericValue(val: unknown): number {
  if (typeof val === 'number') return Number.isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === '') return 0;
  const cleaned = String(val).replace(/[^0-9.-]/g, '');
  const parsed = parseFloat(cleaned);
  return Number.isNaN(parsed) ? 0 : parsed;
}

export function formatExcelDate(val: unknown): string {
  if (!val) return '-';
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const date = new Date(Math.round((val - 25569) * 86400 * 1000));
    return date.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });
  }
  const strVal = String(val);
  const d = new Date(strVal);
  if (!Number.isNaN(d.getTime()) && strVal.length >= 8) {
    return d.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });
  }
  return strVal;
}

export function formatNowShort(): string {
  const now = new Date();
  return (
    now.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    }) +
    ', ' +
    now.toLocaleTimeString('id-ID', {
      hour: '2-digit',
      minute: '2-digit',
    })
  );
}

export function formatUploadDateTime(date: Date = new Date()): string {
  const datePart = date.toLocaleDateString('id-ID', {
    weekday: 'long',
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
  const timePart = date.toLocaleTimeString('id-ID', {
    hour: '2-digit',
    minute: '2-digit',
  });
  return `${datePart}, ${timePart} WITA`;
}

const ID_WEEKDAYS = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
];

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

const ID_MONTH_MAP: Record<string, number> = {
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
  oktober: 9,
  oct: 9,
  october: 9,
  nov: 10,
  november: 10,
  des: 11,
  desember: 11,
  dec: 11,
  december: 11,
};

export interface ParsedDateDisplayParts {
  dayName: string;
  dateLabel: string;
  searchText: string;
}

const KNOWN_WEEKDAY_PREFIX_REGEX =
  /^(?:minggu|senin|selasa|rabu|kamis|jumat|jum['’`]at|sabtu|sunday|monday|tuesday|wednesday|thursday|friday|saturday|sun|mon|tue|wed|thu|fri|sat)\s*[,/-]\s*/i;

const DATE_HEADER_HINT_REGEX =
  /\b(TANGGAL|TGL|DATE|JATUH\s*TEMPO|TGL\s*CAIR|TGL\s*TRANSAKSI|TGL\s*SELESAI|HARI\s*\/?\s*TGL|WAKTU)\b/i;

function buildCalendarDateParts(
  year: number,
  monthIdx: number,
  day: number
): ParsedDateDisplayParts | null {
  if (
    !Number.isInteger(year) ||
    !Number.isInteger(monthIdx) ||
    !Number.isInteger(day) ||
    year < 1990 ||
    year > 2100 ||
    monthIdx < 0 ||
    monthIdx > 11 ||
    day < 1 ||
    day > 31
  ) {
    return null;
  }
  const dt = new Date(Date.UTC(year, monthIdx, day));
  if (
    Number.isNaN(dt.getTime()) ||
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() !== monthIdx ||
    dt.getUTCDate() !== day
  ) {
    return null;
  }
  const dayName = ID_WEEKDAYS[dt.getUTCDay()];
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  const mmm = ID_SHORT_MONTHS[dt.getUTCMonth()];
  const dateLabel = `${dd} ${mmm} ${dt.getUTCFullYear()}`;
  return {
    dayName,
    dateLabel,
    searchText: `${dayName}, ${dateLabel}`,
  };
}

function buildLocalDateParts(dt: Date): ParsedDateDisplayParts | null {
  if (Number.isNaN(dt.getTime())) return null;
  const year = dt.getFullYear();
  if (year < 1990 || year > 2100) return null;
  const dayName = ID_WEEKDAYS[dt.getDay()];
  const dd = String(dt.getDate()).padStart(2, '0');
  const mmm = ID_SHORT_MONTHS[dt.getMonth()];
  const dateLabel = `${dd} ${mmm} ${year}`;
  return {
    dayName,
    dateLabel,
    searchText: `${dayName}, ${dateLabel}`,
  };
}

export function normalizeIndonesianWeekday(val: unknown): string {
  const s = String(val ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[’`']/g, "'")
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  if (!s || s === '-' || s === '—' || s.startsWith('=')) return '';
  const compact = s.replace(/'/g, '');
  if (
    compact.startsWith('minggu') ||
    compact.startsWith('ahad') ||
    compact === 'sun' ||
    compact.startsWith('sunday') ||
    /\b(minggu|ahad|sunday)\b/.test(compact)
  )
    return 'Minggu';
  if (
    compact.startsWith('senin') ||
    compact === 'mon' ||
    compact.startsWith('monday') ||
    /\b(senin|monday)\b/.test(compact)
  )
    return 'Senin';
  if (
    compact.startsWith('selasa') ||
    compact === 'tue' ||
    compact === 'tues' ||
    compact.startsWith('tuesday') ||
    /\b(selasa|tuesday)\b/.test(compact)
  )
    return 'Selasa';
  if (
    compact.startsWith('rabu') ||
    compact === 'wed' ||
    compact.startsWith('wednesday') ||
    /\b(rabu|wednesday)\b/.test(compact)
  )
    return 'Rabu';
  if (
    compact.startsWith('kamis') ||
    compact === 'thu' ||
    compact === 'thur' ||
    compact === 'thurs' ||
    compact.startsWith('thursday') ||
    /\b(kamis|thursday)\b/.test(compact)
  )
    return 'Kamis';
  if (
    compact.startsWith('jumat') ||
    compact === 'fri' ||
    compact.startsWith('friday') ||
    /\b(jumat|friday)\b/.test(compact)
  )
    return 'Jumat';
  if (
    compact.startsWith('sabtu') ||
    compact === 'sat' ||
    compact.startsWith('saturday') ||
    /\b(sabtu|saturday)\b/.test(compact)
  )
    return 'Sabtu';
  return '';
}

export function getTodayIndonesianWeekday(now: Date = new Date()): string {
  return ID_WEEKDAYS[now.getDay()] || '';
}

/**
 * Memeriksa apakah nilai tanggal Excel/teks cocok dengan tanggal hari ini.
 * Mendukung angka serial Excel, Date, DD/MM/YYYY, DD-MM-YYYY, DD MMM YYYY,
 * ISO YYYY-MM-DD, format hari+tanggal ("Senin, 09 Des 2026"), tanggal tanpa tahun ("09/12" / "09 Des"),
 * serta teks nama hari murni ("Senin", "Jum'at") bila tidak ada komponen tanggal.
 */
export function isExcelDateToday(
  val: unknown,
  now: Date = new Date()
): boolean {
  if (val === null || val === undefined || val === '') return false;
  const todayParts = buildLocalDateParts(now);
  if (!todayParts) return false;

  const parsed = parseAndFormatDateParts(val);
  if (parsed) {
    return parsed.dateLabel === todayParts.dateLabel;
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!raw || raw === '-' || raw === '—' || raw.startsWith('=')) return false;

  const stripped = raw.replace(KNOWN_WEEKDAY_PREFIX_REGEX, '').trim();
  const todayDay = now.getDate();
  const todayMonth = now.getMonth();

  // Tanggal tanpa tahun: DD/MM atau DD-MM atau DD.MM
  const dmNumMatch = stripped.match(/^(\d{1,2})[/.-](\d{1,2})$/);
  if (dmNumMatch) {
    const d = parseInt(dmNumMatch[1], 10);
    const m = parseInt(dmNumMatch[2], 10);
    return d === todayDay && m - 1 === todayMonth;
  }

  // Tanggal tanpa tahun dengan nama bulan: "09 Des" atau "9 Desember"
  const dmTextMatch = stripped.match(/^(\d{1,2})[\s/.-]+([A-Za-z]{3,})$/);
  if (dmTextMatch) {
    const d = parseInt(dmTextMatch[1], 10);
    const monRaw = dmTextMatch[2].toLowerCase();
    const monIdx = ID_MONTH_MAP[monRaw] ?? ID_MONTH_MAP[monRaw.slice(0, 3)];
    return monIdx !== undefined && d === todayDay && monIdx === todayMonth;
  }

  // Fallback: teks nama hari murni tanpa angka tanggal (misal "Rabu" / "Jum'at")
  if (!/\d/.test(stripped)) {
    const normalizedDay = normalizeIndonesianWeekday(raw);
    return normalizedDay !== '' && normalizedDay === todayParts.dayName;
  }

  return false;
}

/**
 * Mengubah string tanggal ISO YYYY-MM-DD (dari input date kalender) menjadi label ringkas "DD MMM YYYY" (misal "10 Des 2026").
 */
export function formatIsoDateToDisplayLabel(isoDate: string): string {
  const m = String(isoDate || '')
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const parts = buildCalendarDateParts(
    parseInt(m[1], 10),
    parseInt(m[2], 10) - 1,
    parseInt(m[3], 10)
  );
  return parts ? parts.dateLabel : '';
}

/**
 * Mengekstrak tanggal ISO YYYY-MM-DD dari nilai tanggal Excel/teks secara konsisten.
 */
export function extractExcelDateIso(val: unknown): string | null {
  const parsed = parseAndFormatDateParts(val);
  if (!parsed) return null;
  const m = parsed.dateLabel.match(/^(\d{2})\s+([A-Za-z]{3})\s+(\d{4})$/);
  if (!m) return null;
  const day = m[1];
  const monIdx = ID_SHORT_MONTHS.indexOf(m[2]);
  const year = m[3];
  if (monIdx < 0) return null;
  return `${year}-${String(monIdx + 1).padStart(2, '0')}-${day}`;
}

/**
 * Memeriksa apakah nilai tanggal Excel/teks cocok dengan tanggal kalender terpilih (format ISO YYYY-MM-DD).
 * Mendukung serial date Excel, Date, YYYY-MM-DD, DD/MM/YYYY, DD-MM-YYYY, DD MMM YYYY,
 * format hari+tanggal ("Kamis, 10 Des 2026"), maupun tanggal tanpa tahun ("10/12" / "10 Des").
 */
export function isExcelDateMatchingIso(val: unknown, isoDate: string): boolean {
  if (val === null || val === undefined || val === '') return false;
  const isoMatch = String(isoDate || '')
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!isoMatch) return false;

  const targetYear = parseInt(isoMatch[1], 10);
  const targetMonthIdx = parseInt(isoMatch[2], 10) - 1;
  const targetDay = parseInt(isoMatch[3], 10);
  const targetParts = buildCalendarDateParts(
    targetYear,
    targetMonthIdx,
    targetDay
  );
  if (!targetParts) return false;

  const parsed = parseAndFormatDateParts(val);
  if (parsed) {
    return parsed.dateLabel === targetParts.dateLabel;
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!raw || raw === '-' || raw === '—' || raw.startsWith('=')) return false;

  const stripped = raw.replace(KNOWN_WEEKDAY_PREFIX_REGEX, '').trim();

  // Tanggal tanpa tahun: DD/MM atau DD-MM atau DD.MM
  const dmNumMatch = stripped.match(/^(\d{1,2})[/.-](\d{1,2})$/);
  if (dmNumMatch) {
    const d = parseInt(dmNumMatch[1], 10);
    const m = parseInt(dmNumMatch[2], 10);
    return d === targetDay && m - 1 === targetMonthIdx;
  }

  // Tanggal tanpa tahun dengan nama bulan: "10 Des" atau "10 Desember"
  const dmTextMatch = stripped.match(/^(\d{1,2})[\s/.-]+([A-Za-z]{3,})$/);
  if (dmTextMatch) {
    const d = parseInt(dmTextMatch[1], 10);
    const monRaw = dmTextMatch[2].toLowerCase();
    const monIdx = ID_MONTH_MAP[monRaw] ?? ID_MONTH_MAP[monRaw.slice(0, 3)];
    return monIdx !== undefined && d === targetDay && monIdx === targetMonthIdx;
  }

  return false;
}

export interface ExcelYearMonthInfo {
  key: string;
  label: string;
  sortValue: number;
}

/**
 * Mengekstrak bulan & tahun (key "YYYY-MM", label "Des 2026", sortValue kronologis)
 * dari berbagai format tanggal Excel (serial date, DD/MM/YYYY, DD MMM YYYY, YYYY-MM-DD, dll).
 */
export function extractExcelYearMonth(val: unknown): ExcelYearMonthInfo | null {
  if (val === null || val === undefined || val === '') return null;

  const parsed = parseAndFormatDateParts(val);
  if (parsed) {
    const m = parsed.dateLabel.match(/^\d{2}\s+([A-Za-z]{3})\s+(\d{4})$/);
    if (m) {
      const monIdx = ID_SHORT_MONTHS.indexOf(m[1]);
      const year = parseInt(m[2], 10);
      if (monIdx >= 0 && year >= 1990 && year <= 2100) {
        return {
          key: `${year}-${String(monIdx + 1).padStart(2, '0')}`,
          label: `${ID_SHORT_MONTHS[monIdx]} ${year}`,
          sortValue: year * 12 + monIdx,
        };
      }
    }
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!raw || raw === '-' || raw === '—' || raw.startsWith('=')) return null;

  const stripped = raw.replace(KNOWN_WEEKDAY_PREFIX_REGEX, '').trim();

  // Fallback format bulan + tahun tanpa hari: "Des 2026", "Desember 2026"
  const textMy = stripped.match(/^([A-Za-z]{3,})[\s/.-]+(\d{4})$/);
  if (textMy) {
    const monRaw = textMy[1].toLowerCase();
    const monIdx = ID_MONTH_MAP[monRaw] ?? ID_MONTH_MAP[monRaw.slice(0, 3)];
    const year = parseInt(textMy[2], 10);
    if (monIdx !== undefined && year >= 1990 && year <= 2100) {
      return {
        key: `${year}-${String(monIdx + 1).padStart(2, '0')}`,
        label: `${ID_SHORT_MONTHS[monIdx]} ${year}`,
        sortValue: year * 12 + monIdx,
      };
    }
  }

  // Fallback format YYYY-MM atau MM/YYYY
  const ymMatch = stripped.match(/^(\d{4})[/-](\d{1,2})$/);
  if (ymMatch) {
    const year = parseInt(ymMatch[1], 10);
    const mon = parseInt(ymMatch[2], 10);
    if (year >= 1990 && year <= 2100 && mon >= 1 && mon <= 12) {
      return {
        key: `${year}-${String(mon).padStart(2, '0')}`,
        label: `${ID_SHORT_MONTHS[mon - 1]} ${year}`,
        sortValue: year * 12 + (mon - 1),
      };
    }
  }

  return null;
}

function parseExcelSerialToParts(serial: number): ParsedDateDisplayParts | null {
  if (!Number.isFinite(serial) || serial <= 20000 || serial >= 90000) {
    return null;
  }
  const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
  if (Number.isNaN(dt.getTime())) return null;
  return buildCalendarDateParts(
    dt.getUTCFullYear(),
    dt.getUTCMonth(),
    dt.getUTCDate()
  );
}

/**
 * Parser & formatter tanggal terpusat untuk seluruh tabel mY Branch.
 * Mendukung: angka serial Excel, objek Date, epoch ms, ISO string, DD/MM/YYYY,
 * DD-MM-YYYY, teks bulan Indonesia/Inggris (dengan atau tanpa nama hari / jam).
 * Menghasilkan { dayName: 'Senin', dateLabel: '07 Des 2026', searchText: 'Senin, 07 Des 2026' }
 * atau null jika kosong / tidak valid.
 */
export function parseAndFormatDateParts(
  val: unknown,
  fallbackWeekday?: unknown
): ParsedDateDisplayParts | null {
  if (val === null || val === undefined || val === '') return null;

  if (val instanceof Date) {
    return buildLocalDateParts(val);
  }

  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return null;
    // Epoch timestamp in milliseconds (e.g. Date.now() / Firebase timestamp ms)
    if (val > 1e11 && val < 9e12) {
      return buildLocalDateParts(new Date(val));
    }
    // Excel serial date
    return parseExcelSerialToParts(val);
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (
    !raw ||
    raw === '-' ||
    raw === '—' ||
    raw === '--' ||
    raw.toLowerCase() === 'n/a' ||
    raw.toLowerCase() === 'null' ||
    raw.toLowerCase() === 'undefined' ||
    raw.startsWith('=')
  ) {
    return null;
  }

  // Numeric Excel serial string (e.g. "45996" or "45996.5")
  if (/^\d{5}(?:\.\d+)?$/.test(raw)) {
    const parts = parseExcelSerialToParts(parseFloat(raw));
    if (parts) return parts;
  }

  // Epoch ms string (12-13 digits)
  if (/^\d{12,13}$/.test(raw)) {
    const parts = buildLocalDateParts(new Date(Number(raw)));
    if (parts) return parts;
  }

  // Strip optional leading weekday (e.g. "Senin, 07 Des 2026" or "Senin / 07-Des-2026")
  const stripped = raw.replace(KNOWN_WEEKDAY_PREFIX_REGEX, '').trim();
  if (!stripped || stripped === '-' || stripped === '—') return null;

  // Full ISO timestamp with T + timezone (e.g. "2026-12-07T09:30:00.000Z" or "+08:00")
  if (
    /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(stripped) &&
    /(?:Z|[+-]\d{2}:?\d{2})$/i.test(stripped)
  ) {
    const dt = new Date(stripped);
    const localParts = buildLocalDateParts(dt);
    if (localParts) return localParts;
  }

  // ISO date YYYY-MM-DD or YYYY/MM/DD (with optional time)
  const isoMatch = stripped.match(
    /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:[T\s].*)?$/
  );
  if (isoMatch) {
    const parts = buildCalendarDateParts(
      parseInt(isoMatch[1], 10),
      parseInt(isoMatch[2], 10) - 1,
      parseInt(isoMatch[3], 10)
    );
    if (parts) return parts;
  }

  // DD/MM/YYYY or D/M/YYYY or DD-MM-YYYY or DD.MM.YYYY (2 or 4 digit year, optional trailing time)
  const dmyMatch = stripped.match(
    /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})(?:[,\s]+.*)?$/
  );
  if (dmyMatch) {
    const p1 = parseInt(dmyMatch[1], 10);
    const p2 = parseInt(dmyMatch[2], 10);
    let year = parseInt(dmyMatch[3], 10);
    if (year < 100) year += 2000;
    if (p2 >= 1 && p2 <= 12) {
      const parts = buildCalendarDateParts(year, p2 - 1, p1);
      if (parts) return parts;
    }
    if (p1 >= 1 && p1 <= 12 && p2 >= 1 && p2 <= 31) {
      const parts = buildCalendarDateParts(year, p1 - 1, p2);
      if (parts) return parts;
    }
  }

  // Text month format: "07 Des 2026", "7 Desember 2026", "07-Des-2026", "07 Des 2026, 14.30"
  const textDmyMatch = stripped.match(
    /^(\d{1,2})[\s/.-]+([A-Za-z]{3,})[\s/.-]+(\d{2,4})(?:[,\s]+.*)?$/
  );
  if (textDmyMatch) {
    const day = parseInt(textDmyMatch[1], 10);
    const monRaw = textDmyMatch[2].toLowerCase();
    const monIdx =
      ID_MONTH_MAP[monRaw] ?? ID_MONTH_MAP[monRaw.slice(0, 3)];
    let year = parseInt(textDmyMatch[3], 10);
    if (year < 100) year += 2000;
    if (monIdx !== undefined) {
      const parts = buildCalendarDateParts(year, monIdx, day);
      if (parts) return parts;
    }
  }

  // US text month format: "Dec 07, 2026" or "December 7 2026"
  const textMdyMatch = stripped.match(
    /^([A-Za-z]{3,})\s+(\d{1,2}),?\s+(\d{2,4})(?:[,\s]+.*)?$/
  );
  if (textMdyMatch) {
    const monRaw = textMdyMatch[1].toLowerCase();
    const monIdx =
      ID_MONTH_MAP[monRaw] ?? ID_MONTH_MAP[monRaw.slice(0, 3)];
    const day = parseInt(textMdyMatch[2], 10);
    let year = parseInt(textMdyMatch[3], 10);
    if (year < 100) year += 2000;
    if (monIdx !== undefined) {
      const parts = buildCalendarDateParts(year, monIdx, day);
      if (parts) return parts;
    }
  }

  // Fallback native Date parsing only for strings that genuinely look like dates (contain 4-digit year + separator)
  if (stripped.length >= 8 && /\d{4}/.test(stripped) && /[/-\s,]/.test(stripped)) {
    const parsed = new Date(stripped);
    const localParts = buildLocalDateParts(parsed);
    if (localParts) return localParts;
  }

  // If explicit fallback weekday was supplied alongside a non-empty unparsed date text, do not fabricate invalid dates
  const explicitDay = normalizeIndonesianWeekday(fallbackWeekday);
  if (explicitDay && /\d/.test(stripped)) {
    return {
      dayName: explicitDay,
      dateLabel: stripped,
      searchText: `${explicitDay}, ${stripped}`,
    };
  }

  return null;
}

export function formatTwoLineDateSearchText(
  val: unknown,
  fallbackWeekday?: unknown
): string {
  const parts = parseAndFormatDateParts(val, fallbackWeekday);
  return parts ? parts.searchText : '';
}

/**
 * Deteksi ketat apakah suatu sel bernilai tanggal (untuk tabel Excel dinamis
 * seperti sheet BULANAN/TAHUNAN/LAIN-LAIN) tanpa salah mengenali angka nominal/jumlah biasa.
 */
export function isStrictDateLikeValue(
  val: unknown,
  headerHint?: string
): boolean {
  if (val === null || val === undefined || val === '') return false;
  if (val instanceof Date) return !Number.isNaN(val.getTime());

  const hasDateHeader = Boolean(
    headerHint && DATE_HEADER_HINT_REGEX.test(headerHint)
  );

  if (typeof val === 'number') {
    if (!hasDateHeader) return false;
    return Number.isFinite(val) && val > 20000 && val < 90000;
  }

  const raw = String(val)
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!raw || raw === '-' || raw === '—') return false;

  if (/^\d{5}(?:\.\d+)?$/.test(raw)) {
    if (!hasDateHeader) return false;
    const n = parseFloat(raw);
    return n > 20000 && n < 90000;
  }

  // Must contain a clear date separator & year pattern (not plain numbers or Rupiah)
  if (/^Rp\.?\s*[-+]?[\d.,]+$/i.test(raw) || /^[-+]?[\d.,]+%?$/.test(raw)) {
    return false;
  }

  const stripped = raw.replace(KNOWN_WEEKDAY_PREFIX_REGEX, '').trim();
  const looksStructuredDate =
    /^\d{4}[/-]\d{1,2}[/-]\d{1,2}/.test(stripped) ||
    /^\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}(?:[,\s]+.*)?$/.test(stripped) ||
    /^\d{1,2}[\s/.-]+[A-Za-z]{3,}[\s/.-]+\d{2,4}(?:[,\s]+.*)?$/.test(stripped) ||
    /^[A-Za-z]{3,}\s+\d{1,2},?\s+\d{2,4}(?:[,\s]+.*)?$/.test(stripped);

  if (!looksStructuredDate) return false;
  return parseAndFormatDateParts(raw) !== null;
}

export function formatDisplayUploadLabel(uploadedAt?: string): string {
  const raw = String(uploadedAt || '').trim();
  if (!raw) return '';

  const hasWeekday = ID_WEEKDAYS.some((day) =>
    raw.toLowerCase().startsWith(`${day.toLowerCase()},`)
  );
  if (hasWeekday) return raw;

  const match = raw.match(/(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})/);
  if (match) {
    const dayNum = parseInt(match[1], 10);
    const monKey = match[2].slice(0, 3).toLowerCase();
    const yearNum = parseInt(match[3], 10);
    const monIdx = ID_MONTH_MAP[monKey];
    if (monIdx !== undefined && !Number.isNaN(dayNum) && !Number.isNaN(yearNum)) {
      const parsed = new Date(yearNum, monIdx, dayNum);
      if (!Number.isNaN(parsed.getTime())) {
        const weekdayName = ID_WEEKDAYS[parsed.getDay()];
        return `${weekdayName}, ${raw}`;
      }
    }
  }

  return raw;
}

export function formatExcelDateWithWeekday(val: unknown): string {
  const parts = parseAndFormatDateParts(val);
  if (!parts) return '-';
  return parts.searchText;
}

export function splitExcelDateWeekdayParts(val: unknown): {
  weekday: string;
  dateText: string;
} {
  const parts = parseAndFormatDateParts(val);
  if (!parts) {
    return { weekday: '', dateText: '-' };
  }
  return {
    weekday: parts.dayName,
    dateText: parts.dateLabel,
  };
}

export function getExcelDateMonthWeek(val: unknown): number | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      return Math.min(5, Math.max(1, Math.ceil(dt.getUTCDate() / 7)));
    }
  }
  const raw = String(val).replace(/\s+/g, ' ').trim();
  if (!raw || raw === '-') return null;
  if (/^\d{5}$/.test(raw)) {
    const serial = parseInt(raw, 10);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return Math.min(5, Math.max(1, Math.ceil(dt.getUTCDate() / 7)));
      }
    }
  }
  const withoutWeekday = raw.replace(/^[A-Za-z]+,\s*/, '');
  const textMatch = withoutWeekday.match(/^(\d{1,2})\s+[A-Za-z]{3,}\s+\d{4}$/);
  if (textMatch) {
    const d = parseInt(textMatch[1], 10);
    if (d >= 1 && d <= 31) return Math.min(5, Math.ceil(d / 7));
  }
  const slashMatch = withoutWeekday.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const d = parseInt(slashMatch[1], 10);
    if (d >= 1 && d <= 31) return Math.min(5, Math.ceil(d / 7));
  }
  const isoMatch = withoutWeekday.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const d = parseInt(isoMatch[3], 10);
    if (d >= 1 && d <= 31) return Math.min(5, Math.ceil(d / 7));
  }
  const parsed = new Date(withoutWeekday);
  if (!Number.isNaN(parsed.getTime()) && withoutWeekday.length >= 8) {
    return Math.min(5, Math.max(1, Math.ceil(parsed.getDate() / 7)));
  }
  return null;
}

export function computeExcelRate(nper: number, pmt: number, pv: number): number {
  if (nper <= 0 || pv <= 0 || pmt <= 0) return 0;
  if (pmt * nper <= pv) return 0;

  let rate = 0.005;
  for (let i = 0; i < 60; i++) {
    const pow = Math.pow(1 + rate, -nper);
    const f = pv * rate - pmt * (1 - pow);
    const df = pv - pmt * nper * Math.pow(1 + rate, -nper - 1);
    if (Math.abs(df) < 1e-12) break;
    const nextRate = rate - f / df;
    if (Math.abs(nextRate - rate) < 1e-10) {
      rate = nextRate;
      break;
    }
    rate = Math.max(1e-8, nextRate);
  }
  return rate;
}

export function generateWeeklySchedule(
  principal: number,
  tenorWeeks: number,
  installmentPM: number,
  weeklyRate: number,
  swPerWeek: number
): {
  schedule: ScheduleRow[];
  sumPokok: number;
  sumMargin: number;
  sumPM: number;
  sumSW: number;
  sumTotalBayar: number;
} {
  if (principal <= 0 || tenorWeeks <= 0) {
    return {
      schedule: [],
      sumPokok: 0,
      sumMargin: 0,
      sumPM: 0,
      sumSW: 0,
      sumTotalBayar: 0,
    };
  }

  let balance = principal;
  const schedule: ScheduleRow[] = [];
  let sumPokok = 0;
  let sumMargin = 0;
  let sumPM = 0;
  let sumSW = 0;
  let sumTotalBayar = 0;

  for (let w = 1; w <= tenorWeeks; w++) {
    const startBal = balance;
    let marginWeek: number;
    let pokokWeek: number;

    if (w === tenorWeeks) {
      pokokWeek = startBal;
      marginWeek = installmentPM - pokokWeek;
    } else {
      const marginRaw = startBal * weeklyRate;
      marginWeek = Math.floor((marginRaw + 1e-9) / 100) * 100;
      pokokWeek = installmentPM - marginWeek;
      if (pokokWeek > startBal) {
        pokokWeek = startBal;
        marginWeek = installmentPM - pokokWeek;
      }
    }

    const pmWeek = pokokWeek + marginWeek;
    const totalWeek = pmWeek + swPerWeek;
    const endBal = w === tenorWeeks ? 0 : Math.max(0, startBal - pokokWeek);

    schedule.push({
      week: w,
      startBal,
      pokokWeek,
      marginWeek,
      pmWeek,
      swPerWeek,
      totalWeek,
      endBal,
    });

    sumPokok += pokokWeek;
    sumMargin += marginWeek;
    sumPM += pmWeek;
    sumSW += swPerWeek;
    sumTotalBayar += totalWeek;
    balance = endBal;
  }

  return {
    schedule,
    sumPokok,
    sumMargin,
    sumPM,
    sumSW,
    sumTotalBayar,
  };
}

/**
 * Format label Center seragam menjadi "CTR [Nomor]" (contoh: "CTR 100").
 * Menghindari duplikasi prefix jika nilai sumber sudah diawali "CTR" atau "Center".
 */
export function formatCtrLabel(rawCenter: unknown): string {
  const clean = String(rawCenter ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean || clean === '-' || clean === '—') return 'CTR -';
  const stripped = clean.replace(/^(?:center|ctr)\.?\s*[:#-]?\s*/i, '').trim();
  return `CTR ${stripped || '-'}`;
}
