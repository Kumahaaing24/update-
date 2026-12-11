import type { StaffTargetReport, TargetWeekSlot } from '../types/branch';

export type TargetWeekFilterValue = 'ALL' | TargetWeekSlot;
export type TargetDatePresetValue =
  | 'ALL'
  | 'THIS_WEEK'
  | 'LAST_WEEK'
  | 'CUSTOM_DATE';

export const TARGET_WEEK_SLOTS: TargetWeekSlot[] = [1, 2, 3, 4, 5];

const WEEKDAYS_ID = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
] as const;

const SHORT_MONTHS_ID = [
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
] as const;

const MONTH_NAME_TO_INDEX: Record<string, number> = {
  jan: 0,
  januari: 0,
  feb: 1,
  februari: 1,
  mar: 2,
  maret: 2,
  apr: 3,
  april: 3,
  mei: 4,
  may: 4,
  jun: 5,
  juni: 5,
  jul: 6,
  juli: 6,
  agu: 7,
  agt: 7,
  agustus: 7,
  aug: 7,
  sep: 8,
  sept: 8,
  september: 8,
  okt: 9,
  oct: 9,
  oktober: 9,
  nov: 10,
  november: 10,
  des: 11,
  dec: 11,
  desember: 11,
};

export interface WorkweekSlotInfo {
  slot: TargetWeekSlot;
  label: string;
  shortLabel: string;
  monthKey: string;
  mondayDate: Date;
  fridayDate: Date;
  sundayEndDate: Date;
  mondayKey: string;
  fridayKey: string;
  rangeLabel: string;
  compactRange: string;
  isCurrentWeek: boolean;
  hasWorkdayInMonth: boolean;
}

export interface MonFriPresetRange {
  mondayDate: Date;
  fridayDate: Date;
  sundayEndDate: Date;
  mondayKey: string;
  fridayKey: string;
  rangeLabel: string;
  compactRange: string;
  slotInfo: WorkweekSlotInfo;
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

export function formatMonthKey(date: Date): string {
  return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}`;
}

export function formatDateKey(date: Date): string {
  return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
}

export function parseIsoDateToLocalDate(isoDate?: string | null): Date | null {
  const match = String(isoDate ?? '')
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;
  const year = Number(match[1]);
  const monthIdx = Number(match[2]) - 1;
  const day = Number(match[3]);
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
  const dt = new Date(year, monthIdx, day, 12, 0, 0, 0);
  if (
    Number.isNaN(dt.getTime()) ||
    dt.getFullYear() !== year ||
    dt.getMonth() !== monthIdx ||
    dt.getDate() !== day
  ) {
    return null;
  }
  return dt;
}

export function isValidIsoDateString(isoDate?: string | null): boolean {
  return parseIsoDateToLocalDate(isoDate) !== null;
}

export function formatIndonesianFullDate(isoDate?: string | null): string {
  const dt = parseIsoDateToLocalDate(isoDate);
  if (!dt) return '';
  const dayName = WEEKDAYS_ID[dt.getDay()];
  const dd = pad2(dt.getDate());
  const mon = SHORT_MONTHS_ID[dt.getMonth()];
  return `${dayName}, ${dd} ${mon} ${dt.getFullYear()}`;
}

export function formatMonFriRangeLabel(monday: Date, friday: Date): string {
  const monDay = monday.getDate();
  const monMonth = SHORT_MONTHS_ID[monday.getMonth()];
  const friDay = friday.getDate();
  const friMonth = SHORT_MONTHS_ID[friday.getMonth()];
  if (monday.getMonth() === friday.getMonth()) {
    return `Sen, ${monDay} – Jum, ${friDay} ${friMonth}`;
  }
  return `Sen, ${monDay} ${monMonth} – Jum, ${friDay} ${friMonth}`;
}

export function formatMonFriCompactRange(monday: Date, friday: Date): string {
  const monDay = monday.getDate();
  const monMonth = SHORT_MONTHS_ID[monday.getMonth()];
  const friDay = friday.getDate();
  const friMonth = SHORT_MONTHS_ID[friday.getMonth()];
  if (monday.getMonth() === friday.getMonth()) {
    return `${monDay}–${friDay} ${friMonth}`;
  }
  return `${monDay} ${monMonth}–${friDay} ${friMonth}`;
}

export function getMondayOfDate(date: Date): Date {
  const base = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const dow = base.getDay(); // 0=Sun, 1=Mon, ..., 6=Sat
  const diffToMonday = dow === 0 ? -6 : 1 - dow;
  base.setDate(base.getDate() + diffToMonday);
  base.setHours(0, 0, 0, 0);
  return base;
}

function addDays(date: Date, days: number): Date {
  const next = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  next.setDate(next.getDate() + days);
  return next;
}

export function getWorkweeksForMonth(
  year: number,
  monthIndex: number,
  referenceDate: Date = new Date()
): WorkweekSlotInfo[] {
  const monthKey = `${year}-${pad2(monthIndex + 1)}`;
  const daysInMonth = new Date(year, monthIndex + 1, 0).getDate();
  const seenMondayKeys = new Set<string>();
  const mondays: { date: Date; hasWorkdayInMonth: boolean }[] = [];

  for (let day = 1; day <= daysInMonth; day++) {
    const current = new Date(year, monthIndex, day);
    const dow = current.getDay();
    if (dow >= 1 && dow <= 5) {
      const monday = getMondayOfDate(current);
      const key = formatDateKey(monday);
      if (!seenMondayKeys.has(key)) {
        seenMondayKeys.add(key);
        mondays.push({ date: monday, hasWorkdayInMonth: true });
      }
    }
  }

  // Ensure all 5 weekly slots exist (e.g. a 28-day February starting on Monday has 4 workweeks)
  while (mondays.length < 5) {
    const lastMonday =
      mondays.length > 0
        ? mondays[mondays.length - 1].date
        : getMondayOfDate(new Date(year, monthIndex, 1));
    mondays.push({
      date: addDays(lastMonday, 7),
      hasWorkdayInMonth: false,
    });
  }

  const refMondayKey = formatDateKey(getMondayOfDate(referenceDate));

  return TARGET_WEEK_SLOTS.map((slot, index) => {
    const entry = mondays[index];
    const mondayDate = new Date(
      entry.date.getFullYear(),
      entry.date.getMonth(),
      entry.date.getDate(),
      0,
      0,
      0,
      0
    );
    const fridayDate = addDays(mondayDate, 4);
    fridayDate.setHours(23, 59, 59, 999);
    const sundayEndDate = addDays(mondayDate, 6);
    sundayEndDate.setHours(23, 59, 59, 999);
    const mondayKey = formatDateKey(mondayDate);
    const fridayKey = formatDateKey(fridayDate);

    return {
      slot,
      label: `Minggu ke-${slot}`,
      shortLabel: `Mgg ${slot}`,
      monthKey,
      mondayDate,
      fridayDate,
      sundayEndDate,
      mondayKey,
      fridayKey,
      rangeLabel: formatMonFriRangeLabel(mondayDate, fridayDate),
      compactRange: formatMonFriCompactRange(mondayDate, fridayDate),
      isCurrentWeek: mondayKey === refMondayKey,
      hasWorkdayInMonth: entry.hasWorkdayInMonth,
    };
  });
}

export function detectWorkweekForDate(
  date: Date = new Date()
): WorkweekSlotInfo {
  const year = date.getFullYear();
  const monthIndex = date.getMonth();
  const workweeks = getWorkweeksForMonth(year, monthIndex, date);
  const dow = date.getDay();

  // Monday - Friday: match directly to the workweek's Monday
  if (dow >= 1 && dow <= 5) {
    const targetMonKey = formatDateKey(getMondayOfDate(date));
    const exact = workweeks.find((w) => w.mondayKey === targetMonKey);
    if (exact) return exact;
  }

  // Weekend (Saturday/Sunday):
  // If before the first Monday of the month (e.g. Sat 1st or Sun 1st/2nd), map to Minggu ke-1.
  const firstMonday = workweeks[0].mondayDate;
  const dayStart = new Date(year, monthIndex, date.getDate(), 0, 0, 0, 0);
  if (dayStart.getTime() < firstMonday.getTime()) {
    return workweeks[0];
  }

  // Otherwise map to the just-completed Mon-Fri workweek
  const completedMondayKey = formatDateKey(getMondayOfDate(date));
  const completed = workweeks.find((w) => w.mondayKey === completedMondayKey);
  if (completed) return completed;

  const activeWorkweeks = workweeks.filter((w) => w.hasWorkdayInMonth);
  return activeWorkweeks[activeWorkweeks.length - 1] || workweeks[0];
}

export function getMonFriRangeForReference(
  referenceDate: Date = new Date(),
  weekOffset: 0 | -1 = 0
): MonFriPresetRange {
  const refMonday = getMondayOfDate(referenceDate);
  const mondayDate = addDays(refMonday, weekOffset * 7);
  mondayDate.setHours(0, 0, 0, 0);
  const fridayDate = addDays(mondayDate, 4);
  fridayDate.setHours(23, 59, 59, 999);
  const sundayEndDate = addDays(mondayDate, 6);
  sundayEndDate.setHours(23, 59, 59, 999);

  // Use Wednesday (mid-workweek) or Friday to resolve month slot cleanly
  const slotInfo = detectWorkweekForDate(fridayDate);

  return {
    mondayDate,
    fridayDate,
    sundayEndDate,
    mondayKey: formatDateKey(mondayDate),
    fridayKey: formatDateKey(fridayDate),
    rangeLabel: formatMonFriRangeLabel(mondayDate, fridayDate),
    compactRange: formatMonFriCompactRange(mondayDate, fridayDate),
    slotInfo,
  };
}

export function getMonFriRangeForIsoDate(
  isoDate?: string | null
): MonFriPresetRange | null {
  const parsed = parseIsoDateToLocalDate(isoDate);
  if (!parsed) return null;
  return getMonFriRangeForReference(parsed, 0);
}

export function parseValidWeekSlot(value: unknown): TargetWeekSlot | null {
  const num =
    typeof value === 'number' ? value : Number.parseInt(String(value ?? ''), 10);
  if (num === 1 || num === 2 || num === 3 || num === 4 || num === 5) {
    return num;
  }
  return null;
}

export function getEffectiveTargetTimestampMs(
  item: Pick<StaffTargetReport, 'id' | 'createdAtMs' | 'sentAtLabel' | 'createdAtLabel'>
): number | null {
  if (typeof item.createdAtMs === 'number' && Number.isFinite(item.createdAtMs) && item.createdAtMs > 0) {
    return item.createdAtMs;
  }

  const idMatch = String(item.id || '').match(/^tgt_(\d{10,})_/);
  if (idMatch) {
    const ms = Number(idMatch[1]);
    if (Number.isFinite(ms) && ms > 0) return ms;
  }

  const label = String(item.sentAtLabel || item.createdAtLabel || '').trim();
  if (label && label !== '-') {
    // Match "10 Des 2026, 14.20" or "10 Des 2026"
    const idTextMatch = label.match(/(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
    if (idTextMatch) {
      const day = Number(idTextMatch[1]);
      const monthIdx = MONTH_NAME_TO_INDEX[idTextMatch[2].toLowerCase()];
      const year = Number(idTextMatch[3]);
      if (monthIdx !== undefined && day >= 1 && day <= 31 && year >= 2000) {
        return new Date(year, monthIdx, day, 12, 0, 0).getTime();
      }
    }

    // Match "10/12/2026"
    const slashMatch = label.match(/(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
    if (slashMatch) {
      const day = Number(slashMatch[1]);
      const monthIdx = Number(slashMatch[2]) - 1;
      const year = Number(slashMatch[3]);
      if (monthIdx >= 0 && monthIdx <= 11 && day >= 1 && day <= 31 && year >= 2000) {
        return new Date(year, monthIdx, day, 12, 0, 0).getTime();
      }
    }
  }

  return null;
}

export function getEffectiveWeekSlot(item: StaffTargetReport): TargetWeekSlot {
  const explicit = parseValidWeekSlot(item.weekSlot);
  if (explicit) return explicit;
  const ts = getEffectiveTargetTimestampMs(item);
  if (ts) {
    return detectWorkweekForDate(new Date(ts)).slot;
  }
  return detectWorkweekForDate(new Date()).slot;
}

export function getEffectiveWeekMonthKey(item: StaffTargetReport): string {
  const rawKey = String(item.weekMonthKey || '').trim();
  if (/^\d{4}-\d{2}$/.test(rawKey)) return rawKey;
  const ts = getEffectiveTargetTimestampMs(item);
  if (ts) return formatMonthKey(new Date(ts));
  return formatMonthKey(new Date());
}

export function getEffectiveWeekRangeLabel(item: StaffTargetReport): string {
  const raw = String(item.weekRangeLabel || '').trim();
  if (raw) return raw;
  const slot = getEffectiveWeekSlot(item);
  const monthKey = getEffectiveWeekMonthKey(item);
  const [yStr, mStr] = monthKey.split('-');
  const year = Number(yStr);
  const monthIdx = Number(mStr) - 1;
  if (Number.isFinite(year) && Number.isFinite(monthIdx) && monthIdx >= 0 && monthIdx <= 11) {
    const weeks = getWorkweeksForMonth(year, monthIdx);
    const matched = weeks.find((w) => w.slot === slot);
    if (matched) return matched.rangeLabel;
  }
  return `Minggu ke-${slot}`;
}

export function getEffectiveTargetDateIso(
  item: Pick<
    StaffTargetReport,
    'id' | 'targetDate' | 'createdAtMs' | 'sentAtLabel' | 'createdAtLabel'
  >
): string | null {
  const rawIso = String(item.targetDate ?? '').trim();
  if (isValidIsoDateString(rawIso)) return rawIso;
  const ts = getEffectiveTargetTimestampMs(item);
  if (ts) {
    return formatDateKey(new Date(ts));
  }
  return null;
}

export function getEffectiveTargetDateDisplay(
  item: Pick<
    StaffTargetReport,
    'id' | 'targetDate' | 'createdAtMs' | 'sentAtLabel' | 'createdAtLabel'
  >
): string {
  const rawIso = String(item.targetDate ?? '').trim();
  if (isValidIsoDateString(rawIso)) {
    return formatIndonesianFullDate(rawIso);
  }
  const label = String(item.sentAtLabel || item.createdAtLabel || '').trim();
  if (label && label !== '-') return label;
  const ts = getEffectiveTargetTimestampMs(item);
  if (ts) {
    return formatIndonesianFullDate(formatDateKey(new Date(ts)));
  }
  return '-';
}

export function formatWeekSlotLabel(slot: TargetWeekSlot): string {
  return `Minggu ke-${slot}`;
}

export function doesTargetMatchWorkweekRange(
  item: StaffTargetReport,
  range: MonFriPresetRange
): boolean {
  // 1. Prioritize explicitly chosen calendar date (strict Monday–Friday workweek match)
  const explicitIso = String(item.targetDate ?? '').trim();
  if (isValidIsoDateString(explicitIso)) {
    return explicitIso >= range.mondayKey && explicitIso <= range.fridayKey;
  }

  // 2. Fallback for legacy records without targetDate: match timestamp within Mon–Fri first
  const ts = getEffectiveTargetTimestampMs(item);
  if (ts) {
    const legacyIso = formatDateKey(new Date(ts));
    if (legacyIso >= range.mondayKey && legacyIso <= range.fridayKey) {
      return true;
    }
  }

  // 3. Final legacy fallback: match explicit weekSlot & monthKey
  const explicitSlot = parseValidWeekSlot(item.weekSlot);
  if (explicitSlot) {
    const itemMonthKey = getEffectiveWeekMonthKey(item);
    return (
      explicitSlot === range.slotInfo.slot &&
      itemMonthKey === range.slotInfo.monthKey
    );
  }

  return false;
}

export function doesTargetMatchDatePreset(
  item: StaffTargetReport,
  preset: TargetDatePresetValue,
  customDateIso?: string,
  referenceDate: Date = new Date()
): boolean {
  if (preset === 'ALL') return true;
  if (preset === 'CUSTOM_DATE') {
    const customRange = getMonFriRangeForIsoDate(customDateIso);
    if (!customRange) return true;
    return doesTargetMatchWorkweekRange(item, customRange);
  }
  const range = getMonFriRangeForReference(
    referenceDate,
    preset === 'THIS_WEEK' ? 0 : -1
  );
  return doesTargetMatchWorkweekRange(item, range);
}
