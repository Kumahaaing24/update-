import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  UserProfile,
} from '../types/branch';
import {
  buildStableAdmChecklistKey,
  buildStableAdmKekuranganKey,
  createGlobalStaffSessionFilter,
  getAdmChecklistEntry,
  getMonitoringRowFields,
  getParRowFields,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
} from './excelParser';

const ID_WEEKDAYS = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
];

const EN_WEEKDAYS = [
  'Sunday',
  'Monday',
  'Tuesday',
  'Wednesday',
  'Thursday',
  'Friday',
  'Saturday',
];

const ID_MONTH_MAP: Record<string, number> = {
  jan: 0,
  feb: 1,
  mar: 2,
  apr: 3,
  mei: 4,
  may: 4,
  jun: 5,
  jul: 6,
  agu: 7,
  aug: 7,
  sep: 8,
  okt: 9,
  oct: 9,
  nov: 10,
  des: 11,
  dec: 11,
};

function parseCalendarDateParts(
  val: unknown
): { year: number; month: number; day: number } | null {
  if (val === null || val === undefined || val === '') return null;

  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      return {
        year: dt.getUTCFullYear(),
        month: dt.getUTCMonth(),
        day: dt.getUTCDate(),
      };
    }
  }

  const raw = String(val).replace(/\s+/g, ' ').trim();
  if (!raw || raw === '-') return null;

  if (/^\d{5}$/.test(raw)) {
    const serial = parseInt(raw, 10);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return {
          year: dt.getUTCFullYear(),
          month: dt.getUTCMonth(),
          day: dt.getUTCDate(),
        };
      }
    }
  }

  const strippedWeekday = raw.replace(/^[A-Za-z]+,\s*/, '');

  const textMatch = strippedWeekday.match(
    /^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/
  );
  if (textMatch) {
    const day = parseInt(textMatch[1], 10);
    const month = ID_MONTH_MAP[textMatch[2].slice(0, 3).toLowerCase()];
    const year = parseInt(textMatch[3], 10);
    if (month !== undefined && !Number.isNaN(day) && !Number.isNaN(year)) {
      return { year, month, day };
    }
  }

  const slashMatch = strippedWeekday.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const day = parseInt(slashMatch[1], 10);
    const month = parseInt(slashMatch[2], 10) - 1;
    const year = parseInt(slashMatch[3], 10);
    if (
      month >= 0 &&
      month <= 11 &&
      !Number.isNaN(day) &&
      !Number.isNaN(year)
    ) {
      return { year, month, day };
    }
  }

  const isoMatch = strippedWeekday.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const year = parseInt(isoMatch[1], 10);
    const month = parseInt(isoMatch[2], 10) - 1;
    const day = parseInt(isoMatch[3], 10);
    if (month >= 0 && month <= 11) {
      return { year, month, day };
    }
  }

  return null;
}

export function matchesTodayDateOrWeekday(
  val: unknown,
  now: Date,
  matchWeekdayForDate = false
): boolean {
  const parsed = parseCalendarDateParts(val);
  if (parsed) {
    const isExactToday =
      parsed.year === now.getFullYear() &&
      parsed.month === now.getMonth() &&
      parsed.day === now.getDate();
    if (isExactToday) return true;
    if (matchWeekdayForDate) {
      const dt = new Date(Date.UTC(parsed.year, parsed.month, parsed.day));
      return !Number.isNaN(dt.getTime()) && dt.getUTCDay() === now.getDay();
    }
    return false;
  }

  const rawLower = String(val ?? '').trim().toLowerCase();
  if (!rawLower || rawLower === '-') return false;

  const dayIdx = now.getDay();
  const idDay = ID_WEEKDAYS[dayIdx].toLowerCase();
  const enDay = EN_WEEKDAYS[dayIdx].toLowerCase();
  return rawLower.includes(idDay) || rawLower.includes(enDay);
}

export interface StaffReminderSummary {
  todayDateKey: string;
  todayWeekdayLabel: string;
  pendingAdmTotal: number;
  todayAdmCount: number;
  admWithNoteCount: number;
  todayMonCount: number;
  monWithNoteCount: number;
  parCount: number;
  hasStaffReminder: boolean;
}

export interface DailyMonitoringAndAdmAlert {
  todayDateKey: string;
  weekdayLabel: string;
  monCount: number;
  admCount: number;
  title: string;
  body: string;
  hasItems: boolean;
}

export function getPersonalGreetingName(fullName?: string): string {
  const cleaned = String(fullName || '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || cleaned === '-') return 'Rekan';
  const tokens = cleaned.split(' ').filter(Boolean);
  let candidate = tokens[0] || '';
  if (
    tokens.length > 1 &&
    /^[A-Za-z]{1,2}\.$/.test(candidate)
  ) {
    candidate = tokens[1];
  }
  const cleanWord = candidate.replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, '');
  if (!cleanWord) return 'Rekan';
  return cleanWord.charAt(0).toUpperCase() + cleanWord.slice(1).toLowerCase();
}

export function formatDailyMonitoringAndAdmNotification(
  fullName: string | undefined,
  monCount: number,
  admCount: number
): { title: string; body: string } {
  const greetingName = getPersonalGreetingName(fullName);
  return {
    title: `Hai ${greetingName}, hari ini ada monitoring dan kekurangan ADM yang bisa dilengkapi`,
    body: `Hari ini ada ${monCount} jadwal monitoring dan ${admCount} kekurangan ADM yang bisa diselesaikan.`,
  };
}

export function getStaffReminderSummary(
  sheets: ExcelSheetsMap,
  admChecklist: AdmChecklistMap,
  profile: UserProfile,
  now = new Date(),
  monitoringColumns?: MonitoringColumnsConfig,
  parColumns?: ParColumnsConfig
): StaffReminderSummary {
  const sessionFilter = createGlobalStaffSessionFilter(profile);
  const todayDateKey = `${now.getFullYear()}-${String(
    now.getMonth() + 1
  ).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  const todayWeekdayLabel = ID_WEEKDAYS[now.getDay()];

  let pendingAdmTotal = 0;
  let todayAdmCount = 0;
  let admWithNoteCount = 0;

  getSheetRowsCaseInsensitive(sheets, 'ADM').forEach((r, idx) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const namaStaf = String(
      cols[1] !== undefined && cols[1] !== ''
        ? cols[1]
        : r['NAMA STAF '] || r['NAMA STAF'] || r['Nama Staf'] || ''
    ).trim();
    const namaAnggota = String(
      cols[2] !== undefined && cols[2] !== ''
        ? cols[2]
        : r['NAMA ANGGOTA '] || r['NAMA ANGGOTA'] || ''
    ).trim();
    const center = String(
      cols[3] !== undefined && cols[3] !== '' ? cols[3] : r['CENTER'] || '-'
    ).trim();
    const rawTgl =
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['TANGGAL'] || '';
    const keterangan = String(
      cols[5] !== undefined && cols[5] !== ''
        ? cols[5]
        : r['KETERANAN'] || r['KETERANGAN'] || '-'
    ).trim();

    if (
      !namaStaf ||
      !namaAnggota ||
      isSummaryRow(namaAnggota) ||
      !sessionFilter.matches(namaStaf)
    ) {
      return;
    }

    const legacyKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const baseStableKey = buildStableAdmChecklistKey(
      'Kekurangan Adm',
      namaAnggota,
      center
    );
    const stableKey = buildStableAdmKekuranganKey(
      namaAnggota,
      center,
      keterangan
    );
    const checkState = getAdmChecklistEntry(
      admChecklist,
      stableKey,
      baseStableKey,
      legacyKey
    ) || { done: false, note: '' };
    if (checkState.done || checkState.verifiedByAdmin) return;

    pendingAdmTotal += 1;
    if (matchesTodayDateOrWeekday(rawTgl, now, true)) {
      todayAdmCount += 1;
    }
    if (
      String(checkState.note || '').trim() !== '' ||
      (keterangan && keterangan !== '-')
    ) {
      admWithNoteCount += 1;
    }
  });

  let todayMonCount = 0;
  let monWithNoteCount = 0;

  getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING').forEach((r, idx) => {
    const {
      namaAnggota,
      center,
      namaStaf,
      hari,
      statusMonitoring,
    } = getMonitoringRowFields(r, monitoringColumns);

    if (
      isSummaryRow(namaAnggota) ||
      !sessionFilter.matches(namaStaf)
    ) {
      return;
    }

    const legacyKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const stableKey = buildStableAdmChecklistKey(
      'Monitoring',
      namaAnggota,
      center
    );
    const checkState = getAdmChecklistEntry(
      admChecklist,
      stableKey,
      legacyKey
    ) || { done: false, note: '' };
    if (isMonitoringItemCompleted(statusMonitoring, checkState)) return;

    if (
      String(checkState.note || '').trim() !== '' ||
      String(checkState.adminNote || '').trim() !== ''
    ) {
      monWithNoteCount += 1;
    }
    if (matchesTodayDateOrWeekday(hari, now, true)) {
      todayMonCount += 1;
    }
  });

  const parCount = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR').filter(
    (r) => {
      const { clientName, officerName } = getParRowFields(r, parColumns);
      if (isSummaryRow(clientName)) return false;
      return sessionFilter.matches(officerName);
    }
  ).length;

  const hasStaffReminder =
    pendingAdmTotal > 0 ||
    todayAdmCount > 0 ||
    todayMonCount > 0 ||
    monWithNoteCount > 0;

  return {
    todayDateKey,
    todayWeekdayLabel,
    pendingAdmTotal,
    todayAdmCount,
    admWithNoteCount,
    todayMonCount,
    monWithNoteCount,
    parCount,
    hasStaffReminder,
  };
}

export function getDailyMonitoringAndAdmAlert(
  sheets: ExcelSheetsMap,
  admChecklist: AdmChecklistMap,
  profile: UserProfile,
  now = new Date(),
  monitoringColumns?: MonitoringColumnsConfig,
  parColumns?: ParColumnsConfig
): DailyMonitoringAndAdmAlert {
  const summary = getStaffReminderSummary(
    sheets,
    admChecklist,
    profile,
    now,
    monitoringColumns,
    parColumns
  );
  const weekdayLabel = summary.todayWeekdayLabel;
  const monCount = summary.todayMonCount;
  const admCount = summary.todayAdmCount;
  const { title, body } = formatDailyMonitoringAndAdmNotification(
    profile.name,
    monCount,
    admCount
  );

  return {
    todayDateKey: summary.todayDateKey,
    weekdayLabel,
    monCount,
    admCount,
    title,
    body,
    hasItems: monCount > 0 || admCount > 0,
  };
}
