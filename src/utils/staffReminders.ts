import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  UserProfile,
} from '../types/branch';
import { getStaffAccessFilter, matchesStaffFilter } from './excelParser';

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

function matchesTodayDateOrWeekday(val: unknown, now: Date): boolean {
  const parsed = parseCalendarDateParts(val);
  if (parsed) {
    return (
      parsed.year === now.getFullYear() &&
      parsed.month === now.getMonth() &&
      parsed.day === now.getDate()
    );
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

export function getStaffReminderSummary(
  sheets: ExcelSheetsMap,
  admChecklist: AdmChecklistMap,
  profile: UserProfile,
  now = new Date()
): StaffReminderSummary {
  const staffFilterName = getStaffAccessFilter(profile);
  const todayDateKey = `${now.getFullYear()}-${String(
    now.getMonth() + 1
  ).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  const todayWeekdayLabel = ID_WEEKDAYS[now.getDay()];

  let pendingAdmTotal = 0;
  let todayAdmCount = 0;
  let admWithNoteCount = 0;

  (sheets['ADM'] || []).forEach((r, idx) => {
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
      !matchesStaffFilter(namaStaf, staffFilterName)
    ) {
      return;
    }

    const rowKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const checkState = admChecklist[rowKey] || { done: false, note: '' };
    if (checkState.done) return;

    pendingAdmTotal += 1;
    if (matchesTodayDateOrWeekday(rawTgl, now)) {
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

  (sheets['DETAIL MONITORING'] || []).forEach((r, idx) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const namaAnggota = String(
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['Nama Anggota'] || ''
    ).trim();
    const center = String(
      cols[5] !== undefined && cols[5] !== ''
        ? cols[5]
        : r['Ctr.'] || r['Ctr'] || '-'
    ).trim();
    const namaStaf = String(
      cols[13] !== undefined && cols[13] !== ''
        ? cols[13]
        : r['Nama Staf'] || r['NAMA STAF'] || r['Officer Name'] || '-'
    ).trim();
    const hari = String(
      cols[14] !== undefined && cols[14] !== ''
        ? cols[14]
        : r['HARI MINGGON'] || '-'
    ).trim();

    if (
      !namaAnggota ||
      namaAnggota.toUpperCase() === 'TOTAL' ||
      !matchesStaffFilter(namaStaf, staffFilterName)
    ) {
      return;
    }

    const rowKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const checkState = admChecklist[rowKey] || { done: false, note: '' };
    if (checkState.done) return;

    if (String(checkState.note || '').trim() !== '') {
      monWithNoteCount += 1;
    }
    if (matchesTodayDateOrWeekday(hari, now)) {
      todayMonCount += 1;
    }
  });

  const parCount = (sheets['DETAIL PAR'] || []).filter((r) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const clientName = String(
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['Client Name'] || ''
    ).trim();
    if (!clientName || clientName.toUpperCase() === 'TOTAL') return false;
    const officerName = String(
      cols[38] !== undefined && cols[38] !== ''
        ? cols[38]
        : r['Officer Name'] ||
          r['OFFICER NAME'] ||
          r['Nama Staf'] ||
          r['NAMA STAF'] ||
          '-'
    ).trim();
    return matchesStaffFilter(officerName, staffFilterName);
  }).length;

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
