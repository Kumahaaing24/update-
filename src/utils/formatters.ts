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

export function formatExcelDateWithWeekday(val: unknown): string {
  if (val === null || val === undefined || val === '') return '-';

  const formatParts = (year: number, monthIdx: number, day: number): string => {
    const dt = new Date(Date.UTC(year, monthIdx, day));
    if (Number.isNaN(dt.getTime())) return '-';
    const weekday = ID_WEEKDAYS[dt.getUTCDay()];
    const fullMonth = ID_FULL_MONTHS[dt.getUTCMonth()];
    return `${weekday}, ${dt.getUTCDate()} ${fullMonth} ${dt.getUTCFullYear()}`;
  };

  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      return formatParts(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
    }
  }

  const raw = String(val).replace(/\s+/g, ' ').trim();
  if (!raw || raw === '-') return '-';

  if (/^\d{5}$/.test(raw)) {
    const serial = parseInt(raw, 10);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return formatParts(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
      }
    }
  }

  const hasWeekday = ID_WEEKDAYS.some((day) =>
    raw.toLowerCase().startsWith(`${day.toLowerCase()},`)
  );
  if (hasWeekday) return raw;

  const textMatch = raw.match(/^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/);
  if (textMatch) {
    const dayNum = parseInt(textMatch[1], 10);
    const monIdx = ID_MONTH_MAP[textMatch[2].slice(0, 3).toLowerCase()];
    const yearNum = parseInt(textMatch[3], 10);
    if (monIdx !== undefined && !Number.isNaN(dayNum) && !Number.isNaN(yearNum)) {
      return formatParts(yearNum, monIdx, dayNum);
    }
  }

  const slashMatch = raw.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const dayNum = parseInt(slashMatch[1], 10);
    const monNum = parseInt(slashMatch[2], 10) - 1;
    const yearNum = parseInt(slashMatch[3], 10);
    if (monNum >= 0 && monNum <= 11 && !Number.isNaN(dayNum) && !Number.isNaN(yearNum)) {
      return formatParts(yearNum, monNum, dayNum);
    }
  }

  const isoMatch = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const yearNum = parseInt(isoMatch[1], 10);
    const monNum = parseInt(isoMatch[2], 10) - 1;
    const dayNum = parseInt(isoMatch[3], 10);
    if (monNum >= 0 && monNum <= 11) {
      return formatParts(yearNum, monNum, dayNum);
    }
  }

  const parsed = new Date(raw);
  if (!Number.isNaN(parsed.getTime()) && raw.length >= 8) {
    return formatParts(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  }

  return raw;
}

export function splitExcelDateWeekdayParts(val: unknown): {
  weekday: string;
  dateText: string;
} {
  const formatted = formatExcelDateWithWeekday(val);
  if (!formatted || formatted === '-') {
    return { weekday: '', dateText: '-' };
  }
  const commaIdx = formatted.indexOf(',');
  if (commaIdx > 0) {
    const maybeDay = formatted.slice(0, commaIdx).trim();
    const isIdDay = ID_WEEKDAYS.some(
      (d) => d.toLowerCase() === maybeDay.toLowerCase()
    );
    if (isIdDay) {
      const rest = formatted.slice(commaIdx + 1).trim();
      return {
        weekday: maybeDay,
        dateText: rest || '-',
      };
    }
  }
  return { weekday: '', dateText: formatted };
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
    let marginWeek = Math.round(startBal * weeklyRate);
    let pokokWeek = installmentPM - marginWeek;

    if (w === tenorWeeks || pokokWeek > startBal) {
      pokokWeek = startBal;
      marginWeek = Math.max(0, installmentPM - pokokWeek);
    }

    const pmWeek = pokokWeek + marginWeek;
    const totalWeek = pmWeek + swPerWeek;
    const endBal = Math.max(0, startBal - pokokWeek);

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
