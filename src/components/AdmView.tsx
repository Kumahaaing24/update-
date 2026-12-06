import { useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  Clock,
  FileWarning,
  RotateCcw,
  Search,
  SlidersHorizontal,
} from 'lucide-react';
import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  MonitoringColumnsConfig,
  UserProfile,
} from '../types/branch';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_MONITORING_COLUMNS,
  getMonitoringRowFields,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
  matchesStaffFilter,
  normalizeStaffName,
  sanitizeMonitoringColumns,
} from '../utils/excelParser';
import { formatNumberID } from '../utils/formatters';

export interface LoggedInFieldStaffInfo {
  nik: string;
  name: string;
  assignedStaff?: string;
  position: string;
}

interface AdmViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  admChecklist: AdmChecklistMap;
  readOnly?: boolean;
  canVerifyMonitoring?: boolean;
  loggedInFieldStaff?: LoggedInFieldStaffInfo[];
  monitoringColumns?: MonitoringColumnsConfig;
  onApplyMonitoringColumns?: (next: MonitoringColumnsConfig) => void;
  onResetMonitoringColumns?: () => void;
  onToggleDone: (
    rowKey: string,
    isChecked: boolean,
    category: string,
    anggota: string,
    center: string,
    staffName: string,
    systemNote: string
  ) => void;
  onUpdateManualNote: (rowKey: string, note: string) => void;
  onVerifyReturnMonitoring?: (
    rowKey: string,
    adminNote: string,
    anggota: string,
    center: string,
    staffName: string
  ) => void;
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

function formatAdmDateWithWeekday(val: unknown): string {
  if (val === null || val === undefined || val === '') return '-';

  const formatParts = (year: number, monthIdx: number, day: number): string => {
    const dt = new Date(Date.UTC(year, monthIdx, day));
    if (Number.isNaN(dt.getTime())) return '-';
    const weekday = ID_WEEKDAYS[dt.getUTCDay()];
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    const mmm = ID_SHORT_MONTHS[dt.getUTCMonth()];
    return `${weekday}, ${dd} ${mmm} ${dt.getUTCFullYear()}`;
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

function formatMonitoringHariTanggalCair(
  rawTglCair: unknown,
  rawHari: unknown
): string {
  const cleanedRawHari = String(rawHari ?? '')
    .replace(/\s+/g, ' ')
    .trim();
  const explicitHari =
    cleanedRawHari &&
    cleanedRawHari !== '-' &&
    !cleanedRawHari.startsWith('=')
      ? cleanedRawHari.replace(/\b\w+/g, (w) =>
          w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()
        )
      : '';

  const formatParts = (
    year: number,
    monthIdx: number,
    day: number
  ): { dateStr: string; weekdayStr: string } | null => {
    const dt = new Date(Date.UTC(year, monthIdx, day));
    if (Number.isNaN(dt.getTime())) return null;
    const weekdayStr = ID_WEEKDAYS[dt.getUTCDay()];
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    const mmm = ID_SHORT_MONTHS[dt.getUTCMonth()];
    return {
      dateStr: `${dd}-${mmm}-${dt.getUTCFullYear()}`,
      weekdayStr,
    };
  };

  let parsedParts: { dateStr: string; weekdayStr: string } | null = null;
  let fallbackDateText = '';

  if (
    typeof rawTglCair === 'number' &&
    rawTglCair > 20000 &&
    rawTglCair < 90000
  ) {
    const dt = new Date(Math.round((rawTglCair - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      parsedParts = formatParts(
        dt.getUTCFullYear(),
        dt.getUTCMonth(),
        dt.getUTCDate()
      );
    }
  } else {
    const raw = String(rawTglCair ?? '').replace(/\s+/g, ' ').trim();
    if (raw && raw !== '-') {
      fallbackDateText = raw;
      if (/^\d{5}$/.test(raw)) {
        const serial = parseInt(raw, 10);
        if (serial > 20000 && serial < 90000) {
          const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
          if (!Number.isNaN(dt.getTime())) {
            parsedParts = formatParts(
              dt.getUTCFullYear(),
              dt.getUTCMonth(),
              dt.getUTCDate()
            );
          }
        }
      }
      if (!parsedParts) {
        const stripped = raw.replace(/^[A-Za-z]+\s*[,/]\s*/, '');
        const textMatch = stripped.match(
          /^(\d{1,2})[\s-]+([A-Za-z]{3,})[\s-]+(\d{4})$/
        );
        if (textMatch) {
          const dayNum = parseInt(textMatch[1], 10);
          const monIdx = ID_MONTH_MAP[textMatch[2].slice(0, 3).toLowerCase()];
          const yearNum = parseInt(textMatch[3], 10);
          if (
            monIdx !== undefined &&
            !Number.isNaN(dayNum) &&
            !Number.isNaN(yearNum)
          ) {
            parsedParts = formatParts(yearNum, monIdx, dayNum);
          }
        }
      }
      if (!parsedParts) {
        const slashMatch = raw.match(
          /^[A-Za-z]*\s*[,/]?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/
        );
        if (slashMatch) {
          const dayNum = parseInt(slashMatch[1], 10);
          const monNum = parseInt(slashMatch[2], 10) - 1;
          const yearNum = parseInt(slashMatch[3], 10);
          if (
            monNum >= 0 &&
            monNum <= 11 &&
            !Number.isNaN(dayNum) &&
            !Number.isNaN(yearNum)
          ) {
            parsedParts = formatParts(yearNum, monNum, dayNum);
          }
        }
      }
      if (!parsedParts) {
        const isoMatch = raw.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
        if (isoMatch) {
          const yearNum = parseInt(isoMatch[1], 10);
          const monNum = parseInt(isoMatch[2], 10) - 1;
          const dayNum = parseInt(isoMatch[3], 10);
          if (monNum >= 0 && monNum <= 11) {
            parsedParts = formatParts(yearNum, monNum, dayNum);
          }
        }
      }
      if (!parsedParts) {
        const parsed = new Date(raw);
        if (!Number.isNaN(parsed.getTime()) && raw.length >= 8) {
          parsedParts = formatParts(
            parsed.getFullYear(),
            parsed.getMonth(),
            parsed.getDate()
          );
        }
      }
    }
  }

  if (parsedParts) {
    const hariLabel = explicitHari || parsedParts.weekdayStr;
    return `${hariLabel} / ${parsedParts.dateStr}`;
  }
  if (explicitHari && fallbackDateText) {
    return `${explicitHari} / ${fallbackDateText}`;
  }
  if (explicitHari) {
    return `${explicitHari} / -`;
  }
  if (fallbackDateText) {
    return fallbackDateText;
  }
  return '-';
}

function matchesFieldStaffAccount(
  rowStaffName: string,
  staff: LoggedInFieldStaffInfo
): boolean {
  const normRow = normalizeStaffName(rowStaffName);
  if (!normRow || normRow === '-') return false;

  const candidates = [staff.name, staff.assignedStaff]
    .map((v) => normalizeStaffName(v))
    .filter((v) => Boolean(v) && v !== 'all' && v !== '-');

  return candidates.some((cand) => matchesStaffFilter(normRow, cand));
}

export function AdmView({
  sheets,
  profile,
  admChecklist,
  readOnly = false,
  canVerifyMonitoring = false,
  loggedInFieldStaff = [],
  monitoringColumns,
  onApplyMonitoringColumns,
  onResetMonitoringColumns,
  onToggleDone,
  onUpdateManualNote,
  onVerifyReturnMonitoring,
}: AdmViewProps) {
  const [admSearchQuery, setAdmSearchQuery] = useState<string>('');
  const [searchMon, setSearchMon] = useState<string>('');
  const [searchCompletedMon, setSearchCompletedMon] = useState<string>('');
  const [verifyDraftNotes, setVerifyDraftNotes] = useState<
    Record<string, string>
  >({});
  const [verifyWarningKey, setVerifyWarningKey] = useState<string | null>(null);
  const verifyInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const staffFilterName = sessionFilter.displayName;
  const effectiveReadOnly = readOnly || sessionFilter.isReadOnlyGuest;
  const effectiveCanVerify =
    canVerifyMonitoring &&
    sessionFilter.canEditBranchConfig &&
    !effectiveReadOnly;

  const effectiveMonCols = useMemo(
    () => sanitizeMonitoringColumns(monitoringColumns),
    [monitoringColumns]
  );
  const [draftMonCols, setDraftMonCols] =
    useState<MonitoringColumnsConfig>(effectiveMonCols);

  useEffect(() => {
    setDraftMonCols(effectiveMonCols);
  }, [effectiveMonCols]);

  const handleMonColFieldChange = (
    key: keyof MonitoringColumnsConfig,
    raw: string
  ) => {
    const clean = raw
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    setDraftMonCols((prev) => ({
      ...prev,
      [key]: clean,
    }));
  };

  const handleApplyMonCols = () => {
    const sanitized = sanitizeMonitoringColumns(draftMonCols);
    setDraftMonCols(sanitized);
    if (onApplyMonitoringColumns) {
      onApplyMonitoringColumns(sanitized);
    }
  };

  const handleResetMonCols = () => {
    const resetCfg = { ...DEFAULT_MONITORING_COLUMNS };
    setDraftMonCols(resetCfg);
    if (onResetMonitoringColumns) {
      onResetMonitoringColumns();
    } else if (onApplyMonitoringColumns) {
      onApplyMonitoringColumns(resetCfg);
    }
  };

  const validAdm = useMemo(() => {
    const admRows = getSheetRowsCaseInsensitive(sheets, 'ADM');
    return admRows
      .map((r, idx) => {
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
          cols[3] !== undefined && cols[3] !== ''
            ? cols[3]
            : r['CENTER'] || '-'
        ).trim();
        const rawTgl =
          cols[4] !== undefined && cols[4] !== ''
            ? cols[4]
            : r['TANGGAL'] || '';
        const keterangan = String(
          cols[5] !== undefined && cols[5] !== ''
            ? cols[5]
            : r['KETERANAN'] || r['KETERANGAN'] || '-'
        ).trim();
        const rowKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
          /[^a-zA-Z0-9_]/g,
          '_'
        );
        const checkState = admChecklist[rowKey] || { done: false, note: '' };

        return {
          rowKey,
          namaAnggota,
          center,
          hariTgl: formatAdmDateWithWeekday(rawTgl),
          keterangan,
          namaStaf,
          done: Boolean(checkState.done),
          manualNote: checkState.note || '',
        };
      })
      .filter(
        (item) =>
          item.namaStaf !== '' &&
          item.namaAnggota !== '' &&
          !isSummaryRow(item.namaAnggota) &&
          sessionFilter.matches(item.namaStaf)
      );
  }, [sheets, admChecklist, sessionFilter]);

  const filteredAdm = useMemo(() => {
    const q = admSearchQuery.trim().toLowerCase();
    if (!q) return validAdm;
    return validAdm.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.keterangan.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.hariTgl.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q)
    );
  }, [validAdm, admSearchQuery]);

  const {
    scopedMonTotal,
    allMonItems,
    activeMonItems,
    completedMonItems,
  } = useMemo(() => {
    const monRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING');
    const mapped = monRows
      .map((r, idx) => {
        const {
          center,
          namaAnggota,
          jenisPinjaman,
          rawTglCair,
          hari,
          namaStaf,
          poin,
          colRNote,
          statusMonitoring,
        } = getMonitoringRowFields(r, effectiveMonCols);
        const rowKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
          /[^a-zA-Z0-9_]/g,
          '_'
        );
        const checkState = admChecklist[rowKey] || { done: false, note: '' };
        const isCompleted = isMonitoringItemCompleted(
          statusMonitoring,
          checkState
        );
        const returnedByAdmin = Boolean(checkState.returnedByAdmin);
        const savedAdminNote = String(checkState.adminNote || '').trim();
        const displayAdminNote = savedAdminNote || colRNote;

        return {
          rowKey,
          center,
          namaAnggota,
          jenisPinjaman,
          tglCair: formatMonitoringHariTanggalCair(rawTglCair, hari),
          namaStaf,
          poin,
          statusMonitoring,
          colRNote,
          displayAdminNote,
          returnedByAdmin,
          isCompleted,
          done: Boolean(checkState.done),
          manualNote: checkState.note || '',
        };
      })
      .filter(
        (item) =>
          !isSummaryRow(item.namaAnggota) &&
          sessionFilter.matches(item.namaStaf)
      );

    const completedItems = mapped.filter((item) => item.isCompleted);
    const pendingItems = mapped.filter((item) => !item.isCompleted);

    return {
      scopedMonTotal: mapped.length,
      allMonItems: mapped,
      activeMonItems: pendingItems,
      completedMonItems: completedItems,
    };
  }, [sheets, admChecklist, sessionFilter, effectiveMonCols]);

  const filteredMon = useMemo(() => {
    const q = searchMon.trim().toLowerCase();
    if (!q) return activeMonItems;
    return activeMonItems.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.tglCair.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.displayAdminNote.toLowerCase().includes(q)
    );
  }, [activeMonItems, searchMon]);

  const filteredCompletedMon = useMemo(() => {
    const q = searchCompletedMon.trim().toLowerCase();
    if (!q) return completedMonItems;
    return completedMonItems.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.tglCair.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.displayAdminNote.toLowerCase().includes(q)
    );
  }, [completedMonItems, searchCompletedMon]);

  const staffProgressSummary = useMemo(() => {
    let scopedStaff = sessionFilter.isStaffRestricted
      ? loggedInFieldStaff.filter(
          (staff) =>
            sessionFilter.matches(staff.name) ||
            (staff.assignedStaff &&
              staff.assignedStaff.toUpperCase() !== 'ALL' &&
              sessionFilter.matches(staff.assignedStaff))
        )
      : loggedInFieldStaff;

    if (sessionFilter.isStaffRestricted && scopedStaff.length === 0) {
      const displayName = String(profile.name || staffFilterName || '')
        .replace(/\s+/g, ' ')
        .trim()
        .toUpperCase();
      if (displayName) {
        scopedStaff = [
          {
            nik: String(profile.nik || '-').trim(),
            name: displayName,
            assignedStaff: profile.assignedStaff || '',
            position: profile.position || 'STAF LAPANG',
          },
        ];
      }
    }

    const rows = scopedStaff.map((staff) => {
      const matchedItems = sessionFilter.isStaffRestricted
        ? allMonItems.filter(
            (item) =>
              matchesFieldStaffAccount(item.namaStaf, staff) ||
              sessionFilter.matches(item.namaStaf)
          )
        : allMonItems.filter((item) =>
            matchesFieldStaffAccount(item.namaStaf, staff)
          );
      const capaian = matchedItems.filter((item) => item.isCompleted).length;
      const sisa = matchedItems.filter((item) => !item.isCompleted).length;
      return {
        nik: staff.nik,
        namaStaf: staff.name,
        jumlahMonitoring: capaian + sisa,
        capaianBulanIni: capaian,
        sisaBelumTermonitoring: sisa,
      };
    });

    const totals = rows.reduce(
      (acc, r) => ({
        jumlahMonitoring: acc.jumlahMonitoring + r.jumlahMonitoring,
        capaianBulanIni: acc.capaianBulanIni + r.capaianBulanIni,
        sisaBelumTermonitoring:
          acc.sisaBelumTermonitoring + r.sisaBelumTermonitoring,
      }),
      {
        jumlahMonitoring: 0,
        capaianBulanIni: 0,
        sisaBelumTermonitoring: 0,
      }
    );

    return { rows, totals };
  }, [loggedInFieldStaff, allMonItems, sessionFilter, staffFilterName, profile]);

  const handleVerifyCheck = (item: (typeof completedMonItems)[number]) => {
    if (!effectiveCanVerify || !onVerifyReturnMonitoring) return;
    const draftNote = (verifyDraftNotes[item.rowKey] || '').trim();
    if (!draftNote) {
      setVerifyWarningKey(item.rowKey);
      const inputEl = verifyInputRefs.current[item.rowKey];
      if (inputEl) inputEl.focus();
      return;
    }

    setVerifyWarningKey(null);
    setVerifyDraftNotes((prev) => {
      const next = { ...prev };
      delete next[item.rowKey];
      return next;
    });
    onVerifyReturnMonitoring(
      item.rowKey,
      draftNote,
      item.namaAnggota,
      item.center,
      item.namaStaf
    );
  };

  const doneAdmCount = filteredAdm.filter((i) => i.done).length;
  const pendingAdmTotalCount = useMemo(
    () => validAdm.filter((item) => !item.done).length,
    [validAdm]
  );
  const pendingMonTotalCount = activeMonItems.length;
  const completedMonTotalCount = completedMonItems.length;

  return (
    <section className="animate-view space-y-5">
      <div>
        <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
          Detail Administrasi &amp; Monitoring
        </h1>
        {staffFilterName && (
          <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
            Detail kekurangan yang harus dilengkapi oleh staf atas nama{' '}
            {staffFilterName}
          </p>
        )}
      </div>

      {/* 3 Kartu Ringkasan Administrasi & Monitoring (Sinkron Real-Time & Role-Based) */}
      <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
        {/* Monitoring Belum Selesai */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-amber-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Monitoring Belum Selesai
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-amber-50 text-amber-600 flex items-center justify-center shrink-0">
              <Clock className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-amber-700 leading-tight break-words">
              {formatNumberID(pendingMonTotalCount)} Item
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Perlu tindak lanjut staf
            </div>
          </div>
        </div>

        {/* Kekurangan Administrasi */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Kekurangan Administrasi
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <FileWarning className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {formatNumberID(pendingAdmTotalCount)} Berkas
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Berkas ADM belum lengkap
            </div>
          </div>
        </div>

        {/* Monitoring Terselesaikan */}
        <div className="col-span-2 md:col-span-1 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Monitoring Terselesaikan
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <CheckCircle2 className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatNumberID(completedMonTotalCount)} Item
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Status OKE / terverifikasi
            </div>
          </div>
        </div>
      </div>

      {/* Tabel 1: Detail Kekurangan ADM */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2.5">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Detail Kekurangan ADM
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-xs font-mono font-bold tabular-nums text-amber-800">
              {filteredAdm.length} berkas perlu dilengkapi
            </span>
            <span className="text-xs font-mono font-semibold tabular-nums text-slate-500">
              ({doneAdmCount} selesai)
            </span>
          </div>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              id="adm-search-input"
              type="text"
              value={admSearchQuery}
              onChange={(e) => setAdmSearchQuery(e.target.value)}
              placeholder="Cari anggota / center / keterangan..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        <div className="table-scroll-x w-full rounded-xl border border-slate-200 max-h-[420px] overflow-y-auto overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-amber-600 text-white sticky top-0 z-10">
              <tr>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Anggota
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Center
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Hari / Tgl
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Keterangan
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Staf
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Keterangan Manual
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Status
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredAdm.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-8 text-center text-slate-400">
                    {validAdm.length === 0
                      ? 'Tidak ada kekurangan administrasi tercatat.'
                      : 'Tidak ada data kekurangan ADM yang sesuai filter.'}
                  </td>
                </tr>
              ) : (
                filteredAdm.map((item) => (
                  <tr
                    key={item.rowKey}
                    className={
                      item.done
                        ? 'bg-teal-50/60 transition-colors'
                        : 'hover:bg-amber-50/40 transition-colors'
                    }
                  >
                    <td
                      className={`py-2 px-2.5 font-bold whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top ${
                        item.done ? 'line-through text-slate-400' : 'text-slate-900'
                      }`}
                    >
                      {item.namaAnggota}
                    </td>
                    <td className="py-2 px-2.5 text-center font-mono tabular-nums whitespace-nowrap align-top">
                      {item.center}
                    </td>
                    <td className="py-2 px-2.5 text-center whitespace-nowrap font-mono tabular-nums align-top">
                      {item.hariTgl}
                    </td>
                    <td className="py-2 px-2.5 whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                      <span
                        className={`inline-block px-2 py-0.5 rounded font-semibold whitespace-normal break-words ${
                          item.done
                            ? 'bg-teal-100 text-teal-800'
                            : 'bg-amber-100 text-amber-800'
                        }`}
                      >
                        {item.keterangan}
                      </span>
                    </td>
                    <td className="py-2 px-2.5 font-semibold text-slate-800 whitespace-nowrap align-top">
                      {item.namaStaf}
                    </td>
                    <td className="py-2 px-2.5 whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                      {effectiveReadOnly ? (
                        <span className="text-xs text-slate-600 whitespace-normal break-words">
                          {item.manualNote || '-'}
                        </span>
                      ) : (
                        <input
                          type="text"
                          value={item.manualNote}
                          onChange={(e) =>
                            onUpdateManualNote(item.rowKey, e.target.value)
                          }
                          placeholder="Catatan manual..."
                          className="w-full text-xs px-2 py-1.5 rounded-lg border border-slate-200 bg-white focus:border-teal-700 outline-none"
                        />
                      )}
                    </td>
                    <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                      {effectiveReadOnly ? (
                        <span
                          className={`inline-block px-2 py-0.5 rounded text-xs font-bold ${
                            item.done
                              ? 'bg-teal-100 text-teal-800'
                              : 'bg-slate-100 text-slate-600'
                          }`}
                        >
                          {item.done ? 'Selesai' : 'Belum'}
                        </span>
                      ) : (
                        <label className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]">
                          <input
                            type="checkbox"
                            checked={item.done}
                            onChange={(e) =>
                              onToggleDone(
                                item.rowKey,
                                e.target.checked,
                                'Kekurangan Adm',
                                item.namaAnggota,
                                item.center,
                                item.namaStaf,
                                item.keterangan
                              )
                            }
                            className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
                          />
                          <span
                            className={`text-xs font-bold ${
                              item.done ? 'text-teal-700' : 'text-slate-500'
                            }`}
                          >
                            {item.done ? 'Selesai' : 'Belum'}
                          </span>
                        </label>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Tabel 2: Rincian Monitoring (Daftar Perlu Dilengkapi) */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2.5">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rincian Monitoring
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-teal-50 border border-teal-200/80 text-xs font-mono font-bold tabular-nums text-[#0f5c63]">
              {filteredMon.length} perlu dilengkapi
            </span>
          </div>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchMon}
              onChange={(e) => setSearchMon(e.target.value)}
              placeholder="Cari anggota / pinjaman / center / staf..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        {/* Bar Pengaturan Referensi Kolom Dinamis (Khusus Manajer, Asmen, MSA/FSA) */}
        {effectiveCanVerify && (
          <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3 sm:p-3.5 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="inline-flex items-center gap-1.5 text-xs font-bold text-slate-800">
                <SlidersHorizontal className="w-3.5 h-3.5 text-[#0f5c63] shrink-0" />
                <span>Referensi Kolom DETAIL MONITORING</span>
              </div>
              <span className="text-[11px] font-semibold text-[#0f5c63] bg-white border border-teal-200/80 px-2 py-0.5 rounded-md tabular-nums">
                Center {effectiveMonCols.center} · Anggota{' '}
                {effectiveMonCols.namaAnggota} · Pinjaman{' '}
                {effectiveMonCols.jenisPinjaman} · Cair{' '}
                {effectiveMonCols.tanggalPencairan} · Staf{' '}
                {effectiveMonCols.namaStaf} · Poin {effectiveMonCols.poin} ·
                Catatan {effectiveMonCols.catatanAdmin} · Filter OKE{' '}
                {effectiveMonCols.statusMonitoring}
              </span>
            </div>

            <div className="flex flex-wrap items-end gap-2.5">
              {(
                [
                  { key: 'center', label: 'Center', placeholder: 'F' },
                  {
                    key: 'namaAnggota',
                    label: 'Nama Anggota',
                    placeholder: 'E',
                  },
                  {
                    key: 'jenisPinjaman',
                    label: 'Jenis Pinjaman',
                    placeholder: 'I',
                  },
                  {
                    key: 'tanggalPencairan',
                    label: 'Tgl Pencairan',
                    placeholder: 'H',
                  },
                  { key: 'namaStaf', label: 'Nama Staf', placeholder: 'N' },
                  { key: 'poin', label: 'Poin', placeholder: 'U' },
                  {
                    key: 'catatanAdmin',
                    label: 'Catatan Admin',
                    placeholder: 'R',
                  },
                  {
                    key: 'statusMonitoring',
                    label: 'Status (OKE)',
                    placeholder: 'Q',
                  },
                ] as {
                  key: keyof MonitoringColumnsConfig;
                  label: string;
                  placeholder: string;
                }[]
              ).map((field) => (
                <label key={field.key} className="flex flex-col gap-1">
                  <span className="text-[11px] font-semibold text-slate-600 whitespace-nowrap">
                    {field.label}
                  </span>
                  <input
                    type="text"
                    maxLength={3}
                    value={draftMonCols[field.key]}
                    onChange={(e) =>
                      handleMonColFieldChange(field.key, e.target.value)
                    }
                    placeholder={field.placeholder}
                    className="w-16 px-2 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
              ))}

              <div className="flex items-center gap-2 sm:ml-auto pt-1 sm:pt-0">
                <button
                  type="button"
                  onClick={handleApplyMonCols}
                  className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  Terapkan
                </button>
                <button
                  type="button"
                  onClick={handleResetMonCols}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset Default</span>
                </button>
              </div>
            </div>
          </div>
        )}

        <div className="table-scroll-x w-full rounded-xl border border-slate-200 max-h-[440px] overflow-y-auto overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Center
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Anggota
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Jenis Pinjaman
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Tanggal Cair
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Staf
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Poin
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Keterangan
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Status
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Catatan Admin
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredMon.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-8 text-center text-slate-400">
                    {scopedMonTotal > 0 && activeMonItems.length === 0
                      ? 'Seluruh berkas monitoring sudah selesai dilengkapi.'
                      : searchMon.trim()
                      ? 'Tidak ada data monitoring yang sesuai filter.'
                      : 'Belum ada data monitoring.'}
                  </td>
                </tr>
              ) : (
                filteredMon.map((item) => (
                  <tr
                    key={item.rowKey}
                    className={
                      item.returnedByAdmin
                        ? 'bg-rose-50/40 hover:bg-rose-50/70 transition-colors'
                        : 'hover:bg-teal-50/40 transition-colors'
                    }
                  >
                    <td className="py-2 px-2.5 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap align-top">
                      {item.center}
                    </td>
                    <td className="py-2 px-2.5 font-bold text-slate-900 whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                      {item.namaAnggota}
                    </td>
                    <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap align-top">
                      {item.jenisPinjaman}
                    </td>
                    <td className="py-2 px-2.5 text-center whitespace-nowrap font-mono tabular-nums align-top">
                      {item.tglCair}
                    </td>
                    <td className="py-2 px-2.5 font-semibold text-slate-800 whitespace-nowrap align-top">
                      {item.namaStaf}
                    </td>
                    <td className="py-2 px-2.5 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap align-top">
                      {item.poin || '-'}
                    </td>
                    <td className="py-2 px-2.5 whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                      {effectiveReadOnly ? (
                        <span className="text-xs text-slate-600 whitespace-normal break-words">
                          {item.manualNote || '-'}
                        </span>
                      ) : (
                        <input
                          type="text"
                          value={item.manualNote}
                          onChange={(e) =>
                            onUpdateManualNote(item.rowKey, e.target.value)
                          }
                          placeholder="Catatan manual..."
                          className="w-full text-xs px-2 py-1.5 rounded-lg border border-slate-200 bg-white focus:border-teal-700 outline-none"
                        />
                      )}
                    </td>
                    <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                      {effectiveReadOnly ? (
                        <span className="inline-block px-2 py-0.5 rounded text-xs font-bold bg-slate-100 text-slate-600">
                          Belum
                        </span>
                      ) : (
                        <label className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]">
                          <input
                            type="checkbox"
                            checked={item.done}
                            onChange={(e) =>
                              onToggleDone(
                                item.rowKey,
                                e.target.checked,
                                'Monitoring',
                                item.namaAnggota,
                                item.center,
                                item.namaStaf,
                                `Tgl Cair ${item.tglCair}`
                              )
                            }
                            className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
                          />
                          <span className="text-xs font-bold text-slate-500">
                            Belum
                          </span>
                        </label>
                      )}
                    </td>
                    <td className="py-2 px-2.5 whitespace-normal break-words min-w-[170px] max-w-[260px] leading-snug align-top">
                      {item.displayAdminNote ? (
                        item.returnedByAdmin ? (
                          <div className="space-y-0.5 rounded-lg bg-rose-50 border border-rose-200 px-2 py-1">
                            <div className="text-[10px] font-bold uppercase tracking-wide text-rose-700">
                              Dikembalikan Admin
                            </div>
                            <div className="text-xs font-semibold text-rose-900 whitespace-normal break-words">
                              {item.displayAdminNote}
                            </div>
                          </div>
                        ) : (
                          <span className="text-xs text-slate-700 whitespace-normal break-words">
                            {item.displayAdminNote}
                          </span>
                        )
                      ) : (
                        <span className="text-xs text-slate-400">-</span>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Tabel 3: Laporan Monitoring Terselesaikan (OKE / Selesai) */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2.5">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Laporan Monitoring Terselesaikan
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-xs font-mono font-bold tabular-nums text-emerald-700">
              {filteredCompletedMon.length} terselesaikan
            </span>
          </div>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchCompletedMon}
              onChange={(e) => setSearchCompletedMon(e.target.value)}
              placeholder="Cari anggota / pinjaman / center / staf..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-emerald-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        <div className="table-scroll-x w-full rounded-xl border border-slate-200 max-h-[380px] overflow-y-auto overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-emerald-700 text-white sticky top-0 z-10">
              <tr>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Center
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Anggota
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Jenis Pinjaman
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Tanggal Cair
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Staf
                </th>
                {effectiveCanVerify && (
                  <>
                    <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                      Verifikasi
                    </th>
                    <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                      Catatan Admin
                    </th>
                  </>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredCompletedMon.length === 0 ? (
                <tr>
                  <td
                    colSpan={effectiveCanVerify ? 7 : 5}
                    className="py-8 text-center text-slate-400"
                  >
                    {searchCompletedMon.trim()
                      ? 'Tidak ada laporan monitoring terselesaikan yang sesuai filter.'
                      : 'Belum ada data monitoring yang terselesaikan.'}
                  </td>
                </tr>
              ) : (
                filteredCompletedMon.map((item) => {
                  const draftNote = verifyDraftNotes[item.rowKey] || '';
                  const hasWarning = verifyWarningKey === item.rowKey;
                  return (
                    <tr
                      key={item.rowKey}
                      className="hover:bg-emerald-50/40 transition-colors"
                    >
                      <td className="py-2 px-2.5 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap align-top">
                        {item.center}
                      </td>
                      <td className="py-2 px-2.5 font-bold text-slate-900 whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                        {item.namaAnggota}
                      </td>
                      <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap align-top">
                        {item.jenisPinjaman}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap font-mono tabular-nums align-top">
                        {item.tglCair}
                      </td>
                      <td className="py-2 px-2.5 font-semibold text-slate-800 whitespace-nowrap align-top">
                        {item.namaStaf}
                      </td>
                      {effectiveCanVerify && (
                        <>
                          <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                            <label
                              className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]"
                              title="Isi Catatan Admin lalu centang untuk mengembalikan ke Rincian Monitoring"
                            >
                              <input
                                type="checkbox"
                                checked={false}
                                onChange={() => handleVerifyCheck(item)}
                                className="w-4 h-4 accent-rose-600 rounded cursor-pointer"
                              />
                              <span className="text-xs font-semibold text-slate-600">
                                Kembalikan
                              </span>
                            </label>
                          </td>
                          <td className="py-2 px-2.5 min-w-[190px] max-w-[260px] align-top">
                            <input
                              ref={(el) => {
                                verifyInputRefs.current[item.rowKey] = el;
                              }}
                              type="text"
                              value={draftNote}
                              onChange={(e) => {
                                const val = e.target.value;
                                setVerifyDraftNotes((prev) => ({
                                  ...prev,
                                  [item.rowKey]: val,
                                }));
                                if (hasWarning && val.trim()) {
                                  setVerifyWarningKey(null);
                                }
                              }}
                              placeholder="Tulis catatan revisi..."
                              className={`w-full text-xs px-2.5 py-1.5 rounded-lg border bg-white outline-none transition-colors ${
                                hasWarning
                                  ? 'border-rose-500 ring-1 ring-rose-300'
                                  : 'border-slate-200 focus:border-teal-700'
                              }`}
                            />
                            {hasWarning && (
                              <p className="text-[10px] font-semibold text-rose-600 mt-1">
                                Isi Catatan Admin sebelum mencentang Verifikasi.
                              </p>
                            )}
                          </td>
                        </>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Tabel 4: Rekap Progres Monitoring Staf */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2.5">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rekap Progres Monitoring Staf
            </h2>
            <span className="text-xs font-mono font-semibold tabular-nums text-slate-500">
              {staffProgressSummary.rows.length} Staf Lapang aktif
            </span>
          </div>
        </div>

        <div className="table-scroll-x w-full rounded-xl border border-slate-200 overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white">
              <tr>
                <th className="py-2.5 px-3 font-bold whitespace-nowrap">
                  Nama Staf
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  Jumlah Monitoring
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  Capaian Bulan Ini
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  Sisa / Belum Termonitoring
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {staffProgressSummary.rows.length === 0 ? (
                <tr>
                  <td colSpan={4} className="py-8 text-center text-slate-400">
                    Belum ada akun Staf Lapang yang terdaftar dan login di aplikasi.
                  </td>
                </tr>
              ) : (
                staffProgressSummary.rows.map((row) => (
                  <tr
                    key={`${row.nik}_${row.namaStaf}`}
                    className="hover:bg-slate-50/80 transition-colors"
                  >
                    <td className="py-2.5 px-3 font-bold text-slate-900 whitespace-nowrap">
                      {row.namaStaf}
                    </td>
                    <td className="py-2.5 px-3 text-center font-mono font-bold tabular-nums text-slate-800">
                      {row.jumlahMonitoring}
                    </td>
                    <td className="py-2.5 px-3 text-center font-mono font-bold tabular-nums text-emerald-700">
                      {row.capaianBulanIni}
                    </td>
                    <td
                      className={`py-2.5 px-3 text-center font-mono font-bold tabular-nums ${
                        row.sisaBelumTermonitoring > 0
                          ? 'text-amber-700'
                          : 'text-slate-500'
                      }`}
                    >
                      {row.sisaBelumTermonitoring}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
            {staffProgressSummary.rows.length > 0 && (
              <tfoot className="bg-slate-100/90 border-t-2 border-slate-200 text-slate-900">
                <tr>
                  <td className="py-2.5 px-3 font-extrabold whitespace-nowrap">
                    {sessionFilter.isStaffRestricted ? 'TOTAL' : 'TOTAL CABANG'}
                  </td>
                  <td className="py-2.5 px-3 text-center font-mono font-extrabold tabular-nums">
                    {staffProgressSummary.totals.jumlahMonitoring}
                  </td>
                  <td className="py-2.5 px-3 text-center font-mono font-extrabold tabular-nums text-emerald-800">
                    {staffProgressSummary.totals.capaianBulanIni}
                  </td>
                  <td className="py-2.5 px-3 text-center font-mono font-extrabold tabular-nums text-amber-800">
                    {staffProgressSummary.totals.sisaBelumTermonitoring}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
    </section>
  );
}
