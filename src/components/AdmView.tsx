import { useMemo, useRef, useState } from 'react';
import {
  CalendarDays,
  CheckCircle2,
  Clock,
  Download,
  FileWarning,
  RefreshCw,
  Search,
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
  getMonitoringAdminNoteExcel,
  getMonitoringCompletedAtExcel,
  getMonitoringKeteranganExcel,
  getMonitoringRowFields,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
  matchesStaffFilter,
  normalizeStaffName,
  sanitizeExcelColLetter,
  sanitizeMonitoringColumns,
} from '../utils/excelParser';
import {
  formatNumberID,
  formatTwoLineDateSearchText,
  getTodayIndonesianWeekday,
  normalizeIndonesianWeekday,
  parseAndFormatDateParts,
} from '../utils/formatters';
import { exportDetailMonitoringExcel } from '../utils/monitoringExcelExport';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';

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
    systemNote: string,
    manualNote?: string
  ) => void;
  onUpdateManualNote: (rowKey: string, note: string) => void;
  onVerifyReturnMonitoring?: (
    rowKey: string,
    adminNote: string,
    anggota: string,
    center: string,
    staffName: string
  ) => void;
  onSyncNow?: () => Promise<void> | void;
  isSyncing?: boolean;
  pendingSyncCount?: number;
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
  onSyncNow,
  isSyncing = false,
  pendingSyncCount = 0,
}: AdmViewProps) {
  const [admSearchQuery, setAdmSearchQuery] = useState<string>('');
  const [searchMon, setSearchMon] = useState<string>('');
  const [searchCompletedMon, setSearchCompletedMon] = useState<string>('');
  const [filterTodayOnly, setFilterTodayOnly] = useState<boolean>(false);
  const todayWeekday = useMemo(() => getTodayIndonesianWeekday(), []);
  const { getCustomHeader, tableCustomizations } = useTableCustomization();
  const completedKeteranganColLetter = useMemo(
    () =>
      sanitizeExcelColLetter(
        tableCustomizations['adm_monitoring_done']?.customMapping?.keterangan ||
          tableCustomizations['adm_monitoring_pending']?.customMapping?.keterangan,
        'R'
      ),
    [tableCustomizations]
  );
  const completedAtColLetter = useMemo(
    () =>
      sanitizeExcelColLetter(
        tableCustomizations['adm_monitoring_done']?.customMapping
          ?.tanggalPenyelesaian ||
          tableCustomizations['adm_monitoring_pending']?.customMapping
            ?.tanggalPenyelesaian,
        'V'
      ),
    [tableCustomizations]
  );
  const [verifyDraftNotes, setVerifyDraftNotes] = useState<
    Record<string, string>
  >({});
  const [verifyWarningKey, setVerifyWarningKey] = useState<string | null>(null);
  const verifyInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const [monNoteWarningKey, setMonNoteWarningKey] = useState<string | null>(
    null
  );
  const monNoteInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const [admNoteWarningKey, setAdmNoteWarningKey] = useState<string | null>(
    null
  );
  const admNoteInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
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
  const resolvedAdminNoteCol = useMemo(() => {
    const fromCustomPending =
      tableCustomizations['adm_monitoring_pending']?.customMapping?.catatanAdmin;
    const fromCustomDone =
      tableCustomizations['adm_monitoring_done']?.customMapping?.catatanAdmin;
    if (fromCustomPending) return sanitizeExcelColLetter(fromCustomPending, 'W');
    if (fromCustomDone) return sanitizeExcelColLetter(fromCustomDone, 'W');
    if (
      effectiveMonCols.catatanAdmin &&
      effectiveMonCols.catatanAdmin !== 'R'
    ) {
      return sanitizeExcelColLetter(effectiveMonCols.catatanAdmin, 'W');
    }
    return 'W';
  }, [tableCustomizations, effectiveMonCols.catatanAdmin]);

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
        const isDone = Boolean(checkState.done);
        const completedAt = isDone ? String(checkState.completedAt || '') : '';
        const completedAtSearch = formatTwoLineDateSearchText(completedAt);
        const scheduleDay =
          parseAndFormatDateParts(rawTgl)?.dayName ||
          normalizeIndonesianWeekday(rawTgl);

        return {
          rowKey,
          namaAnggota,
          center,
          rawTgl,
          scheduleDay,
          hariTglSearch: formatTwoLineDateSearchText(rawTgl),
          keterangan,
          namaStaf,
          done: isDone,
          completedAt,
          completedAtSearch,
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
    const base = filterTodayOnly
      ? validAdm.filter((item) => item.scheduleDay === todayWeekday)
      : validAdm;
    const q = admSearchQuery.trim().toLowerCase();
    if (!q) return base;
    return base.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.keterangan.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.hariTglSearch.toLowerCase().includes(q) ||
        item.completedAtSearch.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q)
    );
  }, [validAdm, admSearchQuery, filterTodayOnly, todayWeekday]);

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
        const excelAdminNote = getMonitoringAdminNoteExcel(
          r,
          resolvedAdminNoteCol
        );
        const displayAdminNote = savedAdminNote || excelAdminNote;
        const tglCairSearch = formatTwoLineDateSearchText(rawTglCair, hari);
        const liveCompletedAt = String(checkState.completedAt || '').trim();
        const excelCompletedAt = getMonitoringCompletedAtExcel(
          r,
          completedAtColLetter
        );
        const effectiveCompletedAt: unknown =
          liveCompletedAt || (isCompleted ? excelCompletedAt : '');
        const completedAtSearch =
          formatTwoLineDateSearchText(effectiveCompletedAt);
        const manualNote = String(checkState.note || '');
        const excelKeteranganNote = getMonitoringKeteranganExcel(
          r,
          completedKeteranganColLetter
        );
        const displayCompletedKeterangan =
          manualNote.trim() || excelKeteranganNote.trim();
        const scheduleDay =
          normalizeIndonesianWeekday(hari) ||
          parseAndFormatDateParts(rawTglCair)?.dayName ||
          '';

        return {
          rawRow: r,
          rowKey,
          center,
          namaAnggota,
          jenisPinjaman,
          rawTglCair,
          hari,
          scheduleDay,
          tglCairSearch,
          namaStaf,
          poin,
          statusMonitoring,
          colRNote,
          savedAdminNote,
          excelAdminNote,
          displayAdminNote,
          returnedByAdmin,
          isCompleted,
          completedAt: effectiveCompletedAt,
          completedAtSearch,
          done: Boolean(checkState.done),
          manualNote,
          excelKeteranganNote,
          displayCompletedKeterangan,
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
  }, [
    sheets,
    admChecklist,
    sessionFilter,
    effectiveMonCols,
    completedKeteranganColLetter,
    completedAtColLetter,
    resolvedAdminNoteCol,
  ]);

  const filteredMon = useMemo(() => {
    const base = filterTodayOnly
      ? activeMonItems.filter((item) => item.scheduleDay === todayWeekday)
      : activeMonItems;
    const q = searchMon.trim().toLowerCase();
    if (!q) return base;
    return base.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.displayAdminNote.toLowerCase().includes(q)
    );
  }, [activeMonItems, searchMon, filterTodayOnly, todayWeekday]);

  const filteredCompletedMon = useMemo(() => {
    const q = searchCompletedMon.trim().toLowerCase();
    if (!q) return completedMonItems;
    return completedMonItems.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.displayCompletedKeterangan.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.completedAtSearch.toLowerCase().includes(q) ||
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

  const triggerMonNoteRequired = (rowKey: string) => {
    setMonNoteWarningKey(rowKey);
    const inputEl = monNoteInputRefs.current[rowKey];
    if (inputEl) {
      inputEl.focus();
    }
  };

  const triggerAdmNoteRequired = (rowKey: string) => {
    setAdmNoteWarningKey(rowKey);
    const inputEl = admNoteInputRefs.current[rowKey];
    if (inputEl) {
      inputEl.focus();
    }
  };

  const handleDownloadMonitoringExcel = () => {
    if (allMonItems.length === 0) return;
    exportDetailMonitoringExcel(
      allMonItems.map((item) => ({
        rawRow: item.rawRow,
        isCompleted: item.isCompleted,
        manualNote: item.manualNote,
        excelKeteranganNote: item.excelKeteranganNote,
        completedAt: item.completedAt,
        adminNote: item.displayAdminNote,
      }))
    );
  };

  const doneAdmCount = filteredAdm.filter((i) => i.done).length;
  const pendingAdmTotalCount = useMemo(
    () => validAdm.filter((item) => !item.done).length,
    [validAdm]
  );
  const pendingMonTotalCount = activeMonItems.length;
  const completedMonTotalCount = completedMonItems.length;
  const todayPendingMonCount = useMemo(
    () =>
      activeMonItems.filter((item) => item.scheduleDay === todayWeekday).length,
    [activeMonItems, todayWeekday]
  );
  const todayPendingAdmCount = useMemo(
    () =>
      validAdm.filter(
        (item) => !item.done && item.scheduleDay === todayWeekday
      ).length,
    [validAdm, todayWeekday]
  );
  const todayAllAdmCount = useMemo(
    () => validAdm.filter((item) => item.scheduleDay === todayWeekday).length,
    [validAdm, todayWeekday]
  );

  return (
    <section className="animate-view space-y-5">
      <div className="flex flex-wrap items-start justify-between gap-2.5">
        <div className="min-w-0">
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
        {onSyncNow && (
          <button
            type="button"
            onClick={() => void onSyncNow()}
            disabled={isSyncing}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white hover:bg-teal-50 border border-slate-200 hover:border-teal-300 text-xs font-bold text-[#0f5c63] shadow-xs transition-colors cursor-pointer disabled:opacity-60 disabled:cursor-wait shrink-0 min-h-[34px]"
            title="Tarik ulang data terbaru Kekurangan ADM, Monitoring, dan Notifikasi dari server"
          >
            <RefreshCw
              className={`w-3.5 h-3.5 shrink-0 ${
                isSyncing ? 'animate-spin' : ''
              }`}
            />
            <span>{isSyncing ? 'Menyinkronkan...' : 'Segarkan'}</span>
            {pendingSyncCount > 0 && !isSyncing && (
              <span
                className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1 rounded-full bg-amber-100 text-amber-800 text-[10px] font-mono font-bold tabular-nums"
                title={`${pendingSyncCount} perubahan menunggu sinkronisasi`}
              >
                {pendingSyncCount}
              </span>
            )}
          </button>
        )}
      </div>

      {/* 4 Kartu Ringkasan Administrasi & Monitoring (Sinkron Real-Time, Role-Based & Responsive 2x2 Mobile / 4-Kolom Desktop) */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5 sm:gap-4">
        {/* Kartu 1: Monitoring Belum Selesai */}
        <div className="bg-white p-3 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-amber-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2 min-w-0">
          <div className="flex items-start justify-between gap-1.5 sm:gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Monitoring Belum Selesai
            </span>
            <div className="w-7 h-7 sm:w-9 sm:h-9 rounded-lg bg-amber-50 text-amber-600 flex items-center justify-center shrink-0">
              <Clock className="w-3.5 h-3.5 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-amber-700 leading-tight break-words">
              {formatNumberID(pendingMonTotalCount)} Item
            </div>
            <div className="text-[10px] sm:text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Perlu tindak lanjut staf
            </div>
          </div>
        </div>

        {/* Kartu 2: Kekurangan Administrasi */}
        <div className="bg-white p-3 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2 min-w-0">
          <div className="flex items-start justify-between gap-1.5 sm:gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Kekurangan Administrasi
            </span>
            <div className="w-7 h-7 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <FileWarning className="w-3.5 h-3.5 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {formatNumberID(pendingAdmTotalCount)} Berkas
            </div>
            <div className="text-[10px] sm:text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Berkas ADM belum lengkap
            </div>
          </div>
        </div>

        {/* Kartu 3: Monitoring Terselesaikan */}
        <div className="bg-white p-3 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2 min-w-0">
          <div className="flex items-start justify-between gap-1.5 sm:gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Monitoring Terselesaikan
            </span>
            <div className="w-7 h-7 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <CheckCircle2 className="w-3.5 h-3.5 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatNumberID(completedMonTotalCount)} Item
            </div>
            <div className="text-[10px] sm:text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Status OKE / terverifikasi
            </div>
          </div>
        </div>

        {/* Kartu 4 (Interaktif): Monitoring yang Bisa Diselesaikan Hari Ini (Toggle Filter Jadwal Hari Ini) */}
        <button
          type="button"
          onClick={() => setFilterTodayOnly((prev) => !prev)}
          aria-pressed={filterTodayOnly}
          className={`text-left w-full p-3 sm:p-4 rounded-xl border border-l-4 transition-all cursor-pointer select-none flex flex-col justify-between gap-2 min-w-0 active:scale-[0.99] ${
            filterTodayOnly
              ? 'bg-sky-50/85 border-sky-400 border-l-[#0f5c63] ring-2 ring-sky-500/75 shadow-md'
              : 'bg-white border-slate-200 border-l-sky-600 shadow-sm hover:shadow-md hover:border-sky-300'
          }`}
        >
          <div className="flex items-start justify-between gap-1.5 sm:gap-2 w-full">
            <div className="min-w-0 space-y-1">
              <div className="text-[11px] sm:text-xs font-semibold text-slate-600 leading-tight">
                Monitoring yang Bisa Diselesaikan Hari Ini
              </div>
              {todayWeekday && (
                <span
                  className={`inline-block px-1.5 py-0.5 rounded text-[10px] font-bold leading-none ${
                    filterTodayOnly
                      ? 'bg-[#0f5c63] text-white'
                      : 'bg-sky-100 text-sky-800'
                  }`}
                >
                  {todayWeekday}
                </span>
              )}
            </div>
            <div
              className={`w-7 h-7 sm:w-9 sm:h-9 rounded-lg flex items-center justify-center shrink-0 transition-colors ${
                filterTodayOnly
                  ? 'bg-[#0f5c63] text-white'
                  : 'bg-sky-50 text-sky-600'
              }`}
            >
              <CalendarDays className="w-3.5 h-3.5 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>

          <div className="w-full space-y-1.5">
            <div
              className={`grid grid-cols-2 divide-x ${
                filterTodayOnly ? 'divide-sky-300/80' : 'divide-slate-200'
              }`}
            >
              <div className="pr-1.5 sm:pr-2 min-w-0">
                <div className="text-[10px] font-semibold text-slate-500 leading-tight truncate">
                  Monitoring
                </div>
                <div className="text-sm sm:text-lg font-extrabold font-mono tabular-nums text-sky-700 leading-tight whitespace-nowrap mt-0.5">
                  {formatNumberID(todayPendingMonCount)}{' '}
                  <span className="text-[10px] sm:text-xs font-bold">Item</span>
                </div>
              </div>
              <div className="pl-1.5 sm:pl-2.5 min-w-0">
                <div className="text-[10px] font-semibold text-slate-500 leading-tight truncate">
                  ADM
                </div>
                <div className="text-sm sm:text-lg font-extrabold font-mono tabular-nums text-[#0f5c63] leading-tight whitespace-nowrap mt-0.5">
                  {formatNumberID(todayPendingAdmCount)}{' '}
                  <span className="text-[10px] sm:text-xs font-bold">Berkas</span>
                </div>
              </div>
            </div>
            <div
              className={`text-[10px] sm:text-[11px] font-semibold leading-snug ${
                filterTodayOnly ? 'text-[#0f5c63]' : 'text-sky-600/90'
              }`}
            >
              {filterTodayOnly
                ? 'Filter hari ini aktif · Klik untuk tampilkan semua'
                : 'Klik untuk filter jadwal hari ini'}
            </div>
          </div>
        </button>
      </div>

      {/* Tabel 1: Detail Kekurangan ADM */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Detail Kekurangan ADM
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-xs font-mono font-bold tabular-nums text-amber-800">
              {filteredAdm.length} berkas perlu dilengkapi
            </span>
            <span className="text-xs font-mono font-semibold tabular-nums text-slate-500">
              ({doneAdmCount} selesai)
            </span>
            {filterTodayOnly && (
              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-sky-100 border border-sky-300 text-[11px] font-bold text-[#0f5c63]">
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Jadwal {todayWeekday}</span>
              </span>
            )}
          </div>
          <div className="relative w-full sm:w-64 shrink-0">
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

        <TableFullscreenWrapper
          title="Detail Kekurangan ADM"
          subtitle={`${filteredAdm.length} berkas perlu dilengkapi · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[420px]"
          tableId="adm_kekurangan"
          defaultSheet="ADM"
          defaultStartCol="A"
          defaultEndCol="G"
          builtinColumns={[
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', lockMapping: true },
            { key: 'center', defaultLabel: 'Center', lockMapping: true },
            { key: 'hariTgl', defaultLabel: 'Hari / Tgl', lockMapping: true },
            { key: 'keterangan', defaultLabel: 'Keterangan', lockMapping: true },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', lockMapping: true },
            { key: 'keteranganManual', defaultLabel: 'Keterangan Manual', lockMapping: true },
            { key: 'status', defaultLabel: 'Status', lockMapping: true },
            { key: 'tanggalPenyelesaian', defaultLabel: 'Tanggal Penyelesaian', lockMapping: true },
          ]}
        >
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-amber-600 text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap sticky left-0 z-30 bg-amber-600 border-r border-white/15 sticky-col-shadow-dark">
                  {getCustomHeader('adm_kekurangan', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'center', 'Center')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'hariTgl', 'Hari / Tgl')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'keteranganManual', 'Keterangan Manual')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'status', 'Status')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'tanggalPenyelesaian', 'Tanggal Penyelesaian')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredAdm.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-8 text-center text-slate-400">
                    {filterTodayOnly && todayAllAdmCount === 0
                      ? 'Tidak ada jadwal untuk hari ini'
                      : validAdm.length === 0
                      ? 'Tidak ada kekurangan administrasi tercatat.'
                      : 'Tidak ada data kekurangan ADM yang sesuai filter.'}
                  </td>
                </tr>
              ) : (
                filteredAdm.map((item) => {
                  const hasNoteWarning = admNoteWarningKey === item.rowKey;
                  return (
                    <tr
                      key={item.rowKey}
                      className={
                        item.done
                          ? 'group bg-teal-50/60 transition-colors'
                          : 'group hover:bg-amber-50/40 transition-colors'
                      }
                    >
                      <td
                        className={`py-2 px-2.5 font-bold whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top sticky left-0 z-10 border-r border-slate-200/80 sticky-col-shadow ${
                          item.done
                            ? 'line-through text-slate-400 bg-teal-50'
                            : 'text-slate-900 bg-white group-hover:bg-amber-50'
                        }`}
                      >
                        {item.namaAnggota}
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono tabular-nums whitespace-nowrap align-top">
                        {item.center}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell value={item.rawTgl} />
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
                          <>
                            <input
                              ref={(el) => {
                                admNoteInputRefs.current[item.rowKey] = el;
                              }}
                              type="text"
                              value={item.manualNote}
                              onChange={(e) => {
                                const nextVal = e.target.value;
                                onUpdateManualNote(item.rowKey, nextVal);
                                if (hasNoteWarning && nextVal.trim()) {
                                  setAdmNoteWarningKey(null);
                                }
                              }}
                              placeholder="Catatan manual..."
                              className={`w-full text-xs px-2 py-1.5 rounded-lg border bg-white outline-none transition-colors ${
                                hasNoteWarning
                                  ? 'border-rose-500 ring-1 ring-rose-300'
                                  : 'border-slate-200 focus:border-teal-700'
                              }`}
                            />
                            {hasNoteWarning && (
                              <p className="text-[10px] font-semibold text-rose-600 mt-1">
                                Isi Keterangan sebelum mencentang Status.
                              </p>
                            )}
                          </>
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
                          <label
                            title="Isi Keterangan lalu centang untuk mengubah Status"
                            className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]"
                          >
                            <input
                              type="checkbox"
                              checked={item.done}
                              onChange={(e) => {
                                if (e.target.checked && !item.manualNote.trim()) {
                                  triggerAdmNoteRequired(item.rowKey);
                                  return;
                                }
                                if (hasNoteWarning) {
                                  setAdmNoteWarningKey(null);
                                }
                                onToggleDone(
                                  item.rowKey,
                                  e.target.checked,
                                  'Kekurangan Adm',
                                  item.namaAnggota,
                                  item.center,
                                  item.namaStaf,
                                  item.keterangan,
                                  item.manualNote
                                );
                              }}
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
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.done ? item.completedAt : ''}
                          dayClassName="text-teal-700"
                        />
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </TableFullscreenWrapper>
      </div>

      {/* Tabel 2: Rincian Monitoring (Daftar Perlu Dilengkapi) */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rincian Monitoring
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-teal-50 border border-teal-200/80 text-xs font-mono font-bold tabular-nums text-[#0f5c63]">
              {filteredMon.length} perlu dilengkapi
            </span>
            {filterTodayOnly && (
              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-sky-100 border border-sky-300 text-[11px] font-bold text-[#0f5c63]">
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Jadwal {todayWeekday}</span>
              </span>
            )}
          </div>
          <div className="flex flex-wrap sm:flex-nowrap items-stretch sm:items-center gap-2 w-full sm:w-auto min-w-0">
            <div className="relative flex-1 min-w-[180px] sm:flex-initial sm:w-64">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchMon}
                onChange={(e) => setSearchMon(e.target.value)}
                placeholder="Cari anggota / pinjaman / center / staf..."
                className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
              />
            </div>
            {!sessionFilter.isReadOnlyGuest && (
              <button
                type="button"
                onClick={handleDownloadMonitoringExcel}
                disabled={allMonItems.length === 0}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-200 disabled:text-slate-400 disabled:cursor-not-allowed text-white text-xs font-bold shadow-sm transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px] w-full sm:w-auto"
                title={
                  allMonItems.length === 0
                    ? 'Belum ada data monitoring untuk diunduh'
                    : `Unduh ${allMonItems.length} baris data monitoring (Belum Selesai & Terselesaikan) ke format Excel (.xlsx)`
                }
              >
                <Download className="w-3.5 h-3.5 shrink-0" />
                <span>Download Excel</span>
              </button>
            )}
          </div>
        </div>

        <TableFullscreenWrapper
          title="Rincian Monitoring"
          subtitle={`${filteredMon.length} perlu dilengkapi · Kolom Center & Nama Anggota terkunci`}
          maxHeightClass="max-h-[440px]"
          tableId="adm_monitoring_pending"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="W"
          builtinColumns={[
            { key: 'center', defaultLabel: 'Center', colLetter: effectiveMonCols.center },
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', colLetter: effectiveMonCols.namaAnggota },
            { key: 'jenisPinjaman', defaultLabel: 'Jenis Pinjaman', colLetter: effectiveMonCols.jenisPinjaman },
            { key: 'tanggalPencairan', defaultLabel: 'Tanggal Cair', colLetter: effectiveMonCols.tanggalPencairan },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', colLetter: effectiveMonCols.namaStaf },
            { key: 'poin', defaultLabel: 'Poin', colLetter: effectiveMonCols.poin },
            { key: 'keterangan', defaultLabel: 'Keterangan', colLetter: completedKeteranganColLetter },
            { key: 'tanggalPenyelesaian', defaultLabel: 'Tanggal Penyelesaian', colLetter: completedAtColLetter },
            { key: 'status', defaultLabel: 'Status', lockMapping: true },
            { key: 'catatanAdmin', defaultLabel: 'Catatan Admin', colLetter: resolvedAdminNoteCol },
            { key: 'statusMonitoring', defaultLabel: 'Filter Status OKE', colLetter: effectiveMonCols.statusMonitoring },
          ]}
          getSaveTableCustomizationExtraConfig={(entry) => {
            if (!entry.useRangeMode && entry.customMapping) {
              const m = entry.customMapping;
              const hasAnyChange = (
                Object.keys(DEFAULT_MONITORING_COLUMNS) as (keyof MonitoringColumnsConfig)[]
              ).some((k) => m[k] && m[k] !== effectiveMonCols[k]);
              if (hasAnyChange) {
                return {
                  monitoringColumns: sanitizeMonitoringColumns({
                    ...effectiveMonCols,
                    ...(m.center ? { center: m.center } : {}),
                    ...(m.namaAnggota ? { namaAnggota: m.namaAnggota } : {}),
                    ...(m.jenisPinjaman ? { jenisPinjaman: m.jenisPinjaman } : {}),
                    ...(m.tanggalPencairan ? { tanggalPencairan: m.tanggalPencairan } : {}),
                    ...(m.namaStaf ? { namaStaf: m.namaStaf } : {}),
                    ...(m.poin ? { poin: m.poin } : {}),
                    ...(m.catatanAdmin ? { catatanAdmin: m.catatanAdmin } : {}),
                    ...(m.statusMonitoring ? { statusMonitoring: m.statusMonitoring } : {}),
                  }),
                };
              }
            }
            return undefined;
          }}
          getResetTableCustomizationExtraConfig={() => ({
            monitoringColumns: { ...DEFAULT_MONITORING_COLUMNS },
          })}
        >
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 px-2 font-bold text-center whitespace-nowrap w-[54px] min-w-[54px] max-w-[54px] sticky left-0 z-30 bg-[#0f5c63] border-r border-white/10">
                  {getCustomHeader('adm_monitoring_pending', 'center', 'Center')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap sticky left-[54px] z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[130px] max-w-[210px]">
                  {getCustomHeader('adm_monitoring_pending', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'tanggalPencairan', 'Tanggal Cair')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'poin', 'Poin')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'status', 'Status')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'catatanAdmin', 'Catatan Admin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredMon.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-8 text-center text-slate-400">
                    {filterTodayOnly && todayPendingMonCount === 0
                      ? 'Tidak ada jadwal untuk hari ini'
                      : scopedMonTotal > 0 && activeMonItems.length === 0
                      ? 'Seluruh berkas monitoring sudah selesai dilengkapi.'
                      : searchMon.trim()
                      ? 'Tidak ada data monitoring yang sesuai filter.'
                      : 'Belum ada data monitoring.'}
                  </td>
                </tr>
              ) : (
                filteredMon.map((item) => {
                  const hasNoteWarning = monNoteWarningKey === item.rowKey;
                  return (
                    <tr
                      key={item.rowKey}
                      className={
                        item.returnedByAdmin || Boolean(item.displayAdminNote.trim())
                          ? 'group bg-rose-50/40 hover:bg-rose-50/70 transition-colors'
                          : 'group hover:bg-teal-50/40 transition-colors'
                      }
                    >
                      <td
                        className={`py-2 px-2 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap align-top w-[54px] min-w-[54px] max-w-[54px] sticky left-0 z-10 border-r border-slate-100 ${
                          item.returnedByAdmin || Boolean(item.displayAdminNote.trim())
                            ? 'bg-rose-50'
                            : 'bg-white group-hover:bg-teal-50'
                        }`}
                      >
                        {item.center}
                      </td>
                      <td
                        className={`py-2 px-2.5 font-bold text-slate-900 whitespace-normal break-words min-w-[130px] max-w-[210px] leading-snug align-top sticky left-[54px] z-10 border-r border-slate-200/80 sticky-col-shadow ${
                          item.returnedByAdmin || Boolean(item.displayAdminNote.trim())
                            ? 'bg-rose-50'
                            : 'bg-white group-hover:bg-teal-50'
                        }`}
                      >
                        {item.namaAnggota}
                      </td>
                      <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap align-top">
                        {item.jenisPinjaman}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.rawTglCair}
                          fallbackWeekday={item.hari}
                        />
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
                          <>
                            <input
                              ref={(el) => {
                                monNoteInputRefs.current[item.rowKey] = el;
                              }}
                              type="text"
                              value={item.manualNote}
                              onChange={(e) => {
                                const nextVal = e.target.value;
                                onUpdateManualNote(item.rowKey, nextVal);
                                if (hasNoteWarning && nextVal.trim()) {
                                  setMonNoteWarningKey(null);
                                }
                              }}
                              placeholder="Catatan manual..."
                              className={`w-full text-xs px-2 py-1.5 rounded-lg border bg-white outline-none transition-colors ${
                                hasNoteWarning
                                  ? 'border-rose-500 ring-1 ring-rose-300'
                                  : 'border-slate-200 focus:border-teal-700'
                              }`}
                            />
                            {hasNoteWarning && (
                              <p className="text-[10px] font-semibold text-rose-600 mt-1">
                                Isi Keterangan sebelum mencentang Status.
                              </p>
                            )}
                          </>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        {effectiveReadOnly ? (
                          <span className="inline-block px-2 py-0.5 rounded text-xs font-bold bg-slate-100 text-slate-600">
                            Belum
                          </span>
                        ) : (
                          <label
                            title="Isi Keterangan lalu centang untuk menandai monitoring selesai"
                            className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]"
                          >
                            <input
                              type="checkbox"
                              checked={item.done}
                              onChange={(e) => {
                                if (e.target.checked && !item.manualNote.trim()) {
                                  triggerMonNoteRequired(item.rowKey);
                                  return;
                                }
                                if (hasNoteWarning) {
                                  setMonNoteWarningKey(null);
                                }
                                onToggleDone(
                                  item.rowKey,
                                  e.target.checked,
                                  'Monitoring',
                                  item.namaAnggota,
                                  item.center,
                                  item.namaStaf,
                                  `Tgl Cair ${item.tglCairSearch || '-'}`,
                                  item.manualNote
                                );
                              }}
                              className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
                            />
                            <span className="text-xs font-bold text-slate-500">
                              Belum
                            </span>
                          </label>
                        )}
                      </td>
                      <td className="py-2 px-2.5 whitespace-normal break-words min-w-[170px] max-w-[260px] leading-snug align-top">
                        {item.displayAdminNote.trim() ? (
                          <div className="rounded-lg bg-rose-50 border border-rose-200 px-2 py-1 text-xs font-semibold text-rose-900 whitespace-normal break-words">
                            {item.displayAdminNote.trim()}
                          </div>
                        ) : (
                          <span className="text-xs text-slate-400">-</span>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </TableFullscreenWrapper>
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

        <TableFullscreenWrapper
          title="Laporan Monitoring Terselesaikan"
          subtitle={`${filteredCompletedMon.length} terselesaikan · Kolom Center & Nama Anggota terkunci`}
          maxHeightClass="max-h-[380px]"
          tableId="adm_monitoring_done"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="W"
          builtinColumns={[
            { key: 'center', defaultLabel: 'Center', colLetter: effectiveMonCols.center },
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', colLetter: effectiveMonCols.namaAnggota },
            { key: 'jenisPinjaman', defaultLabel: 'Jenis Pinjaman', colLetter: effectiveMonCols.jenisPinjaman },
            { key: 'tanggalPencairan', defaultLabel: 'Tanggal Cair', colLetter: effectiveMonCols.tanggalPencairan },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', colLetter: effectiveMonCols.namaStaf },
            { key: 'poin', defaultLabel: 'Poin', colLetter: effectiveMonCols.poin },
            { key: 'keterangan', defaultLabel: 'Keterangan', colLetter: completedKeteranganColLetter },
            { key: 'tanggalPenyelesaian', defaultLabel: 'Tanggal Penyelesaian', colLetter: completedAtColLetter },
            { key: 'verifikasi', defaultLabel: 'Verifikasi', lockMapping: true },
            { key: 'catatanAdmin', defaultLabel: 'Catatan Admin', colLetter: resolvedAdminNoteCol },
            { key: 'statusMonitoring', defaultLabel: 'Filter Status OKE', colLetter: effectiveMonCols.statusMonitoring },
          ]}
          getSaveTableCustomizationExtraConfig={(entry) => {
            if (!entry.useRangeMode && entry.customMapping) {
              const m = entry.customMapping;
              const hasAnyChange = (
                Object.keys(DEFAULT_MONITORING_COLUMNS) as (keyof MonitoringColumnsConfig)[]
              ).some((k) => m[k] && m[k] !== effectiveMonCols[k]);
              if (hasAnyChange) {
                return {
                  monitoringColumns: sanitizeMonitoringColumns({
                    ...effectiveMonCols,
                    ...(m.center ? { center: m.center } : {}),
                    ...(m.namaAnggota ? { namaAnggota: m.namaAnggota } : {}),
                    ...(m.jenisPinjaman ? { jenisPinjaman: m.jenisPinjaman } : {}),
                    ...(m.tanggalPencairan ? { tanggalPencairan: m.tanggalPencairan } : {}),
                    ...(m.namaStaf ? { namaStaf: m.namaStaf } : {}),
                    ...(m.poin ? { poin: m.poin } : {}),
                    ...(m.catatanAdmin ? { catatanAdmin: m.catatanAdmin } : {}),
                    ...(m.statusMonitoring ? { statusMonitoring: m.statusMonitoring } : {}),
                  }),
                };
              }
            }
            return undefined;
          }}
          getResetTableCustomizationExtraConfig={() => ({
            monitoringColumns: { ...DEFAULT_MONITORING_COLUMNS },
          })}
        >
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-emerald-700 text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 px-2 font-bold text-center whitespace-nowrap w-[54px] min-w-[54px] max-w-[54px] sticky left-0 z-30 bg-emerald-700 border-r border-white/10">
                  {getCustomHeader('adm_monitoring_done', 'center', 'Center')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap sticky left-[54px] z-30 bg-emerald-700 border-r border-white/15 sticky-col-shadow-dark min-w-[130px] max-w-[210px]">
                  {getCustomHeader('adm_monitoring_done', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'tanggalPencairan', 'Tanggal Cair')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'tanggalPenyelesaian', 'Tanggal Penyelesaian')}
                </th>
                {effectiveCanVerify && (
                  <>
                    <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                      {getCustomHeader('adm_monitoring_done', 'verifikasi', 'Verifikasi')}
                    </th>
                    <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                      {getCustomHeader('adm_monitoring_done', 'catatanAdmin', 'Catatan Admin')}
                    </th>
                  </>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredCompletedMon.length === 0 ? (
                <tr>
                  <td
                    colSpan={effectiveCanVerify ? 9 : 7}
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
                  const cleanCompletedKeterangan = item.displayCompletedKeterangan;
                  return (
                    <tr
                      key={item.rowKey}
                      className="group hover:bg-emerald-50/40 transition-colors"
                    >
                      <td className="py-2 px-2 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap align-top w-[54px] min-w-[54px] max-w-[54px] sticky left-0 z-10 bg-white group-hover:bg-emerald-50 border-r border-slate-100">
                        {item.center}
                      </td>
                      <td className="py-2 px-2.5 font-bold text-slate-900 whitespace-normal break-words min-w-[130px] max-w-[210px] leading-snug align-top sticky left-[54px] z-10 bg-white group-hover:bg-emerald-50 border-r border-slate-200/80 sticky-col-shadow">
                        {item.namaAnggota}
                      </td>
                      <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap align-top">
                        {item.jenisPinjaman}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.rawTglCair}
                          fallbackWeekday={item.hari}
                        />
                      </td>
                      <td className="py-2 px-2.5 font-semibold text-slate-800 whitespace-nowrap align-top">
                        {item.namaStaf}
                      </td>
                      <td className="py-2 px-2.5 min-w-[160px] max-w-[260px] whitespace-normal break-words leading-snug align-top">
                        {cleanCompletedKeterangan ? (
                          <span className="text-xs text-slate-700 whitespace-normal break-words">
                            {cleanCompletedKeterangan}
                          </span>
                        ) : (
                          <span className="text-xs text-slate-400">-</span>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.completedAt}
                          dayClassName="text-emerald-700"
                        />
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
        </TableFullscreenWrapper>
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

        <TableFullscreenWrapper
          title="Rekap Progres Monitoring Staf"
          subtitle={`${staffProgressSummary.rows.length} Staf Lapang aktif · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[420px]"
          tableId="adm_rekap_monitoring"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="N"
          builtinColumns={[
            { key: 'namaStaf', defaultLabel: 'Nama Staf', lockMapping: true },
            { key: 'jumlahMonitoring', defaultLabel: 'Jumlah Monitoring', lockMapping: true },
            { key: 'capaianBulanIni', defaultLabel: 'Capaian Bulan Ini', lockMapping: true },
            { key: 'sisaBelum', defaultLabel: 'Sisa / Belum Termonitoring', lockMapping: true },
          ]}
        >
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 px-3 font-bold whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark">
                  {getCustomHeader('adm_rekap_monitoring', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_rekap_monitoring', 'jumlahMonitoring', 'Jumlah Monitoring')}
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_rekap_monitoring', 'capaianBulanIni', 'Capaian Bulan Ini')}
                </th>
                <th className="py-2.5 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_rekap_monitoring', 'sisaBelum', 'Sisa / Belum Termonitoring')}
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
                    className="group hover:bg-slate-50/80 transition-colors"
                  >
                    <td className="py-2.5 px-3 font-bold text-slate-900 whitespace-nowrap sticky left-0 z-10 bg-white group-hover:bg-slate-50 border-r border-slate-200/80 sticky-col-shadow">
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
              <tfoot className="bg-slate-100 border-t-2 border-slate-200 text-slate-900 sticky bottom-0 z-20">
                <tr>
                  <td className="py-2.5 px-3 font-extrabold whitespace-nowrap sticky left-0 z-30 bg-slate-100 border-r border-slate-200 sticky-col-shadow">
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
        </TableFullscreenWrapper>
      </div>
    </section>
  );
}
