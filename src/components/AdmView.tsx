import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  CalendarDays,
  CheckCircle2,
  ChevronRight,
  Clock,
  Download,
  FileSpreadsheet,
  FileWarning,
  RefreshCw,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  X,
  XCircle,
} from 'lucide-react';
import type {
  AdmChecklistMap,
  AdmLocalDraftMap,
  ExcelSheetsMap,
  MonitoringColumnsConfig,
  UserProfile,
} from '../types/branch';
import {
  buildMonitoringCarryoverKey,
  buildStableAdmChecklistKey,
  buildStableAdmKekuranganKey,
  createGlobalStaffSessionFilter,
  DEFAULT_MONITORING_COLUMNS,
  getAdmChecklistEntry,
  getMonitoringAdminNoteExcel,
  getMonitoringCompletedAtExcel,
  getMonitoringKeteranganExcel,
  getMonitoringRowFields,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
  matchesStaffFilter,
  type MonitoringSyncResetMode,
  normalizeStaffName,
  sanitizeExcelColLetter,
  sanitizeMonitoringColumns,
} from '../utils/excelParser';
import {
  extractExcelYearMonth,
  formatCtrLabel,
  formatIsoDateToDisplayLabel,
  formatNumberID,
  formatTwoLineDateSearchText,
  getTodayIndonesianWeekday,
  isExcelDateMatchingIso,
  normalizeIndonesianWeekday,
  parseAndFormatDateParts,
} from '../utils/formatters';
import { exportDetailKekuranganAdmExcel } from '../utils/admKekuranganExcelExport';
import { exportDetailMonitoringExcel } from '../utils/monitoringExcelExport';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { DisbursementDatePicker } from './DisbursementDatePicker';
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
  admLocalDrafts?: AdmLocalDraftMap;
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
    manualNote?: string,
    legacyKey?: string,
    monitoringKey?: string,
    adminNote?: string
  ) => void;
  onUpdateManualNote: (rowKey: string, note: string) => void;
  onUploadDrafts?: () => Promise<void> | void;
  isUploadingDrafts?: boolean;
  onVerifyReturnMonitoring?: (
    rowKey: string,
    adminNote: string,
    anggota: string,
    center: string,
    staffName: string
  ) => void;
  onApproveAdmKekurangan?: (
    rowKey: string,
    anggota: string,
    center: string,
    jenisKeterangan: string,
    manualNoteFallback?: string,
    legacyKey?: string,
    baseStableKey?: string
  ) => void;
  onRejectAdmKekurangan?: (
    rowKey: string,
    adminNote: string,
    anggota: string,
    center: string,
    staffName: string,
    manualNoteFallback?: string,
    legacyKey?: string,
    baseStableKey?: string
  ) => void;
  canResetAdmKekurangan?: boolean;
  onResetAdmKekurangan?: () => Promise<boolean | void> | boolean | void;
  isResettingAdmKekurangan?: boolean;
  canSyncOrResetMonitoring?: boolean;
  onSyncOrResetMonitoring?: (mode: MonitoringSyncResetMode) => Promise<void> | void;
  isSyncingOrResettingMonitoring?: boolean;
  savedMonitoringHistoryCount?: number;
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
  admLocalDrafts = {},
  readOnly = false,
  canVerifyMonitoring = false,
  loggedInFieldStaff = [],
  monitoringColumns,
  onApplyMonitoringColumns,
  onResetMonitoringColumns,
  onToggleDone,
  onUpdateManualNote,
  onUploadDrafts,
  isUploadingDrafts = false,
  onVerifyReturnMonitoring,
  onApproveAdmKekurangan,
  onRejectAdmKekurangan,
  canResetAdmKekurangan = false,
  onResetAdmKekurangan,
  isResettingAdmKekurangan = false,
  canSyncOrResetMonitoring = false,
  onSyncOrResetMonitoring,
  isSyncingOrResettingMonitoring = false,
  savedMonitoringHistoryCount = 0,
  onSyncNow,
  isSyncing = false,
  pendingSyncCount = 0,
}: AdmViewProps) {
  const [admSearchQuery, setAdmSearchQuery] = useState<string>('');
  const [searchMon, setSearchMon] = useState<string>('');
  const [searchCompletedMon, setSearchCompletedMon] = useState<string>('');
  const [completedDateIso, setCompletedDateIso] = useState<string>('');
  const [filterTodayOnly, setFilterTodayOnly] = useState<boolean>(false);
  const [selectedMonth, setSelectedMonth] = useState<string>('ALL');
  const [showSyncResetModal, setShowSyncResetModal] = useState<boolean>(false);
  const [showResetAdmModal, setShowResetAdmModal] = useState<boolean>(false);
  const [pendingSyncResetMode, setPendingSyncResetMode] =
    useState<MonitoringSyncResetMode | null>(null);
  const todayWeekday = useMemo(() => getTodayIndonesianWeekday(), []);
  const normTodayWeekday = useMemo(
    () => normalizeIndonesianWeekday(todayWeekday).trim().toLowerCase(),
    [todayWeekday]
  );
  const draftCount = useMemo(
    () => Object.keys(admLocalDrafts || {}).length,
    [admLocalDrafts]
  );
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
  const [rejectingAdmKey, setRejectingAdmKey] = useState<string | null>(null);
  const [admRejectNotes, setAdmRejectNotes] = useState<Record<string, string>>(
    {}
  );
  const [admRejectWarningKey, setAdmRejectWarningKey] = useState<string | null>(
    null
  );
  const admRejectInputRefs = useRef<Record<string, HTMLInputElement | null>>(
    {}
  );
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
  const effectiveCanSyncOrReset =
    canSyncOrResetMonitoring && effectiveCanVerify && Boolean(onSyncOrResetMonitoring);
  const effectiveCanResetAdmKekurangan =
    canResetAdmKekurangan && effectiveCanVerify && Boolean(onResetAdmKekurangan);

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

  const allScopedAdm = useMemo(() => {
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

        const colHeaders = Array.isArray(r._colHeaders) ? r._colHeaders : [];
        const getNamedExcelVal = (headerCandidates: string[]): unknown => {
          const upperSet = new Set(headerCandidates.map((h) => h.toUpperCase()));
          for (const key of headerCandidates) {
            if (r[key] !== undefined && r[key] !== null && String(r[key]).trim() !== '') {
              return r[key];
            }
          }
          for (let cIdx = 0; cIdx < colHeaders.length; cIdx++) {
            const hdr = String(colHeaders[cIdx] ?? '').trim().toUpperCase();
            if (upperSet.has(hdr) && cols[cIdx] !== undefined && cols[cIdx] !== null && String(cols[cIdx]).trim() !== '') {
              return cols[cIdx];
            }
          }
          return '';
        };

        const col6Header = String(colHeaders[6] ?? '').trim().toUpperCase();
        const namedPoinVal = getNamedExcelVal(['POIN', 'Poin', 'POINT', 'Point']);
        const poin = String(
          namedPoinVal !== ''
            ? namedPoinVal
            : col6Header !== 'KETERANGAN MANUAL' &&
              cols[6] !== undefined &&
              cols[6] !== null &&
              String(cols[6]).trim() !== ''
            ? cols[6]
            : ''
        ).trim();

        const excelManualNote = String(
          getNamedExcelVal(['KETERANGAN MANUAL', 'Keterangan Manual'])
        ).trim();
        const excelStatusText = String(
          getNamedExcelVal(['STATUS', 'Status'])
        ).trim();
        const excelCompletedAt = getNamedExcelVal([
          'TANGGAL PENYELESAIAN',
          'Tanggal Penyelesaian',
        ]);
        const excelAdminNote = String(
          getNamedExcelVal(['CATATAN ADMIN', 'Catatan Admin'])
        ).trim();
        const excelVerifyText = String(
          getNamedExcelVal(['VERIFIKASI ADMIN', 'Verifikasi Admin'])
        ).trim();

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
        const savedCheckEntry = getAdmChecklistEntry(
          admChecklist,
          stableKey,
          baseStableKey,
          legacyKey
        );
        const checkState = savedCheckEntry || { done: false, note: '' };
        const draftEntry =
          admLocalDrafts[stableKey] || admLocalDrafts[baseStableKey];
        const isDraft = Boolean(draftEntry);

        const excelStatusNorm = excelStatusText.toLowerCase();
        const isExcelDone =
          excelStatusNorm === 'sudah' ||
          excelStatusNorm === 'selesai' ||
          excelStatusNorm === 'oke' ||
          excelStatusNorm === 'ok';
        const isExcelVerified =
          excelVerifyText.toLowerCase() === 'ok' ||
          excelVerifyText.toLowerCase().includes('terverifikasi');

        const returnedByAdmin = Boolean(checkState.returnedByAdmin);
        const verifiedByAdmin =
          savedCheckEntry?.verifiedByAdmin !== undefined
            ? Boolean(savedCheckEntry.verifiedByAdmin)
            : isExcelVerified;
        const isDone =
          savedCheckEntry !== undefined
            ? Boolean(savedCheckEntry.done)
            : isExcelDone;

        const completedAt: unknown = isDraft
          ? String(draftEntry?.completedAt || '')
          : isDone
          ? String(checkState.completedAt || '') || excelCompletedAt
          : '';
        const completedAtSearch = formatTwoLineDateSearchText(completedAt);
        const scheduleDay =
          parseAndFormatDateParts(rawTgl)?.dayName ||
          normalizeIndonesianWeekday(rawTgl);
        const admYearMonth = extractExcelYearMonth(rawTgl);
        const savedNote = String(
          admChecklist[stableKey]?.note ?? checkState.note ?? ''
        );
        const manualNote = draftEntry
          ? String(draftEntry.manualNote || '')
          : savedNote || excelManualNote;
        const savedAdminNote =
          savedCheckEntry?.adminNote !== undefined
            ? String(savedCheckEntry.adminNote || '').trim()
            : '';
        const adminNote =
          savedCheckEntry?.adminNote !== undefined
            ? savedAdminNote
            : excelAdminNote;

        return {
          rawRow: r,
          rowKey: stableKey,
          baseStableKey,
          legacyKey,
          namaAnggota,
          center,
          rawTgl,
          monthKey: admYearMonth?.key || '',
          monthLabel: admYearMonth?.label || '',
          monthSort: admYearMonth?.sortValue || 0,
          scheduleDay,
          isTodaySchedule:
            Boolean(normTodayWeekday) &&
            normalizeIndonesianWeekday(scheduleDay).trim().toLowerCase() ===
              normTodayWeekday,
          hariTglSearch: formatTwoLineDateSearchText(rawTgl),
          keterangan,
          namaStaf,
          poin,
          done: isDone,
          isDraft,
          verifiedByAdmin,
          returnedByAdmin,
          adminNote,
          excelManualNote,
          excelStatusText,
          excelCompletedAt,
          excelAdminNote,
          completedAt,
          completedAtSearch,
          manualNote,
        };
      })
      .filter(
        (item) =>
          item.namaStaf !== '' &&
          item.namaAnggota !== '' &&
          !isSummaryRow(item.namaAnggota) &&
          sessionFilter.matches(item.namaStaf)
      );
  }, [sheets, admChecklist, admLocalDrafts, sessionFilter, normTodayWeekday]);

  const validAdm = useMemo(
    () => allScopedAdm.filter((item) => !item.verifiedByAdmin),
    [allScopedAdm]
  );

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
        const legacyKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
          /[^a-zA-Z0-9_]/g,
          '_'
        );
        const stableKey = buildStableAdmChecklistKey(
          'Monitoring',
          namaAnggota,
          center
        );
        const monitoringKey = buildMonitoringCarryoverKey(r, effectiveMonCols);
        const checkState = getAdmChecklistEntry(
          admChecklist,
          stableKey,
          legacyKey
        ) || { done: false, note: '' };
        const activeChecklistKey = admChecklist[stableKey]?.done
          ? stableKey
          : admChecklist[legacyKey]?.done
          ? legacyKey
          : stableKey;
        const draftEntry = admLocalDrafts[stableKey];
        const isDraft = Boolean(draftEntry);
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
        const manualNote = draftEntry
          ? String(draftEntry.manualNote || '')
          : String(admChecklist[stableKey]?.note ?? checkState.note ?? '');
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
        const monYearMonth = extractExcelYearMonth(rawTglCair);

        return {
          rawRow: r,
          rowKey: stableKey,
          legacyKey,
          monitoringKey,
          activeChecklistKey,
          center,
          namaAnggota,
          jenisPinjaman,
          rawTglCair,
          monthKey: monYearMonth?.key || '',
          monthLabel: monYearMonth?.label || '',
          monthSort: monYearMonth?.sortValue || 0,
          hari,
          scheduleDay,
          isTodaySchedule:
            Boolean(normTodayWeekday) &&
            normalizeIndonesianWeekday(scheduleDay).trim().toLowerCase() ===
              normTodayWeekday,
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
          isDraft,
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
    admLocalDrafts,
    sessionFilter,
    effectiveMonCols,
    completedKeteranganColLetter,
    completedAtColLetter,
    resolvedAdminNoteCol,
    normTodayWeekday,
  ]);

  const monthOptions = useMemo(() => {
    const map = new Map<
      string,
      { key: string; label: string; sortValue: number }
    >();
    const collect = (
      item: { monthKey: string; monthLabel: string; monthSort: number }
    ) => {
      if (!item.monthKey || !item.monthLabel) return;
      if (!map.has(item.monthKey)) {
        map.set(item.monthKey, {
          key: item.monthKey,
          label: item.monthLabel,
          sortValue: item.monthSort,
        });
      }
    };
    allMonItems.forEach(collect);
    validAdm.forEach(collect);
    return Array.from(map.values()).sort((a, b) => a.sortValue - b.sortValue);
  }, [allMonItems, validAdm]);

  const activeMonth = useMemo(() => {
    if (selectedMonth === 'ALL') return 'ALL';
    return monthOptions.some((opt) => opt.key === selectedMonth)
      ? selectedMonth
      : 'ALL';
  }, [selectedMonth, monthOptions]);

  const activeMonthLabel = useMemo(() => {
    if (activeMonth === 'ALL') return '';
    return monthOptions.find((opt) => opt.key === activeMonth)?.label || '';
  }, [activeMonth, monthOptions]);

  const filteredAdm = useMemo(() => {
    const base = validAdm.filter(
      (item) =>
        (!filterTodayOnly || item.isTodaySchedule) &&
        (activeMonth === 'ALL' || item.monthKey === activeMonth)
    );
    const q = admSearchQuery.trim().toLowerCase();
    if (!q) return base;
    return base.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        formatCtrLabel(item.center).toLowerCase().includes(q) ||
        item.keterangan.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.hariTglSearch.toLowerCase().includes(q) ||
        item.completedAtSearch.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.adminNote.toLowerCase().includes(q)
    );
  }, [validAdm, admSearchQuery, filterTodayOnly, activeMonth]);

  const filteredMon = useMemo(() => {
    const base = activeMonItems.filter(
      (item) =>
        (!filterTodayOnly || item.isTodaySchedule) &&
        (activeMonth === 'ALL' || item.monthKey === activeMonth)
    );
    const q = searchMon.trim().toLowerCase();
    if (!q) return base;
    return base.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        formatCtrLabel(item.center).toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.displayAdminNote.toLowerCase().includes(q)
    );
  }, [activeMonItems, searchMon, filterTodayOnly, activeMonth]);

  const completedDateLabel = useMemo(
    () => (completedDateIso ? formatIsoDateToDisplayLabel(completedDateIso) : ''),
    [completedDateIso]
  );

  const filteredCompletedMon = useMemo(() => {
    const monthScoped =
      activeMonth === 'ALL'
        ? completedMonItems
        : completedMonItems.filter((item) => item.monthKey === activeMonth);
    const byDate = completedDateIso
      ? monthScoped.filter((item) =>
          isExcelDateMatchingIso(item.completedAt, completedDateIso)
        )
      : monthScoped;
    const q = searchCompletedMon.trim().toLowerCase();
    if (!q) return byDate;
    return byDate.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        formatCtrLabel(item.center).toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.displayCompletedKeterangan.toLowerCase().includes(q) ||
        item.manualNote.toLowerCase().includes(q) ||
        item.completedAtSearch.toLowerCase().includes(q) ||
        item.displayAdminNote.toLowerCase().includes(q)
    );
  }, [completedMonItems, activeMonth, completedDateIso, searchCompletedMon]);

  const exportableMonItems = useMemo(
    () =>
      allMonItems.filter(
        (item) =>
          (!filterTodayOnly || item.isTodaySchedule) &&
          (activeMonth === 'ALL' || item.monthKey === activeMonth)
      ),
    [allMonItems, filterTodayOnly, activeMonth]
  );

  const exportableAdmItems = useMemo(
    () =>
      allScopedAdm.filter(
        (item) =>
          (!filterTodayOnly || item.isTodaySchedule) &&
          (activeMonth === 'ALL' || item.monthKey === activeMonth)
      ),
    [allScopedAdm, filterTodayOnly, activeMonth]
  );

  const staffProgressSummary = useMemo(() => {
    let scopedStaff: LoggedInFieldStaffInfo[] = sessionFilter.isStaffRestricted
      ? loggedInFieldStaff.filter(
          (staff) =>
            sessionFilter.matches(staff.name) ||
            (staff.assignedStaff &&
              staff.assignedStaff.toUpperCase() !== 'ALL' &&
              sessionFilter.matches(staff.assignedStaff))
        )
      : [...loggedInFieldStaff];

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

    const monPool = allMonItems.filter(
      (item) =>
        (!filterTodayOnly || item.isTodaySchedule) &&
        (activeMonth === 'ALL' || item.monthKey === activeMonth)
    );
    const pendingAdmPool = validAdm.filter(
      (item) =>
        !item.done &&
        (!filterTodayOnly || item.isTodaySchedule) &&
        (activeMonth === 'ALL' || item.monthKey === activeMonth)
    );

    const findStaffBucketIndex = (
      roster: LoggedInFieldStaffInfo[],
      rawStaffName: string
    ): number => {
      if (sessionFilter.isStaffRestricted && roster.length === 1) return 0;
      const lowerRow = String(rawStaffName || '').trim().toLowerCase();
      if (!lowerRow || lowerRow === '-') return -1;

      const exactIdx = roster.findIndex((st) => {
        const lowerName = String(st.name || '').trim().toLowerCase();
        const lowerAssigned = String(st.assignedStaff || '')
          .trim()
          .toLowerCase();
        return (
          lowerName === lowerRow ||
          (Boolean(lowerAssigned) &&
            lowerAssigned !== 'all' &&
            lowerAssigned === lowerRow)
        );
      });
      if (exactIdx >= 0) return exactIdx;

      return roster.findIndex((st) => matchesFieldStaffAccount(rawStaffName, st));
    };

    // Jika tampilan cabang penuh (bukan restricted) dan ada nama staf pada Excel yang belum masuk daftar akun,
    // tambahkan otomatis agar TOTAL CABANG selalu 100% sinkron dengan seluruh kartu & tabel detail.
    const roster: LoggedInFieldStaffInfo[] = [...scopedStaff];
    if (!sessionFilter.isStaffRestricted) {
      const extraStaffNames: string[] = [];
      const addIfUnmatched = (rawStaff: string) => {
        const clean = String(rawStaff || '').trim();
        if (!clean || clean === '-' || isSummaryRow(clean)) return;
        if (findStaffBucketIndex(roster, clean) >= 0) return;
        const lower = clean.toLowerCase();
        if (!extraStaffNames.some((n) => n.toLowerCase() === lower)) {
          extraStaffNames.push(clean);
        }
      };
      monPool.forEach((item) => addIfUnmatched(item.namaStaf));
      pendingAdmPool.forEach((item) => addIfUnmatched(item.namaStaf));
      extraStaffNames
        .sort((a, b) => a.localeCompare(b, 'id'))
        .forEach((name) => {
          roster.push({
            nik: '-',
            name: name.toUpperCase(),
            assignedStaff: name,
            position: 'STAF LAPANG',
          });
        });
    }

    const rows = roster.map((staff) => ({
      nik: staff.nik,
      namaStaf: staff.name,
      jumlahMonitoring: 0,
      capaianBulanIni: 0,
      sisaBelumTermonitoring: 0,
      sisaKekuranganAdm: 0,
    }));

    monPool.forEach((item) => {
      const idx = findStaffBucketIndex(roster, item.namaStaf);
      if (idx < 0) return;
      rows[idx].jumlahMonitoring += 1;
      if (item.isCompleted) {
        rows[idx].capaianBulanIni += 1;
      } else {
        rows[idx].sisaBelumTermonitoring += 1;
      }
    });

    pendingAdmPool.forEach((item) => {
      const idx = findStaffBucketIndex(roster, item.namaStaf);
      if (idx < 0) return;
      rows[idx].sisaKekuranganAdm += 1;
    });

    const totals = rows.reduce(
      (acc, r) => ({
        jumlahMonitoring: acc.jumlahMonitoring + r.jumlahMonitoring,
        capaianBulanIni: acc.capaianBulanIni + r.capaianBulanIni,
        sisaBelumTermonitoring:
          acc.sisaBelumTermonitoring + r.sisaBelumTermonitoring,
        sisaKekuranganAdm: acc.sisaKekuranganAdm + r.sisaKekuranganAdm,
      }),
      {
        jumlahMonitoring: 0,
        capaianBulanIni: 0,
        sisaBelumTermonitoring: 0,
        sisaKekuranganAdm: 0,
      }
    );

    return { rows, totals };
  }, [
    loggedInFieldStaff,
    allMonItems,
    validAdm,
    filterTodayOnly,
    activeMonth,
    sessionFilter,
    staffFilterName,
    profile,
  ]);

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
      item.activeChecklistKey,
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

  const handleOpenAdmReject = (item: (typeof validAdm)[number]) => {
    if (!effectiveCanVerify || !onRejectAdmKekurangan) return;
    setRejectingAdmKey(item.rowKey);
    setAdmRejectWarningKey(null);
    setAdmRejectNotes((prev) => ({
      ...prev,
      [item.rowKey]: prev[item.rowKey] ?? item.adminNote ?? '',
    }));
    window.setTimeout(() => {
      const el = admRejectInputRefs.current[item.rowKey];
      if (el) el.focus();
    }, 0);
  };

  const handleSubmitAdmReject = (item: (typeof validAdm)[number]) => {
    if (!effectiveCanVerify || !onRejectAdmKekurangan) return;
    const noteText = (admRejectNotes[item.rowKey] || '').trim();
    if (!noteText) {
      setAdmRejectWarningKey(item.rowKey);
      const el = admRejectInputRefs.current[item.rowKey];
      if (el) el.focus();
      return;
    }
    setAdmRejectWarningKey(null);
    setRejectingAdmKey(null);
    setAdmRejectNotes((prev) => {
      const next = { ...prev };
      delete next[item.rowKey];
      return next;
    });
    onRejectAdmKekurangan(
      item.rowKey,
      noteText,
      item.namaAnggota,
      item.center,
      item.namaStaf,
      item.manualNote,
      item.legacyKey,
      item.baseStableKey
    );
  };

  const handleApproveAdmItem = (item: (typeof validAdm)[number]) => {
    if (!effectiveCanVerify || !onApproveAdmKekurangan) return;
    if (rejectingAdmKey === item.rowKey) {
      setRejectingAdmKey(null);
      setAdmRejectWarningKey(null);
    }
    onApproveAdmKekurangan(
      item.rowKey,
      item.namaAnggota,
      item.center,
      item.keterangan,
      item.manualNote,
      item.legacyKey,
      item.baseStableKey
    );
  };

  const handleDownloadAdmExcel = () => {
    if (exportableAdmItems.length === 0) return;
    exportDetailKekuranganAdmExcel(
      exportableAdmItems.map((item) => ({
        rawRow: item.rawRow,
        namaStaf: item.namaStaf,
        namaAnggota: item.namaAnggota,
        center: item.center,
        rawTgl: item.rawTgl,
        keterangan: item.keterangan,
        poin: item.poin,
        manualNote: item.manualNote,
        excelManualNote: item.excelManualNote,
        done: item.done,
        isDraft: item.isDraft,
        verifiedByAdmin: item.verifiedByAdmin,
        returnedByAdmin: item.returnedByAdmin,
        excelStatusText: item.excelStatusText,
        completedAt: item.completedAt,
        excelCompletedAt: item.excelCompletedAt,
        adminNote: item.adminNote,
        excelAdminNote: item.excelAdminNote,
      }))
    );
  };

  const handleDownloadMonitoringExcel = () => {
    if (exportableMonItems.length === 0) return;
    exportDetailMonitoringExcel(
      exportableMonItems.map((item) => ({
        rawRow: item.rawRow,
        isCompleted: item.isCompleted,
        manualNote: item.manualNote,
        excelKeteranganNote: item.excelKeteranganNote,
        completedAt: item.completedAt,
        adminNote: item.displayAdminNote,
      }))
    );
  };

  const renderMonthFilterDropdown = (
    variant: 'topbar' | 'fullscreen',
    ariaLabel: string
  ) => {
    if (variant === 'fullscreen') {
      return (
        <label
          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#0f5c63] hover:bg-[#157078] border border-cyan-600 text-white text-[11px] sm:text-xs font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          title="Filter bulan pencairan untuk seluruh halaman Administrasi"
        >
          <CalendarDays className="w-3.5 h-3.5 shrink-0" />
          <select
            value={activeMonth}
            onChange={(e) => setSelectedMonth(e.target.value)}
            aria-label={ariaLabel}
            className="bg-transparent outline-none cursor-pointer font-bold text-[11px] sm:text-xs pr-0.5 text-white"
          >
            <option value="ALL" className="text-slate-800 bg-white">
              Semua Bulan
            </option>
            {monthOptions.map((opt) => (
              <option
                key={opt.key}
                value={opt.key}
                className="text-slate-800 bg-white"
              >
                {opt.label}
              </option>
            ))}
          </select>
        </label>
      );
    }

    return (
      <label
        className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-bold shadow-xs transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[34px] ${
          activeMonth !== 'ALL'
            ? 'bg-teal-50 border-teal-300 text-[#0f5c63]'
            : 'bg-white border-slate-200 text-slate-700 hover:border-teal-300 hover:text-[#0f5c63]'
        }`}
        title="Filter bulan pencairan untuk seluruh kartu dan tabel Administrasi"
      >
        <CalendarDays className="w-3.5 h-3.5 shrink-0" />
        <select
          value={activeMonth}
          onChange={(e) => setSelectedMonth(e.target.value)}
          aria-label={ariaLabel}
          className="bg-transparent outline-none cursor-pointer font-bold text-xs pr-0.5 max-w-[108px] sm:max-w-none"
        >
          <option value="ALL" className="text-slate-800 bg-white">
            Semua Bulan
          </option>
          {monthOptions.map((opt) => (
            <option
              key={opt.key}
              value={opt.key}
              className="text-slate-800 bg-white"
            >
              {opt.label}
            </option>
          ))}
        </select>
      </label>
    );
  };

  const monthFilteredAdm = useMemo(
    () =>
      activeMonth === 'ALL'
        ? validAdm
        : validAdm.filter((item) => item.monthKey === activeMonth),
    [validAdm, activeMonth]
  );
  const monthFilteredActiveMon = useMemo(
    () =>
      activeMonth === 'ALL'
        ? activeMonItems
        : activeMonItems.filter((item) => item.monthKey === activeMonth),
    [activeMonItems, activeMonth]
  );
  const monthFilteredCompletedMon = useMemo(
    () =>
      activeMonth === 'ALL'
        ? completedMonItems
        : completedMonItems.filter((item) => item.monthKey === activeMonth),
    [completedMonItems, activeMonth]
  );

  const doneAdmCount = filteredAdm.filter((i) => i.done).length;
  const pendingFilteredAdmCount = filteredAdm.filter((i) => !i.done).length;
  const pendingAdmTotalCount = useMemo(
    () => monthFilteredAdm.filter((item) => !item.done).length,
    [monthFilteredAdm]
  );
  const pendingMonTotalCount = monthFilteredActiveMon.length;
  const completedMonTotalCount = monthFilteredCompletedMon.length;
  const todayPendingMonCount = useMemo(
    () => monthFilteredActiveMon.filter((item) => item.isTodaySchedule).length,
    [monthFilteredActiveMon]
  );
  const todayPendingAdmCount = useMemo(
    () =>
      monthFilteredAdm.filter((item) => !item.done && item.isTodaySchedule)
        .length,
    [monthFilteredAdm]
  );
  const todayAllAdmCount = useMemo(
    () => monthFilteredAdm.filter((item) => item.isTodaySchedule).length,
    [monthFilteredAdm]
  );

  const renderUploadDraftButton = () => {
    if (effectiveReadOnly || !onUploadDrafts) return null;
    return (
      <button
        type="button"
        onClick={() => void onUploadDrafts()}
        disabled={draftCount === 0 || isUploadingDrafts}
        className={`inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl text-xs font-bold transition-colors whitespace-nowrap shrink-0 min-h-[38px] ${
          draftCount > 0
            ? 'bg-orange-500 hover:bg-orange-600 text-white shadow-sm cursor-pointer disabled:opacity-70 disabled:cursor-wait'
            : 'bg-slate-100 border border-slate-200 text-slate-400 cursor-not-allowed'
        }`}
        title={
          draftCount > 0
            ? `Upload ${draftCount} data draf penyelesaian ke server`
            : 'Belum ada draf penyelesaian untuk di-upload'
        }
      >
        <Upload
          className={`w-3.5 h-3.5 shrink-0 ${
            isUploadingDrafts ? 'animate-bounce' : ''
          }`}
        />
        <span>
          {isUploadingDrafts ? 'Mengupload...' : `Upload (${draftCount})`}
        </span>
      </button>
    );
  };

  return (
    <section className="animate-view space-y-4 sm:space-y-5">
      {/* Baris Atas Ringkas: Judul ADM & Monitoring + Status Draf | Filter Bulan + Segarkan */}
      <div className="flex items-center justify-between gap-2 flex-wrap">
        <div className="min-w-0 flex flex-wrap items-center gap-x-2.5 gap-y-0.5">
          <h1 className="text-lg sm:text-xl font-bold text-slate-900 leading-tight whitespace-nowrap">
            ADM &amp; Monitoring
          </h1>
          {draftCount > 0 ? (
            <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-lg bg-orange-100 border border-orange-300 text-orange-800 text-xs font-bold whitespace-nowrap">
              <span className="w-1.5 h-1.5 rounded-full bg-orange-500 shrink-0" />
              <span>{draftCount} draf</span>
            </span>
          ) : (
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-slate-500 whitespace-nowrap">
              <span>Draf: 0</span>
            </span>
          )}
        </div>

        <div className="flex items-center gap-1.5 sm:gap-2 flex-nowrap shrink-0">
          {renderMonthFilterDropdown(
            'topbar',
            'Filter bulan pencairan untuk halaman Administrasi'
          )}

          {onSyncNow && (
            <button
              type="button"
              onClick={() => void onSyncNow()}
              disabled={isSyncing}
              className="inline-flex items-center justify-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl bg-white hover:bg-teal-50 border border-slate-200 hover:border-teal-300 text-xs font-bold text-[#0f5c63] shadow-xs transition-colors cursor-pointer disabled:opacity-60 disabled:cursor-wait whitespace-nowrap shrink-0 min-h-[34px] min-w-[34px]"
              title="Tarik data terbaru dari server tanpa menghapus draf lokal"
              aria-label="Segarkan data dari server"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 shrink-0 ${
                  isSyncing ? 'animate-spin' : ''
                }`}
              />
              <span className="hidden sm:inline">
                {isSyncing ? 'Menyegarkan...' : 'Segarkan'}
              </span>
              {pendingSyncCount > 0 && !isSyncing && (
                <span
                  className="inline-flex items-center justify-center min-w-[16px] h-[16px] px-1 rounded-full bg-amber-100 text-amber-800 text-[10px] font-mono font-bold tabular-nums"
                  title={`${pendingSyncCount} sinkronisasi latar belakang menunggu`}
                >
                  {pendingSyncCount}
                </span>
              )}
            </button>
          )}
        </div>
      </div>

      {/* 4 Kartu Ringkasan Administrasi & Monitoring (Sinkron Real-Time, Filter Bulan, Role-Based & Responsive 2x2 Mobile / 4-Kolom Desktop) */}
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
              {activeMonthLabel ? ` · ${activeMonthLabel}` : ''}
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
              {activeMonthLabel ? ` · ${activeMonthLabel}` : ''}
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
              Terverifikasi
              {activeMonthLabel ? ` · ${activeMonthLabel}` : ''}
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
                ? 'Filter Hari Ini Aktif · Klik untuk lihat semua'
                : 'Klik untuk filter jadwal hari ini'}
            </div>
          </div>
        </button>
      </div>

      {/* Tabel 1: Detail Kekurangan ADM */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Detail Kekurangan ADM
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-xs font-mono font-bold tabular-nums text-amber-800">
              {pendingFilteredAdmCount} berkas perlu dilengkapi
            </span>
            <span className="text-xs font-mono font-semibold tabular-nums text-slate-500">
              ({doneAdmCount} selesai)
            </span>
            {filterTodayOnly && (
              <button
                type="button"
                onClick={() => setFilterTodayOnly(false)}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-sky-100 hover:bg-sky-200 border border-sky-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk reset filter hari ini"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Jadwal Hari Ini: {todayWeekday}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
            {activeMonth !== 'ALL' && activeMonthLabel && (
              <button
                type="button"
                onClick={() => setSelectedMonth('ALL')}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-teal-50 hover:bg-teal-100 border border-teal-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk tampilkan semua bulan"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Bulan: {activeMonthLabel}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
          </div>
          <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 w-full md:w-auto min-w-0 shrink-0">
            <div className="relative flex-1 min-w-[160px] sm:flex-initial sm:w-64">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                id="adm-search-input"
                type="text"
                value={admSearchQuery}
                onChange={(e) => setAdmSearchQuery(e.target.value)}
                placeholder="Cari anggota / CTR / keterangan..."
                className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
              />
            </div>
            {renderUploadDraftButton()}
            {!sessionFilter.isReadOnlyGuest && (
              <button
                type="button"
                onClick={handleDownloadAdmExcel}
                disabled={exportableAdmItems.length === 0}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-200 disabled:text-slate-400 disabled:cursor-not-allowed text-white text-xs font-bold shadow-sm transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px]"
                title={
                  exportableAdmItems.length === 0
                    ? 'Belum ada data kekurangan ADM yang sesuai filter untuk diunduh'
                    : `Unduh ${exportableAdmItems.length} baris Detail Kekurangan ADM${
                        activeMonthLabel ? ` (${activeMonthLabel})` : ''
                      } ke format Excel (.xlsx)`
                }
              >
                <Download className="w-3.5 h-3.5 shrink-0" strokeWidth={2} />
                <span>Download Excel</span>
              </button>
            )}
            {effectiveCanResetAdmKekurangan && (
              <button
                type="button"
                onClick={() => setShowResetAdmModal(true)}
                disabled={isResettingAdmKekurangan}
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-700 disabled:opacity-50 disabled:cursor-not-allowed text-xs font-bold shadow-xs transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px]"
                title="Reset data tersimpan Detail Kekurangan ADM ke kondisi awal"
              >
                <RotateCcw
                  className={`w-3.5 h-3.5 shrink-0 ${
                    isResettingAdmKekurangan ? 'animate-spin' : ''
                  }`}
                />
                <span>Reset</span>
              </button>
            )}
          </div>
        </div>

        <TableFullscreenWrapper
          title="Detail Kekurangan ADM"
          subtitle={`${pendingFilteredAdmCount} berkas perlu dilengkapi${
            activeMonthLabel ? ` · Bulan ${activeMonthLabel}` : ''
          }${
            filterTodayOnly ? ` · Jadwal Hari Ini: ${todayWeekday}` : ''
          } · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[420px]"
          tableId="adm_kekurangan"
          defaultSheet="ADM"
          defaultStartCol="A"
          defaultEndCol="G"
          builtinColumns={[
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', lockMapping: true },
            { key: 'hariTgl', defaultLabel: 'Hari / Tgl', lockMapping: true },
            { key: 'keterangan', defaultLabel: 'Keterangan', lockMapping: true },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', lockMapping: true },
            { key: 'poin', defaultLabel: 'Poin', lockMapping: true },
            { key: 'keteranganManual', defaultLabel: 'Keterangan Manual', lockMapping: true },
            { key: 'status', defaultLabel: 'Status', lockMapping: true },
            { key: 'tanggalPenyelesaian', defaultLabel: 'Tanggal Penyelesaian', lockMapping: true },
            { key: 'verifikasiAdmin', defaultLabel: 'Verifikasi Admin', lockMapping: true },
          ]}
        >
          <table className="w-full text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-amber-600 text-white sticky top-0 z-20">
              <tr className="text-[11px] sm:text-xs">
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap sticky left-0 z-30 bg-amber-600 border-r border-white/15 sticky-col-shadow-dark min-w-[156px] max-w-[240px]">
                  {getCustomHeader('adm_kekurangan', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'hariTgl', 'Hari / Tgl')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'poin', 'Poin')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'keteranganManual', 'Keterangan Manual')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'status', 'Status')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_kekurangan', 'tanggalPenyelesaian', 'Tanggal Penyelesaian')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap min-w-[180px]">
                  {getCustomHeader('adm_kekurangan', 'verifikasiAdmin', 'Verifikasi Admin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {filteredAdm.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-8 text-center text-slate-400">
                    {filterTodayOnly && todayAllAdmCount === 0
                      ? 'Tidak ada jadwal untuk hari ini'
                      : activeMonth !== 'ALL' && activeMonthLabel && monthFilteredAdm.length === 0
                      ? `Tidak ada kekurangan ADM untuk bulan ${activeMonthLabel}.`
                      : allScopedAdm.length === 0
                      ? 'Data belum tersedia'
                      : validAdm.length === 0
                      ? 'Tidak ada kekurangan administrasi tercatat.'
                      : 'Tidak ada data kekurangan ADM yang sesuai filter.'}
                  </td>
                </tr>
              ) : (
                filteredAdm.map((item) => {
                  const hasNoteWarning = admNoteWarningKey === item.rowKey;
                  const isCheckedVisual = item.isDraft || item.done;
                  const isRejectedVisual =
                    !item.done &&
                    !item.isDraft &&
                    (item.returnedByAdmin || Boolean(item.adminNote.trim()));
                  const isRejectOpen = rejectingAdmKey === item.rowKey;
                  const rejectDraftVal = admRejectNotes[item.rowKey] ?? '';
                  const hasRejectWarning = admRejectWarningKey === item.rowKey;
                  return (
                    <tr
                      key={item.legacyKey}
                      className={
                        item.isDraft
                          ? 'group bg-orange-50/70 hover:bg-orange-50 transition-colors'
                          : item.done
                          ? 'group bg-teal-50/60 transition-colors'
                          : isRejectedVisual
                          ? 'group bg-rose-50/40 hover:bg-rose-50/70 transition-colors'
                          : 'group hover:bg-amber-50/40 transition-colors'
                      }
                    >
                      <td
                        className={`py-2 px-2.5 text-center whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top sticky left-0 z-10 border-r border-slate-200/80 sticky-col-shadow ${
                          item.isDraft
                            ? 'bg-orange-50'
                            : item.done
                            ? 'bg-teal-50'
                            : isRejectedVisual
                            ? 'bg-rose-50'
                            : 'bg-white group-hover:bg-amber-50'
                        }`}
                      >
                        <div className="flex flex-wrap items-center justify-center gap-1.5">
                          <span
                            className={`font-bold ${
                              item.done && !item.isDraft
                                ? 'line-through text-slate-400'
                                : 'text-slate-900'
                            }`}
                          >
                            {item.namaAnggota}
                          </span>
                          {item.isDraft && (
                            <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-orange-100 border border-orange-300 text-[10px] font-extrabold text-orange-800 leading-none">
                              Draf
                            </span>
                          )}
                        </div>
                        <div
                          className={`text-[11px] font-semibold tabular-nums mt-0.5 ${
                            item.done && !item.isDraft
                              ? 'text-slate-400'
                              : 'text-slate-500'
                          }`}
                        >
                          {formatCtrLabel(item.center)}
                        </div>
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell value={item.rawTgl} />
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
                        <span
                          className={`inline-block px-2 py-0.5 rounded font-semibold whitespace-normal break-words ${
                            item.done
                              ? 'bg-teal-100 text-teal-800'
                              : item.isDraft
                              ? 'bg-orange-100 text-orange-800'
                              : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {item.keterangan}
                        </span>
                      </td>
                      <td className="py-2 px-2.5 text-center font-semibold text-slate-800 whitespace-nowrap align-top">
                        {item.namaStaf}
                      </td>
                      <td
                        className={`py-2 px-2.5 text-center font-bold tabular-nums whitespace-nowrap align-top ${
                          item.poin.startsWith('-')
                            ? 'text-rose-700'
                            : 'text-slate-800'
                        }`}
                      >
                        {item.poin || '-'}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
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
                                  : item.isDraft
                                  ? 'border-orange-300 focus:border-orange-500'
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
                                ? 'bg-emerald-100 text-emerald-800'
                                : 'bg-slate-100 text-slate-600'
                            }`}
                          >
                            {item.done ? 'Selesai / Terupload ✓' : 'Belum'}
                          </span>
                        ) : (
                          <label
                            title={
                              item.isDraft
                                ? 'Tersimpan di draf lokal · Lepas centang untuk membatalkan atau klik Upload di atas'
                                : 'Isi Keterangan lalu centang untuk masuk ke Draf Upload'
                            }
                            className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]"
                          >
                            <input
                              type="checkbox"
                              checked={isCheckedVisual}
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
                                  item.manualNote,
                                  item.legacyKey
                                );
                              }}
                              className={`w-4 h-4 rounded cursor-pointer ${
                                item.isDraft
                                  ? 'accent-orange-500'
                                  : 'accent-teal-700'
                              }`}
                            />
                            {item.isDraft ? (
                              <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-orange-100 border border-orange-300 text-[11px] font-bold text-orange-800">
                                Draf
                              </span>
                            ) : item.done ? (
                              <span className="text-xs font-bold text-emerald-700">
                                Selesai / Terupload ✓
                              </span>
                            ) : (
                              <span className="text-xs font-bold text-slate-500">
                                Belum
                              </span>
                            )}
                          </label>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.done || item.isDraft ? item.completedAt : ''}
                          dayClassName={
                            item.isDraft ? 'text-orange-700' : 'text-teal-700'
                          }
                        />
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-normal break-words min-w-[185px] max-w-[260px] align-top">
                        {effectiveCanVerify ? (
                          <div className="space-y-1.5">
                            {isRejectOpen ? (
                              <div className="space-y-1.5 text-left">
                                <input
                                  ref={(el) => {
                                    admRejectInputRefs.current[item.rowKey] = el;
                                  }}
                                  type="text"
                                  value={rejectDraftVal}
                                  onChange={(e) => {
                                    const nextVal = e.target.value;
                                    setAdmRejectNotes((prev) => ({
                                      ...prev,
                                      [item.rowKey]: nextVal,
                                    }));
                                    if (hasRejectWarning && nextVal.trim()) {
                                      setAdmRejectWarningKey(null);
                                    }
                                  }}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      handleSubmitAdmReject(item);
                                    } else if (e.key === 'Escape') {
                                      setRejectingAdmKey(null);
                                      setAdmRejectWarningKey(null);
                                    }
                                  }}
                                  placeholder="Catatan Admin (mis. Slip tidak ada)"
                                  aria-label={`Catatan Admin untuk ${item.namaAnggota}`}
                                  className={`w-full text-xs px-2 py-1.5 rounded-lg border bg-white outline-none transition-colors ${
                                    hasRejectWarning
                                      ? 'border-rose-500 ring-1 ring-rose-300'
                                      : 'border-rose-300 focus:border-rose-600'
                                  }`}
                                />
                                {hasRejectWarning && (
                                  <p className="text-[10px] font-semibold text-rose-600">
                                    Isi Catatan Admin terlebih dahulu.
                                  </p>
                                )}
                                <div className="flex items-center gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() => handleSubmitAdmReject(item)}
                                    className="flex-1 inline-flex items-center justify-center gap-1 px-2 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap"
                                  >
                                    Simpan Tolak
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setRejectingAdmKey(null);
                                      setAdmRejectWarningKey(null);
                                    }}
                                    className="px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-600 text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap"
                                  >
                                    Batal
                                  </button>
                                </div>
                              </div>
                            ) : (
                              <div className="flex items-center justify-center gap-1.5">
                                <button
                                  type="button"
                                  onClick={() => handleApproveAdmItem(item)}
                                  className="inline-flex items-center justify-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold shadow-xs transition-colors cursor-pointer whitespace-nowrap"
                                  title="Setujui (OK) — verifikasi final & keluarkan dari daftar kekurangan aktif"
                                >
                                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                                  <span>Setujui (OK)</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleOpenAdmReject(item)}
                                  className="inline-flex items-center justify-center gap-1 px-2 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap"
                                  title="Tolak / Belum Ada Fisik — isi Catatan Admin & kembalikan status ke Belum"
                                >
                                  <XCircle className="w-3.5 h-3.5 shrink-0" />
                                  <span>Tolak</span>
                                </button>
                              </div>
                            )}
                            {item.adminNote.trim() && !isRejectOpen && (
                              <div className="rounded-lg bg-rose-50 border border-rose-200 px-2 py-1 text-[11px] font-semibold text-rose-900 whitespace-normal break-words text-left">
                                <span className="text-[10px] font-extrabold uppercase tracking-wide text-rose-700 block">
                                  Catatan Admin:
                                </span>
                                {item.adminNote.trim()}
                              </div>
                            )}
                          </div>
                        ) : item.adminNote.trim() ? (
                          <div className="rounded-lg bg-rose-50 border border-rose-200 px-2 py-1 text-[11px] font-semibold text-rose-900 whitespace-normal break-words text-left">
                            <span className="text-[10px] font-extrabold uppercase tracking-wide text-rose-700 block">
                              Catatan Admin:
                            </span>
                            {item.adminNote.trim()}
                          </div>
                        ) : item.done ? (
                          <span className="inline-block px-2 py-0.5 rounded bg-amber-50 border border-amber-200 text-[11px] font-semibold text-amber-700 whitespace-nowrap">
                            Menunggu Verifikasi
                          </span>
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

      {/* Tabel 2: Rincian Monitoring (Daftar Perlu Dilengkapi) */}
      <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rincian Monitoring
            </h2>
            <span className="inline-flex items-center px-2.5 py-0.5 rounded-md bg-teal-50 border border-teal-200/80 text-xs font-mono font-bold tabular-nums text-[#0f5c63]">
              {filteredMon.length} perlu dilengkapi
            </span>
            {filterTodayOnly && (
              <button
                type="button"
                onClick={() => setFilterTodayOnly(false)}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-sky-100 hover:bg-sky-200 border border-sky-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk reset filter hari ini"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Jadwal Hari Ini: {todayWeekday}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
            {activeMonth !== 'ALL' && activeMonthLabel && (
              <button
                type="button"
                onClick={() => setSelectedMonth('ALL')}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-teal-50 hover:bg-teal-100 border border-teal-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk tampilkan semua bulan"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Bulan: {activeMonthLabel}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
          </div>
          <div className="flex flex-wrap lg:flex-nowrap items-center gap-2 w-full lg:w-auto min-w-0">
            <div className="relative flex-1 min-w-[160px] sm:flex-initial sm:w-56 xl:w-64">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchMon}
                onChange={(e) => setSearchMon(e.target.value)}
                placeholder="Cari anggota / CTR / pinjaman / staf..."
                className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
              />
            </div>
            {renderUploadDraftButton()}
            {effectiveCanSyncOrReset && (
              <button
                type="button"
                onClick={() => {
                  setPendingSyncResetMode(null);
                  setShowSyncResetModal(true);
                }}
                disabled={
                  isSyncingOrResettingMonitoring ||
                  (allMonItems.length === 0 && savedMonitoringHistoryCount === 0)
                }
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl bg-amber-50 hover:bg-amber-100 border border-amber-300/90 text-amber-900 disabled:bg-slate-100 disabled:border-slate-200 disabled:text-slate-400 disabled:cursor-not-allowed text-xs font-bold shadow-xs transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px] flex-1 sm:flex-initial"
                title="Sinkronkan daftar aktif ke Excel mentah atau reset riwayat monitoring tersimpan"
              >
                <RotateCcw
                  className={`w-3.5 h-3.5 shrink-0 ${
                    isSyncingOrResettingMonitoring ? 'animate-spin' : ''
                  }`}
                />
                <span>
                  {isSyncingOrResettingMonitoring
                    ? 'Memproses...'
                    : 'Sinkron / Reset'}
                </span>
              </button>
            )}
            {!sessionFilter.isReadOnlyGuest && (
              <button
                type="button"
                onClick={handleDownloadMonitoringExcel}
                disabled={exportableMonItems.length === 0}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-200 disabled:text-slate-400 disabled:cursor-not-allowed text-white text-xs font-bold shadow-sm transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px] flex-1 sm:flex-initial"
                title={
                  exportableMonItems.length === 0
                    ? 'Belum ada data monitoring yang sesuai filter untuk diunduh'
                    : `Unduh ${exportableMonItems.length} baris data monitoring${
                        activeMonthLabel ? ` (${activeMonthLabel})` : ''
                      } ke format Excel (.xlsx)`
                }
              >
                <Download className="w-3.5 h-3.5 shrink-0" strokeWidth={2} />
                <span>Download Excel</span>
              </button>
            )}
          </div>
        </div>

        <TableFullscreenWrapper
          title="Rincian Monitoring"
          subtitle={`${filteredMon.length} perlu dilengkapi${
            activeMonthLabel ? ` · Bulan ${activeMonthLabel}` : ''
          }${
            filterTodayOnly ? ` · Jadwal Hari Ini: ${todayWeekday}` : ''
          } · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[440px]"
          tableId="adm_monitoring_pending"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="W"
          headerExtra={renderMonthFilterDropdown(
            'fullscreen',
            'Filter bulan pencairan (Rincian Monitoring Layar Penuh)'
          )}
          builtinColumns={[
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', colLetter: effectiveMonCols.namaAnggota },
            { key: 'center', defaultLabel: 'Center (Kolom Excel)', colLetter: effectiveMonCols.center },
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
          <table className="w-full text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr className="text-[11px] sm:text-xs">
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[152px] max-w-[224px]">
                  {getCustomHeader('adm_monitoring_pending', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'tanggalPencairan', 'Tanggal Cair')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-3 px-3.5 font-bold text-center whitespace-nowrap min-w-[78px]">
                  {getCustomHeader('adm_monitoring_pending', 'poin', 'Poin')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'status', 'Status')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_pending', 'catatanAdmin', 'Catatan Admin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {filteredMon.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-8 text-center text-slate-400">
                    {filterTodayOnly && todayPendingMonCount === 0
                      ? 'Tidak ada jadwal untuk hari ini'
                      : activeMonth !== 'ALL' && activeMonthLabel
                      ? `Tidak ada data monitoring belum selesai untuk bulan ${activeMonthLabel}.`
                      : scopedMonTotal > 0 && activeMonItems.length === 0
                      ? 'Seluruh berkas monitoring sudah selesai dilengkapi.'
                      : searchMon.trim()
                      ? 'Tidak ada data monitoring yang sesuai filter.'
                      : 'Data belum tersedia'}
                  </td>
                </tr>
              ) : (
                filteredMon.map((item) => {
                  const hasNoteWarning = monNoteWarningKey === item.rowKey;
                  const isReturned =
                    item.returnedByAdmin || Boolean(item.displayAdminNote.trim());
                  return (
                    <tr
                      key={item.legacyKey}
                      className={
                        item.isDraft
                          ? 'group bg-orange-50/70 hover:bg-orange-50 transition-colors'
                          : isReturned
                          ? 'group bg-rose-50/40 hover:bg-rose-50/70 transition-colors'
                          : 'group hover:bg-teal-50/40 transition-colors'
                      }
                    >
                      <td
                        className={`py-2 px-2.5 text-center whitespace-normal break-words min-w-[140px] max-w-[220px] leading-snug align-top sticky left-0 z-10 border-r border-slate-200/80 sticky-col-shadow ${
                          item.isDraft
                            ? 'bg-orange-50'
                            : isReturned
                            ? 'bg-rose-50'
                            : 'bg-white group-hover:bg-teal-50'
                        }`}
                      >
                        <div className="flex flex-wrap items-center justify-center gap-1.5">
                          <span className="font-bold text-slate-900">
                            {item.namaAnggota}
                          </span>
                          {item.isDraft && (
                            <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-orange-100 border border-orange-300 text-[10px] font-extrabold text-orange-800 leading-none">
                              Draf
                            </span>
                          )}
                        </div>
                        <div className="text-[11px] font-semibold tabular-nums text-slate-500 mt-0.5">
                          {formatCtrLabel(item.center)}
                        </div>
                      </td>
                      <td className="py-2.5 px-3 text-center text-slate-700 font-medium whitespace-nowrap align-top">
                        {item.jenisPinjaman}
                      </td>
                      <td className="py-2.5 px-3 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.rawTglCair}
                          fallbackWeekday={item.hari}
                        />
                      </td>
                      <td className="py-2.5 px-3 text-center font-semibold text-slate-800 whitespace-nowrap align-top">
                        {item.namaStaf}
                      </td>
                      <td className="py-2.5 px-3.5 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap align-top">
                        {item.poin || '-'}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-normal break-words min-w-[150px] max-w-[240px] leading-snug align-top">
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
                                  : item.isDraft
                                  ? 'border-orange-300 focus:border-orange-500'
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
                            title={
                              item.isDraft
                                ? 'Tersimpan di draf lokal · Lepas centang untuk membatalkan atau klik Upload di atas'
                                : 'Isi Keterangan lalu centang untuk masuk ke Draf Upload'
                            }
                            className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none min-h-[28px]"
                          >
                            <input
                              type="checkbox"
                              checked={item.isDraft}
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
                                  item.manualNote,
                                  item.legacyKey,
                                  item.monitoringKey,
                                  item.displayAdminNote
                                );
                              }}
                              className={`w-4 h-4 rounded cursor-pointer ${
                                item.isDraft
                                  ? 'accent-orange-500'
                                  : 'accent-teal-700'
                              }`}
                            />
                            {item.isDraft ? (
                              <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-orange-100 border border-orange-300 text-[11px] font-bold text-orange-800">
                                Draf
                              </span>
                            ) : (
                              <span className="text-xs font-bold text-slate-500">
                                Belum
                              </span>
                            )}
                          </label>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-normal break-words min-w-[170px] max-w-[260px] leading-snug align-top">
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
            {activeMonth !== 'ALL' && activeMonthLabel && (
              <button
                type="button"
                onClick={() => setSelectedMonth('ALL')}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-teal-50 hover:bg-teal-100 border border-teal-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk tampilkan semua bulan"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Bulan: {activeMonthLabel}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
          </div>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchCompletedMon}
              onChange={(e) => setSearchCompletedMon(e.target.value)}
              placeholder="Cari anggota / CTR / pinjaman / staf..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-emerald-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        <TableFullscreenWrapper
          title="Laporan Monitoring Terselesaikan"
          subtitle={`${filteredCompletedMon.length} terselesaikan${
            completedDateLabel ? ` · Tgl Selesai: ${completedDateLabel}` : ''
          }${
            activeMonthLabel ? ` · Bulan ${activeMonthLabel}` : ''
          } · Kolom pertama & judul terkunci`}
          toolbarExtra={
            <DisbursementDatePicker
              selectedDateIso={completedDateIso}
              onChangeDate={setCompletedDateIso}
              variant="toolbar"
              label="Tanggal Penyelesaian"
              shortLabel="Tgl Selesai"
              fullscreenLabel="Tgl Selesai"
              fullscreenShortLabel="Tgl"
              modalTitle="Pilih Tanggal Penyelesaian"
            />
          }
          headerExtra={
            <DisbursementDatePicker
              selectedDateIso={completedDateIso}
              onChangeDate={setCompletedDateIso}
              variant="fullscreen"
              label="Tanggal Penyelesaian"
              shortLabel="Tgl Selesai"
              fullscreenLabel="Tgl Selesai"
              fullscreenShortLabel="Tgl"
              modalTitle="Pilih Tanggal Penyelesaian"
            />
          }
          maxHeightClass="max-h-[380px]"
          tableId="adm_monitoring_done"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="W"
          builtinColumns={[
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', colLetter: effectiveMonCols.namaAnggota },
            { key: 'center', defaultLabel: 'Center (Kolom Excel)', colLetter: effectiveMonCols.center },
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
          <table className="w-full text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-emerald-700 text-white sticky top-0 z-20">
              <tr className="text-[11px] sm:text-xs">
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap sticky left-0 z-30 bg-emerald-700 border-r border-white/15 sticky-col-shadow-dark min-w-[152px] max-w-[224px]">
                  {getCustomHeader('adm_monitoring_done', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'tanggalPencairan', 'Tanggal Cair')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'keterangan', 'Keterangan')}
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('adm_monitoring_done', 'tanggalPenyelesaian', 'Tanggal Penyelesaian')}
                </th>
                {effectiveCanVerify && (
                  <>
                    <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                      {getCustomHeader('adm_monitoring_done', 'verifikasi', 'Verifikasi')}
                    </th>
                    <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                      {getCustomHeader('adm_monitoring_done', 'catatanAdmin', 'Catatan Admin')}
                    </th>
                  </>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {filteredCompletedMon.length === 0 ? (
                <tr>
                  <td
                    colSpan={effectiveCanVerify ? 8 : 6}
                    className="py-8 text-center text-slate-400"
                  >
                    {completedDateLabel
                      ? `Tidak ada monitoring yang diselesaikan pada ${completedDateLabel}.`
                      : searchCompletedMon.trim()
                      ? 'Tidak ada laporan monitoring terselesaikan yang sesuai filter.'
                      : 'Data belum tersedia'}
                  </td>
                </tr>
              ) : (
                filteredCompletedMon.map((item) => {
                  const draftNote = verifyDraftNotes[item.rowKey] || '';
                  const hasWarning = verifyWarningKey === item.rowKey;
                  const cleanCompletedKeterangan = item.displayCompletedKeterangan;
                  return (
                    <tr
                      key={item.legacyKey}
                      className="group hover:bg-emerald-50/40 transition-colors"
                    >
                      <td className="py-2.5 px-3 text-center whitespace-normal break-words min-w-[152px] max-w-[224px] leading-snug align-top sticky left-0 z-10 bg-white group-hover:bg-emerald-50 border-r border-slate-200/80 sticky-col-shadow">
                        <div className="font-bold text-slate-900">
                          {item.namaAnggota}
                        </div>
                        <div className="text-[11px] font-semibold tabular-nums text-slate-500 mt-0.5">
                          {formatCtrLabel(item.center)}
                        </div>
                      </td>
                      <td className="py-2 px-2.5 text-center text-slate-700 font-medium whitespace-nowrap align-top">
                        {item.jenisPinjaman}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <TwoLineDateCell
                          value={item.rawTglCair}
                          fallbackWeekday={item.hari}
                        />
                      </td>
                      <td className="py-2 px-2.5 text-center font-semibold text-slate-800 whitespace-nowrap align-top">
                        {item.namaStaf}
                      </td>
                      <td className="py-2 px-2.5 text-center min-w-[160px] max-w-[260px] whitespace-normal break-words leading-snug align-top">
                        {cleanCompletedKeterangan ? (
                          <span className="text-xs text-slate-700 whitespace-normal break-words">
                            {cleanCompletedKeterangan}
                          </span>
                        ) : (
                          <span className="text-xs text-slate-400">-</span>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap align-top">
                        <div className="flex flex-col items-center gap-0.5">
                          <TwoLineDateCell
                            value={item.completedAt}
                            dayClassName="text-emerald-700"
                          />
                          <span className="text-[10px] font-bold text-emerald-700 leading-none">
                            Selesai / Terupload ✓
                          </span>
                        </div>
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
                          <td className="py-2 px-2.5 text-center min-w-[190px] max-w-[260px] align-top">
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
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rekap Progres Monitoring Staf
            </h2>
            <span className="text-xs font-mono font-semibold tabular-nums text-slate-500">
              {staffProgressSummary.rows.length} Staf Lapang aktif
            </span>
            {filterTodayOnly && (
              <button
                type="button"
                onClick={() => setFilterTodayOnly(false)}
                className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-sky-100 hover:bg-sky-200 border border-sky-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk reset filter dan tampilkan semua hari"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Jadwal Hari Ini: {todayWeekday}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
            {activeMonth !== 'ALL' && activeMonthLabel && (
              <button
                type="button"
                onClick={() => setSelectedMonth('ALL')}
                className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-teal-50 hover:bg-teal-100 border border-teal-300 text-[11px] font-bold text-[#0f5c63] cursor-pointer transition-colors"
                title="Klik untuk tampilkan semua bulan"
              >
                <CalendarDays className="w-3 h-3 shrink-0" />
                <span>Bulan: {activeMonthLabel}</span>
                <X className="w-3 h-3 shrink-0" />
              </button>
            )}
          </div>
        </div>

        <TableFullscreenWrapper
          title="Rekap Progres Monitoring Staf"
          subtitle={`${staffProgressSummary.rows.length} Staf Lapang aktif${
            activeMonthLabel ? ` · Bulan ${activeMonthLabel}` : ''
          }${
            filterTodayOnly ? ` · Jadwal Hari Ini: ${todayWeekday}` : ''
          } · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[420px]"
          tableId="adm_rekap_monitoring"
          defaultSheet="DETAIL MONITORING"
          defaultStartCol="A"
          defaultEndCol="N"
          headerExtra={renderMonthFilterDropdown(
            'fullscreen',
            'Filter bulan pencairan (Rekap Progres Monitoring Staf Layar Penuh)'
          )}
          builtinColumns={[
            { key: 'namaStaf', defaultLabel: 'Nama Staf', lockMapping: true },
            { key: 'sisaKekuranganAdm', defaultLabel: 'Sisa Kekurangan ADM', lockMapping: true },
            { key: 'jumlahMonitoring', defaultLabel: 'Jumlah Monitoring', lockMapping: true },
            { key: 'capaianBulanIni', defaultLabel: 'Capaian Bulan Ini', lockMapping: true },
            { key: 'sisaBelum', defaultLabel: 'Sisa / Belum Termonitoring', lockMapping: true },
          ]}
        >
          <table className="w-full min-w-[680px] text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr className="text-[11px] sm:text-xs">
                <th className="px-3.5 py-3 font-bold text-center whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[164px]">
                  {getCustomHeader('adm_rekap_monitoring', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="px-3.5 py-3 font-bold text-center whitespace-nowrap min-w-[126px]">
                  {getCustomHeader('adm_rekap_monitoring', 'sisaKekuranganAdm', 'Sisa Kekurangan ADM')}
                </th>
                <th className="px-3.5 py-3 font-bold text-center whitespace-nowrap min-w-[126px]">
                  {getCustomHeader('adm_rekap_monitoring', 'jumlahMonitoring', 'Jumlah Monitoring')}
                </th>
                <th className="px-3.5 py-3 font-bold text-center whitespace-nowrap min-w-[126px]">
                  {getCustomHeader('adm_rekap_monitoring', 'capaianBulanIni', 'Capaian Bulan Ini')}
                </th>
                <th className="px-3.5 py-3 font-bold text-center whitespace-nowrap min-w-[138px]">
                  {getCustomHeader('adm_rekap_monitoring', 'sisaBelum', 'Sisa / Belum Termonitoring')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {staffProgressSummary.rows.length === 0 ? (
                <tr>
                  <td colSpan={5} className="py-8 text-center text-slate-400">
                    Belum ada akun Staf Lapang yang terdaftar dan login di aplikasi.
                  </td>
                </tr>
              ) : (
                staffProgressSummary.rows.map((row) => (
                  <tr
                    key={`${row.nik}_${row.namaStaf}`}
                    className="group hover:bg-slate-50/80 transition-colors"
                  >
                    <td className="px-3.5 py-3 text-center font-bold text-slate-900 whitespace-nowrap sticky left-0 z-10 bg-white group-hover:bg-slate-50 border-r border-slate-200/80 sticky-col-shadow">
                      {row.namaStaf}
                    </td>
                    <td
                      className={`px-3.5 py-3 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                        row.sisaKekuranganAdm > 0
                          ? 'text-rose-600'
                          : 'text-slate-400 font-semibold'
                      }`}
                    >
                      {row.sisaKekuranganAdm}
                    </td>
                    <td
                      className={`px-3.5 py-3 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                        row.jumlahMonitoring > 0
                          ? 'text-slate-900'
                          : 'text-slate-400 font-semibold'
                      }`}
                    >
                      {row.jumlahMonitoring}
                    </td>
                    <td
                      className={`px-3.5 py-3 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                        row.capaianBulanIni > 0
                          ? 'text-emerald-600'
                          : 'text-slate-400 font-semibold'
                      }`}
                    >
                      {row.capaianBulanIni}
                    </td>
                    <td
                      className={`px-3.5 py-3 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                        row.sisaBelumTermonitoring > 0
                          ? 'text-orange-600'
                          : 'text-slate-400 font-semibold'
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
                  <td className="px-3.5 py-3.5 text-center font-extrabold whitespace-nowrap sticky left-0 z-30 bg-slate-100 border-r border-slate-200 sticky-col-shadow">
                    {sessionFilter.isStaffRestricted ? 'TOTAL' : 'TOTAL CABANG'}
                  </td>
                  <td
                    className={`px-3.5 py-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                      staffProgressSummary.totals.sisaKekuranganAdm > 0
                        ? 'text-rose-600'
                        : 'text-slate-400'
                    }`}
                  >
                    {staffProgressSummary.totals.sisaKekuranganAdm}
                  </td>
                  <td
                    className={`px-3.5 py-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                      staffProgressSummary.totals.jumlahMonitoring > 0
                        ? 'text-slate-900'
                        : 'text-slate-400'
                    }`}
                  >
                    {staffProgressSummary.totals.jumlahMonitoring}
                  </td>
                  <td
                    className={`px-3.5 py-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                      staffProgressSummary.totals.capaianBulanIni > 0
                        ? 'text-emerald-600'
                        : 'text-slate-400'
                    }`}
                  >
                    {staffProgressSummary.totals.capaianBulanIni}
                  </td>
                  <td
                    className={`px-3.5 py-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] leading-none whitespace-nowrap ${
                      staffProgressSummary.totals.sisaBelumTermonitoring > 0
                        ? 'text-orange-600'
                        : 'text-slate-400'
                    }`}
                  >
                    {staffProgressSummary.totals.sisaBelumTermonitoring}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </TableFullscreenWrapper>
      </div>

      {/* Modal Ringkas: Sinkron / Reset Rincian Monitoring */}
      {showSyncResetModal && effectiveCanSyncOrReset && onSyncOrResetMonitoring && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="sync-reset-mon-title"
          onClick={() => {
            if (!isSyncingOrResettingMonitoring) {
              setShowSyncResetModal(false);
              setPendingSyncResetMode(null);
            }
          }}
        >
          <div
            className="w-full max-w-[390px] rounded-2xl bg-white border border-slate-200 shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Header Modal */}
            <div className="flex items-center justify-between gap-3 px-5 py-4 border-b border-slate-100">
              <h3
                id="sync-reset-mon-title"
                className="text-sm sm:text-base font-extrabold text-slate-900 leading-snug"
              >
                {pendingSyncResetMode === null
                  ? 'Sinkron / Reset Rincian Monitoring'
                  : pendingSyncResetMode === 'follow_excel'
                  ? 'Konfirmasi Sinkron Excel'
                  : 'Konfirmasi Reset Data'}
              </h3>
              <button
                type="button"
                disabled={isSyncingOrResettingMonitoring}
                onClick={() => {
                  setShowSyncResetModal(false);
                  setPendingSyncResetMode(null);
                }}
                aria-label="Tutup dialog"
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors cursor-pointer disabled:opacity-40 shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {pendingSyncResetMode === null ? (
              /* Langkah 1: 2 Pilihan Ringkas */
              <div className="p-4 sm:p-5 space-y-2.5">
                <button
                  type="button"
                  disabled={allMonItems.length === 0 || isSyncingOrResettingMonitoring}
                  onClick={() => setPendingSyncResetMode('follow_excel')}
                  className="w-full text-left p-3.5 rounded-xl border border-teal-200 bg-teal-50/50 hover:bg-teal-50 hover:border-teal-400 transition-all cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed group"
                >
                  <div className="flex items-center gap-3">
                    <div className="w-9 h-9 rounded-lg bg-teal-100 text-[#0f5c63] flex items-center justify-center shrink-0">
                      <FileSpreadsheet className="w-4.5 h-4.5" />
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="text-sm font-extrabold text-slate-900 leading-tight">
                        Sinkron Excel
                      </div>
                      <p className="text-xs text-slate-600 mt-0.5 leading-snug">
                        Ikuti status OKE / belum OKE pada file Excel aktif.
                      </p>
                    </div>
                    <ChevronRight className="w-4 h-4 text-teal-700 shrink-0 group-hover:translate-x-0.5 transition-transform" />
                  </div>
                </button>

                <button
                  type="button"
                  disabled={isSyncingOrResettingMonitoring}
                  onClick={() => setPendingSyncResetMode('reset_saved')}
                  className="w-full text-left p-3.5 rounded-xl border border-rose-200 bg-rose-50/50 hover:bg-rose-50 hover:border-rose-400 transition-all cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed group"
                >
                  <div className="flex items-center gap-3">
                    <div className="w-9 h-9 rounded-lg bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                      <Trash2 className="w-4.5 h-4.5" />
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-1.5">
                        <span className="text-sm font-extrabold text-rose-950 leading-tight">
                          Reset Data
                        </span>
                        {savedMonitoringHistoryCount > 0 && (
                          <span className="text-[10px] font-mono font-bold tabular-nums px-1.5 py-0.5 rounded bg-rose-100 text-rose-700 leading-none">
                            {formatNumberID(savedMonitoringHistoryCount)}
                          </span>
                        )}
                      </div>
                      <p className="text-xs text-slate-600 mt-0.5 leading-snug">
                        Hapus riwayat tersimpan di Firebase &amp; samakan ke Excel.
                      </p>
                    </div>
                    <ChevronRight className="w-4 h-4 text-rose-600 shrink-0 group-hover:translate-x-0.5 transition-transform" />
                  </div>
                </button>

                <div className="flex justify-end pt-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      setShowSyncResetModal(false);
                      setPendingSyncResetMode(null);
                    }}
                    className="px-4 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold transition-colors cursor-pointer"
                  >
                    Batal
                  </button>
                </div>
              </div>
            ) : (
              /* Langkah 2: Konfirmasi Ringkas */
              <div className="p-4 sm:p-5 space-y-4">
                <div className="flex items-start gap-3">
                  <div
                    className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${
                      pendingSyncResetMode === 'reset_saved'
                        ? 'bg-rose-100 text-rose-700'
                        : 'bg-teal-100 text-[#0f5c63]'
                    }`}
                  >
                    {pendingSyncResetMode === 'reset_saved' ? (
                      <AlertTriangle className="w-4.5 h-4.5" />
                    ) : (
                      <FileSpreadsheet className="w-4.5 h-4.5" />
                    )}
                  </div>
                  <p className="text-xs text-slate-700 leading-relaxed pt-0.5">
                    {pendingSyncResetMode === 'follow_excel'
                      ? 'Status item monitoring aktif akan disamakan mengikuti file Excel saat ini (yang belum OKE di Excel kembali menjadi belum selesai).'
                      : `Data penyelesaian monitoring tersimpan di Firebase${
                          savedMonitoringHistoryCount > 0
                            ? ` (${formatNumberID(savedMonitoringHistoryCount)} riwayat)`
                            : ''
                        } akan dihapus dan status aktif disamakan mengikuti file Excel saat ini.`}
                  </p>
                </div>

                <div className="flex items-center justify-between gap-2 pt-1">
                  <button
                    type="button"
                    disabled={isSyncingOrResettingMonitoring}
                    onClick={() => setPendingSyncResetMode(null)}
                    className="inline-flex items-center gap-1 px-3 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold transition-colors cursor-pointer disabled:opacity-50"
                  >
                    <ArrowLeft className="w-3.5 h-3.5" />
                    <span>Kembali</span>
                  </button>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={isSyncingOrResettingMonitoring}
                      onClick={() => {
                        setShowSyncResetModal(false);
                        setPendingSyncResetMode(null);
                      }}
                      className="px-3 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-600 text-xs font-bold transition-colors cursor-pointer disabled:opacity-50"
                    >
                      Batal
                    </button>
                    <button
                      type="button"
                      disabled={isSyncingOrResettingMonitoring}
                      onClick={async () => {
                        const modeToRun = pendingSyncResetMode;
                        await onSyncOrResetMonitoring(modeToRun);
                        setShowSyncResetModal(false);
                        setPendingSyncResetMode(null);
                      }}
                      className={`inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl text-white text-xs font-bold shadow-sm transition-colors cursor-pointer disabled:opacity-70 disabled:cursor-wait ${
                        pendingSyncResetMode === 'reset_saved'
                          ? 'bg-rose-600 hover:bg-rose-700'
                          : 'bg-[#0f5c63] hover:bg-[#0c4b51]'
                      }`}
                    >
                      <RotateCcw
                        className={`w-3.5 h-3.5 shrink-0 ${
                          isSyncingOrResettingMonitoring ? 'animate-spin' : ''
                        }`}
                      />
                      <span>
                        {isSyncingOrResettingMonitoring
                          ? 'Memproses...'
                          : pendingSyncResetMode === 'reset_saved'
                          ? 'Ya, Reset Data'
                          : 'Ya, Sinkron Excel'}
                      </span>
                    </button>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Modal Konfirmasi Reset Khusus Detail Kekurangan ADM */}
      {showResetAdmModal && effectiveCanResetAdmKekurangan && onResetAdmKekurangan && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="reset-adm-kekurangan-title"
          onClick={() => {
            if (!isResettingAdmKekurangan) {
              setShowResetAdmModal(false);
            }
          }}
        >
          <div
            className="w-full max-w-sm rounded-2xl bg-white border border-slate-200 shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between gap-3 px-5 py-4 border-b border-slate-100">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="w-8 h-8 rounded-xl bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                  <AlertTriangle className="w-4 h-4" />
                </div>
                <h3
                  id="reset-adm-kekurangan-title"
                  className="text-sm sm:text-base font-extrabold text-slate-900 leading-snug"
                >
                  Reset Detail Kekurangan ADM?
                </h3>
              </div>
              <button
                type="button"
                disabled={isResettingAdmKekurangan}
                onClick={() => setShowResetAdmModal(false)}
                aria-label="Tutup dialog"
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors cursor-pointer disabled:opacity-40 shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-4">
              <p className="text-xs sm:text-[13px] text-slate-600 leading-relaxed">
                Reset seluruh Keterangan Manual, Status, Tanggal Penyelesaian,
                Catatan Admin, dan Verifikasi Admin pada Detail Kekurangan ADM
                ke kondisi awal. Rincian Monitoring tidak terpengaruh.
              </p>

              <div className="flex items-center gap-2.5 pt-1">
                <button
                  type="button"
                  disabled={isResettingAdmKekurangan}
                  onClick={async () => {
                    const ok = await onResetAdmKekurangan();
                    if (ok !== false) {
                      setRejectingAdmKey(null);
                      setAdmRejectNotes({});
                      setAdmRejectWarningKey(null);
                      setAdmNoteWarningKey(null);
                      setShowResetAdmModal(false);
                    }
                  }}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold shadow-sm transition-colors cursor-pointer disabled:opacity-70 disabled:cursor-wait whitespace-nowrap"
                >
                  <RotateCcw
                    className={`w-3.5 h-3.5 shrink-0 ${
                      isResettingAdmKekurangan ? 'animate-spin' : ''
                    }`}
                  />
                  <span>
                    {isResettingAdmKekurangan ? 'Mereset...' : 'Reset'}
                  </span>
                </button>
                <button
                  type="button"
                  disabled={isResettingAdmKekurangan}
                  onClick={() => setShowResetAdmModal(false)}
                  className="flex-1 px-3.5 py-2.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold transition-colors cursor-pointer disabled:opacity-50 whitespace-nowrap"
                >
                  Batal
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
