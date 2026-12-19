import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Building2,
  Check,
  CheckCircle2,
  Copy,
  Download,
  FileText,
  Plus,
  RotateCcw,
  Send,
  Wallet,
} from 'lucide-react';
import { CenterNolPendapatanView } from './components/CenterNolPendapatanView';
import { ConfirmDialog } from './components/ConfirmDialog';
import { FilterBar } from './components/FilterBar';
import { FindingsView } from './components/FindingsView';
import { HariRayaFindingsView } from './components/HariRayaFindingsView';
import { ManualResolutionModal } from './components/ManualResolutionModal';
import { SukarelaFindingsView } from './components/SukarelaFindingsView';
import { SummaryCards } from './components/SummaryCards';
import { UploadedFileList } from './components/UploadedFileList';
import { UploadZone } from './components/UploadZone';
import type {
  BatchProgress,
  DataTransferRow,
  DetilTransaksiRow,
  FileParseError,
  FilterState,
  FindingItem,
  ManualParResolution,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  ReportKind,
  SortDirection,
  SortField,
  UploadedFileRecord,
} from './types/report';
import { processUploadedFiles } from './utils/batchProcessor';
import {
  evaluateCenterNolPendapatan,
  extractHariMinggon,
} from './utils/centerNolPendapatan';
import {
  buildRecapText,
  evaluateFindingsWithCrossMatch,
  evaluateSukarelaWithdrawals,
  exportDataTransferExcel,
  formatCompactHariTanggal,
} from './utils/formatters';
import { evaluateHariRayaSampling } from './utils/hariRaya';
import {
  clearPersistedSamplingState,
  getSamplingStateFromMemory,
  loadPersistedSamplingState,
  normalizeSamplingBranchKey,
  savePersistedSamplingState,
  type PersistedSamplingState,
  type SamplingPublishMeta,
} from './utils/samplingPersistence';
import {
  buildNaikParPayloadHash,
  clearPendingSharedNaikParPublish,
  clearSharedNaikParFromBranch,
  formatSamplingTimestamp,
  publishSharedNaikParToBranch,
  type SharedNaikParBundle,
  type StaffDirectoryLookupItem,
} from './utils/sharedNaikParSync';
import {
  clearSharedSamplingSessionInCloud,
  fetchSharedSamplingDatasetsFromCloud,
  saveSharedSamplingAnnotationsToCloud,
  saveSharedSamplingFullToCloud,
  subscribeSharedSamplingSessionCloud,
  type SharedSamplingCloudSnapshot,
  type SharedSamplingFullPayload,
} from './utils/sharedSamplingCloudSync';

export interface SamplingModuleProps {
  branchKey?: string;
  publisherName?: string;
  publisherRole?: string;
  activeSyncAuthUid?: string;
  onEnsureDelegateSession?: () => Promise<void>;
  staffDirectory?: StaffDirectoryLookupItem[];
  sharedNaikParBundle?: SharedNaikParBundle;
  onSharedNaikParPublished?: (bundle: SharedNaikParBundle) => void;
  onNotify?: (
    title: string,
    message: string,
    tone?: 'success' | 'info' | 'warning'
  ) => void;
}

interface FolderParseMeta {
  errors: FileParseError[];
  ignoredIrrelevantFiles: string[];
  ignoredNonPdfCount: number;
}

type PendingConfirmAction =
  | { type: 'delete_file'; fileId: string; fileName: string }
  | { type: 'clear_kind'; kind: ReportKind }
  | { type: 'delete_manual_resolution'; id: string; namaAnggota: string }
  | { type: 'reset_all' };

function formatTodayIndonesia(): string {
  const days = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const months = [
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
  const now = new Date();
  return `${days[now.getDay()]}, ${now.getDate()} ${months[now.getMonth()]} ${now.getFullYear()}`;
}

const EMPTY_FOLDER_META: FolderParseMeta = {
  errors: [],
  ignoredIrrelevantFiles: [],
  ignoredNonPdfCount: 0,
};

const INITIAL_PROGRESS: BatchProgress = {
  processed: 0,
  total: 0,
  currentBatch: 0,
  totalBatches: 0,
  currentFileName: '',
  isProcessing: false,
};

const INITIAL_FILTERS: FilterState = {
  search: '',
  namaStaf: 'Semua',
  noCenter: 'Semua',
  hariTanggal: 'Semua',
  status: 'Semua',
};

export default function SamplingModule({
  branchKey = 'default_branch',
  publisherName = 'Manajer Cabang',
  publisherRole = '',
  activeSyncAuthUid = '',
  onEnsureDelegateSession,
  staffDirectory,
  sharedNaikParBundle,
  onSharedNaikParPublished,
  onNotify,
}: SamplingModuleProps = {}) {
  const resolvedBranchKey = useMemo(
    () => normalizeSamplingBranchKey(branchKey),
    [branchKey]
  );

  // Read synchronously from in-memory cache (or localStorage fallback) so switching
  // back to Sampling never flashes 0 reports or resets state.
  const initialCachedRef = useRef<PersistedSamplingState | null | undefined>(
    undefined
  );
  if (initialCachedRef.current === undefined) {
    initialCachedRef.current = getSamplingStateFromMemory(resolvedBranchKey);
  }
  const initialCached = initialCachedRef.current;

  const [uploadedFiles, setUploadedFiles] = useState<UploadedFileRecord[]>(
    () => initialCached?.uploadedFiles ?? []
  );
  const [pendapatanMembers, setPendapatanMembers] = useState<PendapatanMemberRow[]>(
    () => initialCached?.pendapatanMembers ?? []
  );
  const [pendapatanSavings, setPendapatanSavings] = useState<PendapatanSavingsRow[]>(
    () => initialCached?.pendapatanSavings ?? []
  );
  const [detilRows, setDetilRows] = useState<DetilTransaksiRow[]>(
    () => initialCached?.detilRows ?? []
  );
  const [transferRows, setTransferRows] = useState<DataTransferRow[]>(
    () => initialCached?.transferRows ?? []
  );
  const [manualNotes, setManualNotes] = useState<Record<string, string>>(
    () => initialCached?.manualNotes ?? {}
  );
  const [rtlNotes, setRtlNotes] = useState<Record<string, string>>(
    () => initialCached?.rtlNotes ?? {}
  );
  const [sukarelaNotes, setSukarelaNotes] = useState<Record<string, string>>(
    () => initialCached?.sukarelaNotes ?? {}
  );
  const [hariRayaNotes, setHariRayaNotes] = useState<Record<string, string>>(
    () => initialCached?.hariRayaNotes ?? {}
  );
  const [checkedTransfers, setCheckedTransfers] = useState<Record<string, boolean>>(
    () => initialCached?.checkedTransfers ?? {}
  );
  const [checkedDobelAngsuran, setCheckedDobelAngsuran] = useState<Record<string, boolean>>(
    () => initialCached?.checkedDobelAngsuran ?? {}
  );
  const [manualResolutions, setManualResolutions] = useState<ManualParResolution[]>(
    () => initialCached?.manualResolutions ?? []
  );
  const [isManualModalOpen, setIsManualModalOpen] = useState(false);
  const [activeTab, setActiveTab] = useState<'par' | 'sukarela' | 'center_nol'>(
    () => initialCached?.activeTab ?? 'par'
  );
  const [savingsSubTab, setSavingsSubTab] = useState<'sukarela' | 'hari_raya'>(
    () => initialCached?.savingsSubTab ?? 'sukarela'
  );

  const [folderMeta, setFolderMeta] = useState<Record<ReportKind, FolderParseMeta>>(
    () =>
      initialCached?.folderMeta ?? {
        pendapatan: EMPTY_FOLDER_META,
        detil_transaksi: EMPTY_FOLDER_META,
        data_transfer: EMPTY_FOLDER_META,
      }
  );
  const [activeUploadKind, setActiveUploadKind] = useState<ReportKind | null>(null);
  const [hasAnalyzed, setHasAnalyzed] = useState(
    () => initialCached?.hasAnalyzed ?? false
  );
  const [uploadedByName, setUploadedByName] = useState<string>(
    () => initialCached?.uploadedByName ?? ''
  );
  const [uploadedAt, setUploadedAt] = useState<string>(
    () => initialCached?.uploadedAt ?? ''
  );
  const [uploadedAtMs, setUploadedAtMs] = useState<number>(
    () => initialCached?.uploadedAtMs ?? 0
  );
  const [lastPublishMeta, setLastPublishMeta] = useState<SamplingPublishMeta | null>(
    () => initialCached?.lastPublishMeta ?? null
  );
  const [isPublishingNaikPar, setIsPublishingNaikPar] = useState(false);
  const [publishFeedback, setPublishFeedback] = useState<string>('');
  const [isResettingAll, setIsResettingAll] = useState(false);
  const [resetCloudError, setResetCloudError] = useState<string>('');
  const [isHydratingVault, setIsHydratingVault] = useState<boolean>(
    () => initialCached === null
  );

  const [progress, setProgress] = useState<BatchProgress>(INITIAL_PROGRESS);
  const [filters, setFilters] = useState<FilterState>(INITIAL_FILTERS);
  const [sortField, setSortField] = useState<SortField>('noCenter');
  const [sortDirection, setSortDirection] = useState<SortDirection>('asc');
  const [copied, setCopied] = useState(false);
  const [pendingConfirm, setPendingConfirm] = useState<PendingConfirmAction | null>(null);
  const [listCollapseVersion, setListCollapseVersion] = useState(0);

  const abortControllerRef = useRef<AbortController | null>(null);
  const skipNextSaveRef = useRef<boolean>(false);
  const lastAppliedStaffUpdateMsRef = useRef<Record<string, number>>({});
  const cloudRevisionRef = useRef<number>(initialCached?.cloudRevision ?? 0);
  const cloudDataRevisionRef = useRef<number>(
    initialCached?.cloudDataRevision ?? 0
  );
  const pendingLocalAnnotationsSyncRef = useRef<boolean>(false);
  const remoteFetchSeqRef = useRef<number>(0);

  const resolvedUploaderName = useMemo(
    () => String(publisherName || '').trim(),
    [publisherName]
  );

  const activeUploaderDisplayName = useMemo(() => {
    if (uploadedFiles.length === 0) return '';
    return uploadedByName.trim();
  }, [uploadedFiles.length, uploadedByName]);

  // Hydrate full dataset from IndexedDB on fresh page load or branch switch
  useEffect(() => {
    let cancelled = false;
    const syncCached = getSamplingStateFromMemory(resolvedBranchKey);
    if (syncCached) {
      setIsHydratingVault(false);
      return;
    }

    setIsHydratingVault(true);
    void loadPersistedSamplingState(resolvedBranchKey).then((persisted) => {
      if (cancelled) return;
      if (persisted) {
        const persistedCloudRev = Number(persisted.cloudRevision) || 0;
        // Jangan timpa state cloud yang sudah lebih baru tiba sebelum IndexedDB selesai dibaca
        if (
          cloudRevisionRef.current === 0 ||
          persistedCloudRev >= cloudRevisionRef.current
        ) {
          skipNextSaveRef.current = true;
          cloudRevisionRef.current = Math.max(
            cloudRevisionRef.current,
            persistedCloudRev
          );
          cloudDataRevisionRef.current = Math.max(
            cloudDataRevisionRef.current,
            Number(persisted.cloudDataRevision) || 0
          );
          setUploadedFiles(persisted.uploadedFiles || []);
          setPendapatanMembers(persisted.pendapatanMembers || []);
          setPendapatanSavings(persisted.pendapatanSavings || []);
          setDetilRows(persisted.detilRows || []);
          setTransferRows(persisted.transferRows || []);
          setManualNotes(persisted.manualNotes || {});
          setRtlNotes(persisted.rtlNotes || {});
          setSukarelaNotes(persisted.sukarelaNotes || {});
          setHariRayaNotes(persisted.hariRayaNotes || {});
          setCheckedTransfers(persisted.checkedTransfers || {});
          setCheckedDobelAngsuran(persisted.checkedDobelAngsuran || {});
          setManualResolutions(persisted.manualResolutions || []);
          setActiveTab(persisted.activeTab || 'par');
          setSavingsSubTab(persisted.savingsSubTab || 'sukarela');
          setFolderMeta(
            persisted.folderMeta || {
              pendapatan: EMPTY_FOLDER_META,
              detil_transaksi: EMPTY_FOLDER_META,
              data_transfer: EMPTY_FOLDER_META,
            }
          );
          setHasAnalyzed(Boolean(persisted.hasAnalyzed));
          setUploadedByName(
            (persisted.uploadedFiles || []).length > 0
              ? String(persisted.uploadedByName || '').trim()
              : ''
          );
          setUploadedAt(
            (persisted.uploadedFiles || []).length > 0
              ? String(persisted.uploadedAt || '').trim()
              : ''
          );
          setUploadedAtMs(
            (persisted.uploadedFiles || []).length > 0
              ? Number(persisted.uploadedAtMs) || 0
              : 0
          );
          setLastPublishMeta(persisted.lastPublishMeta ?? null);
        }
      }
      setIsHydratingVault(false);
    });

    return () => {
      cancelled = true;
    };
  }, [resolvedBranchKey]);

  // Real-time two-way Firestore listener for branch Sampling session (Manager, Asmen, FSA, MSA)
  useEffect(() => {
    if (!activeSyncAuthUid) return;

    let cancelled = false;
    let activeUnsub: (() => void) | null = null;
    let retryTimer: number | null = null;
    let retryCount = 0;

    const applyRemoteSnapshot = async (
      snapshot: SharedSamplingCloudSnapshot
    ) => {
      if (cancelled) return;
      const incomingRev = snapshot.meta.revision || 0;
      const incomingDataRev = snapshot.meta.dataRevision || 0;

      if (incomingRev > 0 && incomingRev <= cloudRevisionRef.current) {
        return;
      }

      if (snapshot.meta.isCleared) {
        remoteFetchSeqRef.current += 1;
        cloudRevisionRef.current = incomingRev;
        cloudDataRevisionRef.current = incomingDataRev;
        pendingLocalAnnotationsSyncRef.current = false;
        skipNextSaveRef.current = true;
        latestPersistPayloadRef.current = null;
        lastAppliedStaffUpdateMsRef.current = {};
        void clearPersistedSamplingState(resolvedBranchKey);

        setUploadedFiles([]);
        setPendapatanMembers([]);
        setPendapatanSavings([]);
        setDetilRows([]);
        setTransferRows([]);
        setManualNotes({});
        setRtlNotes({});
        setSukarelaNotes({});
        setHariRayaNotes({});
        setCheckedTransfers({});
        setCheckedDobelAngsuran({});
        setManualResolutions([]);
        setFolderMeta({
          pendapatan: EMPTY_FOLDER_META,
          detil_transaksi: EMPTY_FOLDER_META,
          data_transfer: EMPTY_FOLDER_META,
        });
        setHasAnalyzed(false);
        setUploadedByName('');
        setUploadedAt('');
        setUploadedAtMs(0);
        setLastPublishMeta(null);
        setPublishFeedback('');
        setResetCloudError('');
        setFilters(INITIAL_FILTERS);
        setCopied(false);
        setListCollapseVersion((v) => v + 1);
        return;
      }

      const needsDatasetFetch =
        incomingDataRev !== cloudDataRevisionRef.current;

      if (needsDatasetFetch) {
        const fetchSeq = ++remoteFetchSeqRef.current;
        const datasets = await fetchSharedSamplingDatasetsFromCloud(
          snapshot.meta.chunkCount,
          incomingDataRev
        );
        if (cancelled || fetchSeq !== remoteFetchSeqRef.current || !datasets) {
          return;
        }
        cloudRevisionRef.current = incomingRev;
        cloudDataRevisionRef.current = incomingDataRev;
        pendingLocalAnnotationsSyncRef.current = false;

        const hasFiles = snapshot.uploadedFiles.length > 0;
        setUploadedFiles(snapshot.uploadedFiles);
        setPendapatanMembers(datasets.pendapatanMembers);
        setPendapatanSavings(datasets.pendapatanSavings);
        setDetilRows(datasets.detilRows);
        setTransferRows(datasets.transferRows);
        setManualNotes(snapshot.manualNotes);
        setRtlNotes(snapshot.rtlNotes);
        setSukarelaNotes(snapshot.sukarelaNotes);
        setHariRayaNotes(snapshot.hariRayaNotes);
        setCheckedTransfers(snapshot.checkedTransfers);
        setCheckedDobelAngsuran(snapshot.checkedDobelAngsuran);
        setManualResolutions(snapshot.manualResolutions);
        setHasAnalyzed(
          Boolean(
            snapshot.meta.hasAnalyzed ||
              hasFiles ||
              snapshot.manualResolutions.length > 0
          )
        );
        setUploadedByName(hasFiles ? snapshot.meta.uploadedByName : '');
        setUploadedAt(hasFiles ? snapshot.meta.uploadedAt : '');
        setUploadedAtMs(hasFiles ? snapshot.meta.uploadedAtMs : 0);
        setResetCloudError('');
        setListCollapseVersion((v) => v + 1);
        return;
      }

      // Only annotations / metadata updated remotely
      cloudRevisionRef.current = incomingRev;
      pendingLocalAnnotationsSyncRef.current = false;
      const hasFiles = snapshot.uploadedFiles.length > 0;
      setUploadedFiles(snapshot.uploadedFiles);
      setManualNotes(snapshot.manualNotes);
      setRtlNotes(snapshot.rtlNotes);
      setSukarelaNotes(snapshot.sukarelaNotes);
      setHariRayaNotes(snapshot.hariRayaNotes);
      setCheckedTransfers(snapshot.checkedTransfers);
      setCheckedDobelAngsuran(snapshot.checkedDobelAngsuran);
      setManualResolutions(snapshot.manualResolutions);
      setHasAnalyzed(
        Boolean(
          snapshot.meta.hasAnalyzed ||
            hasFiles ||
            snapshot.manualResolutions.length > 0
        )
      );
      setUploadedByName(hasFiles ? snapshot.meta.uploadedByName : '');
      setUploadedAt(hasFiles ? snapshot.meta.uploadedAt : '');
      setUploadedAtMs(hasFiles ? snapshot.meta.uploadedAtMs : 0);
    };

    const attachListener = async () => {
      if (onEnsureDelegateSession) {
        try {
          await onEnsureDelegateSession();
        } catch {
          // Non-fatal for Google-authenticated accounts
        }
      }
      if (cancelled) return;
      activeUnsub = subscribeSharedSamplingSessionCloud(
        resolvedBranchKey,
        (snapshot) => {
          void applyRemoteSnapshot(snapshot);
        },
        (err) => {
          const code = String(
            (err as { code?: unknown } | null)?.code || ''
          ).toLowerCase();
          if (
            !cancelled &&
            retryCount < 2 &&
            (code.includes('permission-denied') ||
              code.includes('unauthenticated'))
          ) {
            retryCount += 1;
            activeUnsub?.();
            activeUnsub = null;
            retryTimer = window.setTimeout(() => {
              if (!cancelled) {
                void attachListener();
              }
            }, 900);
          }
        }
      );
    };

    void attachListener();

    return () => {
      cancelled = true;
      if (retryTimer !== null) {
        window.clearTimeout(retryTimer);
      }
      activeUnsub?.();
    };
  }, [activeSyncAuthUid, resolvedBranchKey, onEnsureDelegateSession]);

  // Merge back any Keterangan Manual / RTL edits submitted by field staff from shared Naik PAR bundle
  // and keep local publish badge aligned when cloud admState/sampling_par_naik is cleared.
  useEffect(() => {
    const cloudMeta = sharedNaikParBundle?.meta;
    const items = sharedNaikParBundle?.items || [];
    const cloudWasCleared = Boolean(
      cloudMeta &&
        cloudMeta.syncSource === 'cloud' &&
        cloudMeta.totalItems === 0 &&
        items.length === 0
    );

    if (cloudWasCleared) {
      setLastPublishMeta((prev) => {
        if (
          prev &&
          prev.syncSource === 'local' &&
          prev.totalItems > 0 &&
          prev.publishedAtMs > (cloudMeta?.publishedAtMs || 0)
        ) {
          return prev;
        }
        return null;
      });
      setPublishFeedback('');
      lastAppliedStaffUpdateMsRef.current = {};
      return;
    }

    if (items.length === 0) return;
    if (uploadedFiles.length === 0 && manualResolutions.length === 0) return;

    const updatedManual: Record<string, string> = {};
    const updatedRtl: Record<string, string> = {};
    let hasManualChanges = false;
    let hasRtlChanges = false;

    for (const item of items) {
      const updatedMs = Number(item.updatedAtMs) || 0;
      if (updatedMs <= 0) continue;
      const lastApplied = lastAppliedStaffUpdateMsRef.current[item.id] || 0;
      if (updatedMs <= lastApplied) continue;
      lastAppliedStaffUpdateMsRef.current[item.id] = updatedMs;
      updatedManual[item.id] = item.keterangan || '';
      updatedRtl[item.id] = item.rtl || '';
      hasManualChanges = true;
      hasRtlChanges = true;
    }

    if (hasManualChanges) {
      setManualNotes((prev) => ({ ...prev, ...updatedManual }));
    }
    if (hasRtlChanges) {
      setRtlNotes((prev) => ({ ...prev, ...updatedRtl }));
    }
  }, [sharedNaikParBundle, uploadedFiles.length, manualResolutions.length]);

  // Keep latest state snapshot in a ref so we can flush cleanly on unmount or tab switch
  const latestPersistPayloadRef = useRef<Omit<
    PersistedSamplingState,
    'version' | 'branchKey' | 'savedAtMs'
  > | null>(null);

  latestPersistPayloadRef.current = {
    uploadedFiles,
    pendapatanMembers,
    pendapatanSavings,
    detilRows,
    transferRows,
    manualNotes,
    rtlNotes,
    sukarelaNotes,
    hariRayaNotes,
    checkedTransfers,
    checkedDobelAngsuran,
    manualResolutions,
    activeTab,
    savingsSubTab,
    hasAnalyzed,
    folderMeta,
    lastPublishMeta,
    uploadedByName: uploadedFiles.length > 0 ? uploadedByName : '',
    uploadedAt: uploadedFiles.length > 0 ? uploadedAt : '',
    uploadedAtMs: uploadedFiles.length > 0 ? uploadedAtMs : 0,
    cloudRevision: cloudRevisionRef.current,
    cloudDataRevision: cloudDataRevisionRef.current,
  };

  // Helper to push full Sampling dataset & metadata two-way to Firestore
  const syncFullSessionSnapshotToCloud = useCallback(
    async (payload: SharedSamplingFullPayload) => {
      if (!activeSyncAuthUid) return;
      const res = await saveSharedSamplingFullToCloud(payload, {
        previousRevision: cloudRevisionRef.current,
        ensureDelegateSession: onEnsureDelegateSession,
      });
      if (res.ok) {
        cloudRevisionRef.current = Math.max(
          cloudRevisionRef.current,
          res.revision
        );
        cloudDataRevisionRef.current = Math.max(
          cloudDataRevisionRef.current,
          res.dataRevision
        );
        pendingLocalAnnotationsSyncRef.current = false;
        if (latestPersistPayloadRef.current) {
          latestPersistPayloadRef.current = {
            ...latestPersistPayloadRef.current,
            cloudRevision: cloudRevisionRef.current,
            cloudDataRevision: cloudDataRevisionRef.current,
          };
          void savePersistedSamplingState(
            resolvedBranchKey,
            latestPersistPayloadRef.current
          );
        }
      } else if (res.message) {
        onNotify?.('Sinkronisasi Sampling Tertunda', res.message, 'warning');
      }
    },
    [activeSyncAuthUid, onEnsureDelegateSession, resolvedBranchKey, onNotify]
  );

  // Debounced auto-save to IndexedDB + in-memory cache whenever Sampling data changes
  useEffect(() => {
    if (isHydratingVault || progress.isProcessing) return;
    if (skipNextSaveRef.current) {
      skipNextSaveRef.current = false;
      return;
    }

    const hasDataToPersist =
      uploadedFiles.length > 0 ||
      pendapatanMembers.length > 0 ||
      pendapatanSavings.length > 0 ||
      detilRows.length > 0 ||
      transferRows.length > 0 ||
      manualResolutions.length > 0 ||
      hasAnalyzed;

    if (!hasDataToPersist) return;

    const timer = window.setTimeout(() => {
      if (latestPersistPayloadRef.current) {
        void savePersistedSamplingState(
          resolvedBranchKey,
          latestPersistPayloadRef.current
        );
      }
    }, 250);

    return () => {
      window.clearTimeout(timer);
    };
  }, [
    resolvedBranchKey,
    isHydratingVault,
    progress.isProcessing,
    uploadedFiles,
    pendapatanMembers,
    pendapatanSavings,
    detilRows,
    transferRows,
    manualNotes,
    rtlNotes,
    sukarelaNotes,
    hariRayaNotes,
    checkedTransfers,
    checkedDobelAngsuran,
    manualResolutions,
    activeTab,
    savingsSubTab,
    hasAnalyzed,
    folderMeta,
    lastPublishMeta,
    uploadedByName,
    uploadedAt,
    uploadedAtMs,
  ]);

  // Debounced lightweight cloud sync for interactive notes, checkboxes, and manual resolutions
  useEffect(() => {
    if (!activeSyncAuthUid || isHydratingVault || progress.isProcessing) return;
    if (!pendingLocalAnnotationsSyncRef.current) return;

    const timer = window.setTimeout(() => {
      if (!pendingLocalAnnotationsSyncRef.current) return;
      pendingLocalAnnotationsSyncRef.current = false;

      void saveSharedSamplingAnnotationsToCloud(
        {
          manualNotes,
          rtlNotes,
          sukarelaNotes,
          hariRayaNotes,
          checkedTransfers,
          checkedDobelAngsuran,
          manualResolutions,
          hasAnalyzed,
        },
        {
          branchKey: resolvedBranchKey,
          previousRevision: cloudRevisionRef.current,
          previousDataRevision: cloudDataRevisionRef.current,
          ensureDelegateSession: onEnsureDelegateSession,
        }
      ).then((res) => {
        if (res.ok) {
          cloudRevisionRef.current = Math.max(
            cloudRevisionRef.current,
            res.revision
          );
          if (latestPersistPayloadRef.current) {
            latestPersistPayloadRef.current = {
              ...latestPersistPayloadRef.current,
              cloudRevision: cloudRevisionRef.current,
            };
          }
        }
      });
    }, 1200);

    return () => {
      window.clearTimeout(timer);
    };
  }, [
    activeSyncAuthUid,
    isHydratingVault,
    progress.isProcessing,
    resolvedBranchKey,
    onEnsureDelegateSession,
    manualNotes,
    rtlNotes,
    sukarelaNotes,
    hariRayaNotes,
    checkedTransfers,
    checkedDobelAngsuran,
    manualResolutions,
    hasAnalyzed,
  ]);

  // Flush synchronously into memory, IndexedDB, and pending annotations cloud sync on unmount
  useEffect(() => {
    return () => {
      const payload = latestPersistPayloadRef.current;
      if (!payload) return;
      const hasData =
        payload.uploadedFiles.length > 0 ||
        payload.pendapatanMembers.length > 0 ||
        payload.manualResolutions.length > 0 ||
        payload.hasAnalyzed;
      if (hasData) {
        void savePersistedSamplingState(resolvedBranchKey, payload);
      }
      if (pendingLocalAnnotationsSyncRef.current && activeSyncAuthUid) {
        pendingLocalAnnotationsSyncRef.current = false;
        void saveSharedSamplingAnnotationsToCloud(
          {
            manualNotes: payload.manualNotes,
            rtlNotes: payload.rtlNotes,
            sukarelaNotes: payload.sukarelaNotes,
            hariRayaNotes: payload.hariRayaNotes,
            checkedTransfers: payload.checkedTransfers,
            checkedDobelAngsuran: payload.checkedDobelAngsuran,
            manualResolutions: payload.manualResolutions,
            hasAnalyzed: payload.hasAnalyzed,
          },
          {
            branchKey: resolvedBranchKey,
            previousRevision: cloudRevisionRef.current,
            previousDataRevision: cloudDataRevisionRef.current,
            ensureDelegateSession: onEnsureDelegateSession,
          }
        );
      }
    };
  }, [resolvedBranchKey, activeSyncAuthUid, onEnsureDelegateSession]);

  const handleResetData = useCallback(async () => {
    if (isResettingAll) return;

    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
      abortControllerRef.current = null;
    }

    // 1. Reset state & antrean lokal Sampling seperti biasa
    remoteFetchSeqRef.current += 1;
    pendingLocalAnnotationsSyncRef.current = false;
    lastAppliedStaffUpdateMsRef.current = {};
    skipNextSaveRef.current = true;
    latestPersistPayloadRef.current = null;
    void clearPersistedSamplingState(resolvedBranchKey);
    clearPendingSharedNaikParPublish();

    setUploadedFiles([]);
    setPendapatanMembers([]);
    setPendapatanSavings([]);
    setDetilRows([]);
    setTransferRows([]);
    setManualNotes({});
    setRtlNotes({});
    setSukarelaNotes({});
    setHariRayaNotes({});
    setCheckedTransfers({});
    setCheckedDobelAngsuran({});
    setManualResolutions([]);
    setIsManualModalOpen(false);
    setActiveTab('par');
    setSavingsSubTab('sukarela');
    setFolderMeta({
      pendapatan: EMPTY_FOLDER_META,
      detil_transaksi: EMPTY_FOLDER_META,
      data_transfer: EMPTY_FOLDER_META,
    });
    setActiveUploadKind(null);
    setHasAnalyzed(false);
    setUploadedByName('');
    setUploadedAt('');
    setUploadedAtMs(0);
    setPublishFeedback('');
    setProgress(INITIAL_PROGRESS);
    setFilters(INITIAL_FILTERS);
    setCopied(false);
    setListCollapseVersion((v) => v + 1);

    // 2. Kosongkan sesi Sampling bersama cabang DAN cabut data shared Kenaikan PAR di Firestore
    setIsResettingAll(true);
    setResetCloudError('');
    try {
      const [sessionClearRes, clearRes] = await Promise.all([
        clearSharedSamplingSessionInCloud({
          branchKey: resolvedBranchKey,
          previousRevision: cloudRevisionRef.current,
          ensureDelegateSession: onEnsureDelegateSession,
        }),
        clearSharedNaikParFromBranch({
          branchKey: resolvedBranchKey,
          clearedByName: publisherName,
          clearedByRole: publisherRole,
          previousRevision: sharedNaikParBundle?.meta?.revision || 0,
        }),
      ]);

      if (sessionClearRes.ok) {
        cloudRevisionRef.current = Math.max(
          cloudRevisionRef.current,
          sessionClearRes.revision
        );
        cloudDataRevisionRef.current = Math.max(
          cloudDataRevisionRef.current,
          sessionClearRes.dataRevision
        );
      }

      if (clearRes.ok && clearRes.syncedToCloud) {
        setLastPublishMeta(null);
        onSharedNaikParPublished?.(clearRes.bundle ?? { meta: null, items: [] });
      }

      if (sessionClearRes.ok && clearRes.ok && clearRes.syncedToCloud) {
        setResetCloudError('');
        onNotify?.('Reset Semua Berhasil', clearRes.message, 'success');
      } else {
        const errMessage =
          !clearRes.ok || !clearRes.syncedToCloud
            ? clearRes.message
            : sessionClearRes.message ||
              'Data Sampling bersama di cloud belum dapat direset. Coba lagi saat koneksi aktif.';
        setResetCloudError(errMessage);
        onNotify?.('Pembagian Cloud Belum Tercabut', errMessage, 'warning');
      }
    } finally {
      setIsResettingAll(false);
    }
  }, [
    isResettingAll,
    resolvedBranchKey,
    publisherName,
    publisherRole,
    sharedNaikParBundle?.meta?.revision,
    onEnsureDelegateSession,
    onSharedNaikParPublished,
    onNotify,
  ]);

  const handleRetryClearCloudNaikPar = useCallback(async () => {
    if (isResettingAll) return;
    setIsResettingAll(true);
    try {
      const [sessionClearRes, clearRes] = await Promise.all([
        clearSharedSamplingSessionInCloud({
          branchKey: resolvedBranchKey,
          previousRevision: cloudRevisionRef.current,
          ensureDelegateSession: onEnsureDelegateSession,
        }),
        clearSharedNaikParFromBranch({
          branchKey: resolvedBranchKey,
          clearedByName: publisherName,
          clearedByRole: publisherRole,
          previousRevision: sharedNaikParBundle?.meta?.revision || 0,
        }),
      ]);

      if (sessionClearRes.ok) {
        cloudRevisionRef.current = Math.max(
          cloudRevisionRef.current,
          sessionClearRes.revision
        );
        cloudDataRevisionRef.current = Math.max(
          cloudDataRevisionRef.current,
          sessionClearRes.dataRevision
        );
      }

      if (clearRes.ok && clearRes.syncedToCloud) {
        setLastPublishMeta(null);
        onSharedNaikParPublished?.(clearRes.bundle ?? { meta: null, items: [] });
      }

      if (sessionClearRes.ok && clearRes.ok && clearRes.syncedToCloud) {
        setResetCloudError('');
        onNotify?.(
          'Pembagian Cloud Dicabut',
          'Data Sampling dan Kenaikan PAR di cloud berhasil dikosongkan.',
          'success'
        );
      } else {
        const errMessage =
          !clearRes.ok || !clearRes.syncedToCloud
            ? clearRes.message
            : sessionClearRes.message ||
              'Data Sampling bersama di cloud belum dapat dikosongkan.';
        setResetCloudError(errMessage);
        onNotify?.('Gagal Mencabut dari Cloud', errMessage, 'warning');
      }
    } finally {
      setIsResettingAll(false);
    }
  }, [
    isResettingAll,
    resolvedBranchKey,
    publisherName,
    publisherRole,
    sharedNaikParBundle?.meta?.revision,
    onEnsureDelegateSession,
    onSharedNaikParPublished,
    onNotify,
  ]);

  const handleDeleteFile = useCallback(
    (fileId: string) => {
      const cur = latestPersistPayloadRef.current;
      const curFiles = cur?.uploadedFiles ?? [];
      const nextFiles = curFiles.filter((f) => f.fileId !== fileId);
      const nextPendapatanMembers = (cur?.pendapatanMembers ?? []).filter(
        (m) => m.fileId !== fileId
      );
      const nextPendapatanSavings = (cur?.pendapatanSavings ?? []).filter(
        (s) => s.fileId !== fileId
      );
      const nextDetilRows = (cur?.detilRows ?? []).filter(
        (d) => d.fileId !== fileId
      );
      const nextTransferRows = (cur?.transferRows ?? []).filter(
        (t) => t.fileId !== fileId
      );

      const filterByFilePrefix = <T,>(rec: Record<string, T>) => {
        const next: Record<string, T> = {};
        for (const [key, val] of Object.entries(rec)) {
          if (!key.startsWith(`${fileId}-`)) {
            next[key] = val;
          }
        }
        return next;
      };

      const nextManualNotes = filterByFilePrefix(cur?.manualNotes ?? {});
      const nextRtlNotes = filterByFilePrefix(cur?.rtlNotes ?? {});
      const nextSukarelaNotes = filterByFilePrefix(cur?.sukarelaNotes ?? {});
      const nextHariRayaNotes = filterByFilePrefix(cur?.hariRayaNotes ?? {});
      const nextCheckedTransfers = filterByFilePrefix(
        cur?.checkedTransfers ?? {}
      );
      const nextCheckedDobel = filterByFilePrefix(
        cur?.checkedDobelAngsuran ?? {}
      );
      const nextManualResolutions = cur?.manualResolutions ?? [];
      const hasRemainingFiles = nextFiles.length > 0;
      const nextHasAnalyzed =
        hasRemainingFiles || nextManualResolutions.length > 0;
      const nextUploader = hasRemainingFiles ? cur?.uploadedByName || '' : '';
      const nextUploadedAt = hasRemainingFiles ? cur?.uploadedAt || '' : '';
      const nextUploadedAtMs = hasRemainingFiles ? cur?.uploadedAtMs || 0 : 0;

      setUploadedFiles(nextFiles);
      if (!hasRemainingFiles) {
        setHasAnalyzed(nextManualResolutions.length > 0);
        setFilters(INITIAL_FILTERS);
        setUploadedByName('');
        setUploadedAt('');
        setUploadedAtMs(0);
      }
      setPendapatanMembers(nextPendapatanMembers);
      setPendapatanSavings(nextPendapatanSavings);
      setDetilRows(nextDetilRows);
      setTransferRows(nextTransferRows);
      setManualNotes(nextManualNotes);
      setRtlNotes(nextRtlNotes);
      setSukarelaNotes(nextSukarelaNotes);
      setHariRayaNotes(nextHariRayaNotes);
      setCheckedTransfers(nextCheckedTransfers);
      setCheckedDobelAngsuran(nextCheckedDobel);
      setCopied(false);

      if (!hasRemainingFiles && nextManualResolutions.length === 0) {
        void clearSharedSamplingSessionInCloud({
          branchKey: resolvedBranchKey,
          previousRevision: cloudRevisionRef.current,
          ensureDelegateSession: onEnsureDelegateSession,
        }).then((res) => {
          if (res.ok) {
            cloudRevisionRef.current = Math.max(
              cloudRevisionRef.current,
              res.revision
            );
            cloudDataRevisionRef.current = Math.max(
              cloudDataRevisionRef.current,
              res.dataRevision
            );
          }
        });
      } else {
        void syncFullSessionSnapshotToCloud({
          branchKey: resolvedBranchKey,
          uploadedByName: nextUploader,
          uploadedAt: nextUploadedAt,
          uploadedAtMs: nextUploadedAtMs,
          uploadedFiles: nextFiles,
          pendapatanMembers: nextPendapatanMembers,
          pendapatanSavings: nextPendapatanSavings,
          detilRows: nextDetilRows,
          transferRows: nextTransferRows,
          manualNotes: nextManualNotes,
          rtlNotes: nextRtlNotes,
          sukarelaNotes: nextSukarelaNotes,
          hariRayaNotes: nextHariRayaNotes,
          checkedTransfers: nextCheckedTransfers,
          checkedDobelAngsuran: nextCheckedDobel,
          manualResolutions: nextManualResolutions,
          hasAnalyzed: nextHasAnalyzed,
        });
      }
    },
    [
      resolvedBranchKey,
      onEnsureDelegateSession,
      syncFullSessionSnapshotToCloud,
    ]
  );

  const handleFilesSelectedForKind = useCallback(
    async (files: File[], kind: ReportKind) => {
      if (abortControllerRef.current) {
        abortControllerRef.current.abort();
      }
      const controller = new AbortController();
      abortControllerRef.current = controller;

      setActiveUploadKind(kind);
      setCopied(false);
      setFolderMeta((prev) => ({
        ...prev,
        [kind]: EMPTY_FOLDER_META,
      }));

      const result = await processUploadedFiles(
        files,
        (prog) => setProgress(prog),
        controller.signal,
        kind
      );

      if (controller.signal.aborted) return;

      const cur = latestPersistPayloadRef.current;
      const nextUploadedFiles = [
        ...(cur?.uploadedFiles ?? []).filter((f) => f.kind !== kind),
        ...result.uploadedFiles,
      ];

      let nextPendapatanMembers = cur?.pendapatanMembers ?? [];
      let nextPendapatanSavings = cur?.pendapatanSavings ?? [];
      let nextDetilRows = cur?.detilRows ?? [];
      let nextTransferRows = cur?.transferRows ?? [];
      let nextManualNotes = cur?.manualNotes ?? {};
      let nextRtlNotes = cur?.rtlNotes ?? {};
      let nextSukarelaNotes = cur?.sukarelaNotes ?? {};
      let nextHariRayaNotes = cur?.hariRayaNotes ?? {};
      let nextCheckedTransfers = cur?.checkedTransfers ?? {};
      let nextCheckedDobel = cur?.checkedDobelAngsuran ?? {};
      const nextManualResolutions = cur?.manualResolutions ?? [];

      if (kind === 'pendapatan') {
        nextPendapatanMembers = result.pendapatanMembers;
        nextPendapatanSavings = result.pendapatanSavings;
        const keptManual: Record<string, string> = {};
        for (const [k, v] of Object.entries(nextManualNotes)) {
          if (k.startsWith('manual-par-')) keptManual[k] = v;
        }
        const keptRtl: Record<string, string> = {};
        for (const [k, v] of Object.entries(nextRtlNotes)) {
          if (k.startsWith('manual-par-')) keptRtl[k] = v;
        }
        nextManualNotes = keptManual;
        nextRtlNotes = keptRtl;
        nextSukarelaNotes = {};
        nextHariRayaNotes = {};
        nextCheckedTransfers = {};
        nextCheckedDobel = {};
      } else if (kind === 'detil_transaksi') {
        nextDetilRows = result.detilRows;
      } else {
        nextTransferRows = result.transferRows;
      }

      const nowMs = Date.now();
      const nowLabel = formatSamplingTimestamp(nowMs);
      const hasResultFiles = result.uploadedFiles.length > 0;
      const hasAnyActiveFiles = nextUploadedFiles.length > 0;
      const nextUploader = hasAnyActiveFiles
        ? hasResultFiles
          ? resolvedUploaderName || cur?.uploadedByName || ''
          : cur?.uploadedByName || ''
        : '';
      const nextUploadedAt = hasAnyActiveFiles
        ? hasResultFiles
          ? nowLabel
          : cur?.uploadedAt || nowLabel
        : '';
      const nextUploadedAtMs = hasAnyActiveFiles
        ? hasResultFiles
          ? nowMs
          : cur?.uploadedAtMs || nowMs
        : 0;

      setUploadedFiles(nextUploadedFiles);
      setPendapatanMembers(nextPendapatanMembers);
      setPendapatanSavings(nextPendapatanSavings);
      setDetilRows(nextDetilRows);
      setTransferRows(nextTransferRows);
      setManualNotes(nextManualNotes);
      setRtlNotes(nextRtlNotes);
      setSukarelaNotes(nextSukarelaNotes);
      setHariRayaNotes(nextHariRayaNotes);
      setCheckedTransfers(nextCheckedTransfers);
      setCheckedDobelAngsuran(nextCheckedDobel);
      if (kind === 'pendapatan') {
        setFilters(INITIAL_FILTERS);
      }

      setFolderMeta((prev) => ({
        ...prev,
        [kind]: {
          errors: result.errors,
          ignoredIrrelevantFiles: result.ignoredIrrelevantFiles,
          ignoredNonPdfCount: result.ignoredNonPdfCount,
        },
      }));

      setUploadedByName(nextUploader);
      setUploadedAt(nextUploadedAt);
      setUploadedAtMs(nextUploadedAtMs);
      setActiveUploadKind(null);
      setHasAnalyzed(true);
      setListCollapseVersion((v) => v + 1);

      // Sinkronkan dua arah ke Firestore agar Manager, Asmen, FSA, dan MSA langsung melihat hasil upload
      if (hasAnyActiveFiles || nextManualResolutions.length > 0) {
        void syncFullSessionSnapshotToCloud({
          branchKey: resolvedBranchKey,
          uploadedByName: nextUploader,
          uploadedAt: nextUploadedAt,
          uploadedAtMs: nextUploadedAtMs,
          uploadedFiles: nextUploadedFiles,
          pendapatanMembers: nextPendapatanMembers,
          pendapatanSavings: nextPendapatanSavings,
          detilRows: nextDetilRows,
          transferRows: nextTransferRows,
          manualNotes: nextManualNotes,
          rtlNotes: nextRtlNotes,
          sukarelaNotes: nextSukarelaNotes,
          hariRayaNotes: nextHariRayaNotes,
          checkedTransfers: nextCheckedTransfers,
          checkedDobelAngsuran: nextCheckedDobel,
          manualResolutions: nextManualResolutions,
          hasAnalyzed: true,
        });
      }
    },
    [resolvedBranchKey, resolvedUploaderName, syncFullSessionSnapshotToCloud]
  );

  const handlePendapatanFilesSelected = useCallback(
    (files: File[]) => handleFilesSelectedForKind(files, 'pendapatan'),
    [handleFilesSelectedForKind]
  );

  const handleDetailFilesSelected = useCallback(
    (files: File[]) => handleFilesSelectedForKind(files, 'detil_transaksi'),
    [handleFilesSelectedForKind]
  );

  const handleTransferFilesSelected = useCallback(
    (files: File[]) => handleFilesSelectedForKind(files, 'data_transfer'),
    [handleFilesSelectedForKind]
  );

  const handleClearKind = useCallback(
    (kind: ReportKind) => {
      const cur = latestPersistPayloadRef.current;
      const nextFiles = (cur?.uploadedFiles ?? []).filter(
        (f) => f.kind !== kind
      );

      let nextPendapatanMembers = cur?.pendapatanMembers ?? [];
      let nextPendapatanSavings = cur?.pendapatanSavings ?? [];
      let nextDetilRows = cur?.detilRows ?? [];
      let nextTransferRows = cur?.transferRows ?? [];
      let nextManualNotes = cur?.manualNotes ?? {};
      let nextRtlNotes = cur?.rtlNotes ?? {};
      let nextSukarelaNotes = cur?.sukarelaNotes ?? {};
      let nextHariRayaNotes = cur?.hariRayaNotes ?? {};
      let nextCheckedTransfers = cur?.checkedTransfers ?? {};
      let nextCheckedDobel = cur?.checkedDobelAngsuran ?? {};
      const nextManualResolutions = cur?.manualResolutions ?? [];

      if (kind === 'pendapatan') {
        nextPendapatanMembers = [];
        nextPendapatanSavings = [];
        const keptManual: Record<string, string> = {};
        for (const [k, v] of Object.entries(nextManualNotes)) {
          if (k.startsWith('manual-par-')) keptManual[k] = v;
        }
        const keptRtl: Record<string, string> = {};
        for (const [k, v] of Object.entries(nextRtlNotes)) {
          if (k.startsWith('manual-par-')) keptRtl[k] = v;
        }
        nextManualNotes = keptManual;
        nextRtlNotes = keptRtl;
        nextSukarelaNotes = {};
        nextHariRayaNotes = {};
        nextCheckedTransfers = {};
        nextCheckedDobel = {};
      } else if (kind === 'detil_transaksi') {
        nextDetilRows = [];
      } else {
        nextTransferRows = [];
      }

      const hasRemainingFiles = nextFiles.length > 0;
      const nextHasAnalyzed =
        hasRemainingFiles || nextManualResolutions.length > 0;
      const nextUploader = hasRemainingFiles ? cur?.uploadedByName || '' : '';
      const nextUploadedAt = hasRemainingFiles ? cur?.uploadedAt || '' : '';
      const nextUploadedAtMs = hasRemainingFiles ? cur?.uploadedAtMs || 0 : 0;

      setUploadedFiles(nextFiles);
      if (!hasRemainingFiles) {
        setHasAnalyzed(nextManualResolutions.length > 0);
        setFilters(INITIAL_FILTERS);
        setUploadedByName('');
        setUploadedAt('');
        setUploadedAtMs(0);
      } else if (kind === 'pendapatan') {
        setFilters(INITIAL_FILTERS);
      }
      setPendapatanMembers(nextPendapatanMembers);
      setPendapatanSavings(nextPendapatanSavings);
      setDetilRows(nextDetilRows);
      setTransferRows(nextTransferRows);
      setManualNotes(nextManualNotes);
      setRtlNotes(nextRtlNotes);
      setSukarelaNotes(nextSukarelaNotes);
      setHariRayaNotes(nextHariRayaNotes);
      setCheckedTransfers(nextCheckedTransfers);
      setCheckedDobelAngsuran(nextCheckedDobel);

      setFolderMeta((prev) => ({
        ...prev,
        [kind]: EMPTY_FOLDER_META,
      }));
      setCopied(false);

      if (!hasRemainingFiles && nextManualResolutions.length === 0) {
        void clearSharedSamplingSessionInCloud({
          branchKey: resolvedBranchKey,
          previousRevision: cloudRevisionRef.current,
          ensureDelegateSession: onEnsureDelegateSession,
        }).then((res) => {
          if (res.ok) {
            cloudRevisionRef.current = Math.max(
              cloudRevisionRef.current,
              res.revision
            );
            cloudDataRevisionRef.current = Math.max(
              cloudDataRevisionRef.current,
              res.dataRevision
            );
          }
        });
      } else {
        void syncFullSessionSnapshotToCloud({
          branchKey: resolvedBranchKey,
          uploadedByName: nextUploader,
          uploadedAt: nextUploadedAt,
          uploadedAtMs: nextUploadedAtMs,
          uploadedFiles: nextFiles,
          pendapatanMembers: nextPendapatanMembers,
          pendapatanSavings: nextPendapatanSavings,
          detilRows: nextDetilRows,
          transferRows: nextTransferRows,
          manualNotes: nextManualNotes,
          rtlNotes: nextRtlNotes,
          sukarelaNotes: nextSukarelaNotes,
          hariRayaNotes: nextHariRayaNotes,
          checkedTransfers: nextCheckedTransfers,
          checkedDobelAngsuran: nextCheckedDobel,
          manualResolutions: nextManualResolutions,
          hasAnalyzed: nextHasAnalyzed,
        });
      }
    },
    [
      resolvedBranchKey,
      onEnsureDelegateSession,
      syncFullSessionSnapshotToCloud,
    ]
  );

  const requestResetAll = useCallback(() => {
    setPendingConfirm({ type: 'reset_all' });
  }, []);

  const requestDeleteFile = useCallback(
    (fileId: string) => {
      const target = uploadedFiles.find((f) => f.fileId === fileId);
      setPendingConfirm({
        type: 'delete_file',
        fileId,
        fileName: target?.fileName || 'File terpilih',
      });
    },
    [uploadedFiles]
  );

  const requestClearPendapatan = useCallback(() => {
    setPendingConfirm({ type: 'clear_kind', kind: 'pendapatan' });
  }, []);

  const requestClearDetail = useCallback(() => {
    setPendingConfirm({ type: 'clear_kind', kind: 'detil_transaksi' });
  }, []);

  const requestClearTransfer = useCallback(() => {
    setPendingConfirm({ type: 'clear_kind', kind: 'data_transfer' });
  }, []);

  const handleSaveManualResolution = useCallback(
    (entry: {
      namaAnggota: string;
      namaStaf: string;
      jumlahOs: number;
      keterangan: string;
    }) => {
      const reportDate =
        uploadedFiles.find(
          (f) => f.kind === 'pendapatan' && f.hariTanggal && f.hariTanggal !== '-'
        )?.hariTanggal ||
        uploadedFiles.find((f) => f.hariTanggal && f.hariTanggal !== '-')?.hariTanggal ||
        formatTodayIndonesia();

      const newId = `manual-par-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      pendingLocalAnnotationsSyncRef.current = true;
      setManualResolutions((prev) => [
        {
          id: newId,
          namaAnggota: entry.namaAnggota,
          namaStaf: entry.namaStaf,
          jumlahOs: entry.jumlahOs,
          keterangan: entry.keterangan,
          hariTanggal: reportDate,
          createdAt: Date.now(),
        },
        ...prev,
      ]);
      setActiveTab('par');
      setIsManualModalOpen(false);
      setCopied(false);
    },
    [uploadedFiles]
  );

  const handleDeleteManualResolution = useCallback((id: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setManualResolutions((prev) => prev.filter((item) => item.id !== id));
    setManualNotes((prev) => {
      if (!(id in prev)) return prev;
      const next = { ...prev };
      delete next[id];
      return next;
    });
    setRtlNotes((prev) => {
      if (!(id in prev)) return prev;
      const next = { ...prev };
      delete next[id];
      return next;
    });
    setCopied(false);
  }, []);

  const requestDeleteManualResolutionById = useCallback(
    (id: string) => {
      const target = manualResolutions.find((item) => item.id === id);
      if (!target) return;
      setPendingConfirm({
        type: 'delete_manual_resolution',
        id: target.id,
        namaAnggota: target.namaAnggota,
      });
    },
    [manualResolutions]
  );

  const requestDeleteManualResolutionItem = useCallback((item: ManualParResolution) => {
    setPendingConfirm({
      type: 'delete_manual_resolution',
      id: item.id,
      namaAnggota: item.namaAnggota,
    });
  }, []);

  const handleConfirmAction = useCallback(async () => {
    if (!pendingConfirm) return;
    if (pendingConfirm.type === 'reset_all') {
      await handleResetData();
      setPendingConfirm(null);
      return;
    }
    if (pendingConfirm.type === 'delete_file') {
      handleDeleteFile(pendingConfirm.fileId);
    } else if (pendingConfirm.type === 'delete_manual_resolution') {
      handleDeleteManualResolution(pendingConfirm.id);
    } else {
      handleClearKind(pendingConfirm.kind);
    }
    setPendingConfirm(null);
  }, [
    pendingConfirm,
    handleResetData,
    handleDeleteFile,
    handleDeleteManualResolution,
    handleClearKind,
  ]);

  const handleCancelConfirm = useCallback(() => {
    if (isResettingAll) return;
    setPendingConfirm(null);
  }, [isResettingAll]);

  const handleUpdateKeterangan = useCallback((id: string, value: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setManualNotes((prev) => ({
      ...prev,
      [id]: value,
    }));
    if (id.startsWith('manual-par-')) {
      setManualResolutions((prev) =>
        prev.map((item) => (item.id === id ? { ...item, keterangan: value } : item))
      );
    }
  }, []);

  const handleUpdateRtl = useCallback((id: string, value: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setRtlNotes((prev) => ({
      ...prev,
      [id]: value,
    }));
  }, []);

  const handleUpdateSukarelaKeterangan = useCallback((id: string, value: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setSukarelaNotes((prev) => ({
      ...prev,
      [id]: value,
    }));
  }, []);

  const handleUpdateHariRayaKeterangan = useCallback((id: string, value: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setHariRayaNotes((prev) => ({
      ...prev,
      [id]: value,
    }));
  }, []);

  const handleToggleTransfer = useCallback((id: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setCheckedTransfers((prev) => ({
      ...prev,
      [id]: !prev[id],
    }));
  }, []);

  const handleToggleDobelAngsuran = useCallback((id: string) => {
    pendingLocalAnnotationsSyncRef.current = true;
    setCheckedDobelAngsuran((prev) => ({
      ...prev,
      [id]: !prev[id],
    }));
  }, []);

  const handleSortChange = useCallback(
    (field: SortField) => {
      if (sortField === field) {
        setSortDirection((prev) => (prev === 'asc' ? 'desc' : 'asc'));
      } else {
        setSortField(field);
        setSortDirection(field === 'jumlahOs' ? 'desc' : 'asc');
      }
    },
    [sortField]
  );

  // Merge folder-level notices cleanly
  const combinedErrors = useMemo(
    () => [
      ...folderMeta.pendapatan.errors,
      ...folderMeta.detil_transaksi.errors,
      ...folderMeta.data_transfer.errors,
    ],
    [folderMeta]
  );

  const combinedIgnoredIrrelevant = useMemo(
    () => [
      ...folderMeta.pendapatan.ignoredIrrelevantFiles,
      ...folderMeta.detil_transaksi.ignoredIrrelevantFiles,
      ...folderMeta.data_transfer.ignoredIrrelevantFiles,
    ],
    [folderMeta]
  );

  const combinedIgnoredNonPdfCount =
    folderMeta.pendapatan.ignoredNonPdfCount +
    folderMeta.detil_transaksi.ignoredNonPdfCount +
    folderMeta.data_transfer.ignoredNonPdfCount;

  // Dynamically cross-match Pendapatan + Detil Transaksi + Data Transfer into findings
  const evaluatedFindings = useMemo(
    () =>
      evaluateFindingsWithCrossMatch(
        pendapatanMembers,
        detilRows,
        transferRows,
        manualNotes,
        rtlNotes,
        checkedDobelAngsuran
      ),
    [pendapatanMembers, detilRows, transferRows, manualNotes, rtlNotes, checkedDobelAngsuran]
  );

  // Merge manual PAR resolutions as Turun PAR items so Summary, List, and Recap stay synchronized
  const findings = useMemo<FindingItem[]>(() => {
    if (manualResolutions.length === 0) return evaluatedFindings;
    const manualItems: FindingItem[] = manualResolutions.map((mr) => ({
      id: mr.id,
      fileId: 'manual-resolution',
      fileName: 'Input Manual',
      noCenter: '-',
      namaCenter: '-',
      hariTanggal: mr.hariTanggal,
      namaStaf: mr.namaStaf,
      kelompok: '',
      noId: '',
      namaNasabah: mr.namaAnggota,
      jenis: '',
      mgKe: 0,
      mgReal: 0,
      balance: mr.jumlahOs,
      dept: 0,
      status: 'Turun PAR',
      konteks: 'Penyelesaian Manual',
      isManualResolution: true,
      jumlahOs: mr.jumlahOs,
      keterangan: manualNotes[mr.id] ?? mr.keterangan,
      rtl: rtlNotes[mr.id] ?? '',
    }));
    return [...manualItems, ...evaluatedFindings];
  }, [evaluatedFindings, manualResolutions, manualNotes, rtlNotes]);

  const staffSuggestions = useMemo(() => {
    const names = new Set<string>();
    for (const f of uploadedFiles) {
      if (f.namaStaf && f.namaStaf !== '-' && f.namaStaf !== 'Tidak Terdeteksi') {
        names.add(f.namaStaf);
      }
    }
    for (const m of pendapatanMembers) {
      if (m.namaStaf && m.namaStaf !== '-' && m.namaStaf !== 'Tidak Terdeteksi') {
        names.add(m.namaStaf);
      }
    }
    for (const mr of manualResolutions) {
      if (mr.namaStaf) names.add(mr.namaStaf);
    }
    return Array.from(names).sort((a, b) => a.localeCompare(b, 'id'));
  }, [uploadedFiles, pendapatanMembers, manualResolutions]);

  // Dynamically evaluate Pengambilan Simpanan Sukarela findings
  const sukarelaFindings = useMemo(
    () => evaluateSukarelaWithdrawals(pendapatanSavings, detilRows, sukarelaNotes),
    [pendapatanSavings, detilRows, sukarelaNotes]
  );

  const checkedTransferFindings = useMemo(
    () => findings.filter((item) => Boolean(checkedTransfers[item.id])),
    [findings, checkedTransfers]
  );

  // Independently evaluate Sampling Hari Raya from Pendapatan SIMPANAN HARI RAYA block
  // with Transfer status synchronized from Data Transfer files & manual Transfer checkboxes
  const hariRayaFindings = useMemo(
    () =>
      evaluateHariRayaSampling(
        pendapatanSavings,
        hariRayaNotes,
        transferRows,
        checkedTransferFindings
      ),
    [pendapatanSavings, hariRayaNotes, transferRows, checkedTransferFindings]
  );

  // Independently evaluate Center Nol Pendapatan strictly from Pendapatan files
  const centerNolItems = useMemo(
    () =>
      evaluateCenterNolPendapatan(uploadedFiles, pendapatanMembers, pendapatanSavings),
    [uploadedFiles, pendapatanMembers, pendapatanSavings]
  );

  const sukarelaSummary = useMemo(() => {
    let total = 0;
    for (const item of sukarelaFindings) {
      total += item.jumlahPengambilan;
    }
    return { count: sukarelaFindings.length, total };
  }, [sukarelaFindings]);

  const fileCounts = useMemo(() => {
    let pendapatan = 0;
    let detil = 0;
    let transfer = 0;
    for (const f of uploadedFiles) {
      if (f.kind === 'pendapatan') pendapatan += 1;
      else if (f.kind === 'detil_transaksi') detil += 1;
      else transfer += 1;
    }
    return { pendapatan, detil, transfer };
  }, [uploadedFiles]);

  const fileNamesByKind = useMemo(() => {
    const pendapatan: string[] = [];
    const detil: string[] = [];
    const transfer: string[] = [];
    for (const f of uploadedFiles) {
      if (f.kind === 'pendapatan') pendapatan.push(f.fileName);
      else if (f.kind === 'detil_transaksi') detil.push(f.fileName);
      else transfer.push(f.fileName);
    }
    return { pendapatan, detil, transfer };
  }, [uploadedFiles]);

  // Extract transaction Day & Date prioritizing Pendapatan files, falling back to Detail files
  const transactionDateInfo = useMemo(() => {
    const isUsableDate = (val?: string): boolean => {
      const t = (val || '').trim();
      return Boolean(t && t !== '-' && t !== 'Tidak Terdeteksi');
    };

    const formatFullHariTanggal = (raw: string): string => {
      const { hari, tanggal } = formatCompactHariTanggal(raw);
      if (tanggal) {
        return `${hari}, ${tanggal}`;
      }
      const derivedDay = extractHariMinggon(raw);
      if (derivedDay && derivedDay !== '-' && derivedDay.toLowerCase() !== hari.toLowerCase()) {
        return `${derivedDay}, ${hari}`;
      }
      return hari;
    };

    const collectDates = (rawList: string[]): string[] => {
      const seen = new Set<string>();
      const out: string[] = [];
      for (const raw of rawList) {
        if (!isUsableDate(raw)) continue;
        const formatted = formatFullHariTanggal(raw);
        if (!formatted || formatted === '-') continue;
        const key = formatted.toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          out.push(formatted);
        }
      }
      return out;
    };

    const pendapatanRawDates = [
      ...uploadedFiles.filter((f) => f.kind === 'pendapatan').map((f) => f.hariTanggal),
      ...pendapatanMembers.map((m) => m.hariTanggal),
      ...pendapatanSavings.map((s) => s.hariTanggal),
    ];
    let uniqueDates = collectDates(pendapatanRawDates);

    if (uniqueDates.length === 0) {
      const detailRawDates = uploadedFiles
        .filter((f) => f.kind === 'detil_transaksi')
        .map((f) => f.hariTanggal);
      uniqueDates = collectDates(detailRawDates);
    }

    if (uniqueDates.length === 0) {
      return { label: '', tooltip: '' };
    }
    if (uniqueDates.length === 1) {
      return { label: uniqueDates[0], tooltip: uniqueDates[0] };
    }
    if (uniqueDates.length === 2) {
      const joined = `${uniqueDates[0]} · ${uniqueDates[1]}`;
      return { label: joined, tooltip: joined };
    }
    return {
      label: `${uniqueDates[0]} (+${uniqueDates.length - 1} tgl)`,
      tooltip: uniqueDates.join(' · '),
    };
  }, [uploadedFiles, pendapatanMembers, pendapatanSavings]);

  // Overall Summary Metrics (exclude checked Transfer rows from Naik PAR totals)
  const summaryStats = useMemo(() => {
    let parBaruCount = 0;
    let parBaruOsTotal = 0;
    let osBerkurangCount = 0;
    let osBerkurangOsTotal = 0;
    let turunParCount = 0;
    let turunParOsTotal = 0;

    for (const item of findings) {
      if (item.status === 'Naik PAR') {
        if (!checkedTransfers[item.id]) {
          parBaruCount += 1;
          parBaruOsTotal += item.jumlahOs;
        }
      } else if (item.status === 'Turun PAR') {
        turunParCount += 1;
        turunParOsTotal += item.jumlahOs;
      } else {
        osBerkurangCount += 1;
        osBerkurangOsTotal += item.jumlahOs;
      }
    }

    return {
      parBaruCount,
      parBaruOsTotal,
      osBerkurangCount,
      osBerkurangOsTotal,
      turunParCount,
      turunParOsTotal,
    };
  }, [findings, checkedTransfers]);

  // Filtered and Sorted Findings
  const filteredFindings = useMemo(() => {
    const query = filters.search.trim().toLowerCase();

    const filtered = findings.filter((item) => {
      if (filters.namaStaf !== 'Semua' && item.namaStaf !== filters.namaStaf) {
        return false;
      }
      if (filters.noCenter !== 'Semua' && item.noCenter !== filters.noCenter) {
        return false;
      }
      if (filters.hariTanggal !== 'Semua' && item.hariTanggal !== filters.hariTanggal) {
        return false;
      }
      if (filters.status !== 'Semua' && item.status !== filters.status) {
        return false;
      }
      if (query) {
        const matchName = item.namaNasabah.toLowerCase().includes(query);
        const matchCenter = item.noCenter.toLowerCase().includes(query);
        const matchId = item.noId.toLowerCase().includes(query);
        if (!matchName && !matchCenter && !matchId) {
          return false;
        }
      }
      return true;
    });

    const sorted = [...filtered].sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'jumlahOs':
          cmp = a.jumlahOs - b.jumlahOs;
          break;
        case 'noCenter':
          cmp = a.noCenter.localeCompare(b.noCenter, 'id', { numeric: true });
          break;
        case 'namaNasabah':
          cmp = a.namaNasabah.localeCompare(b.namaNasabah, 'id');
          break;
        case 'hariTanggal':
          cmp = a.hariTanggal.localeCompare(b.hariTanggal, 'id');
          break;
        case 'namaStaf':
          cmp = a.namaStaf.localeCompare(b.namaStaf, 'id');
          break;
        case 'status':
          cmp = a.status.localeCompare(b.status, 'id');
          break;
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });

    return sorted;
  }, [findings, filters, sortField, sortDirection]);

  const checkedTransferCount = useMemo(
    () => findings.reduce((count, item) => count + (checkedTransfers[item.id] ? 1 : 0), 0),
    [findings, checkedTransfers]
  );

  const activeRecapCount = useMemo(
    () => filteredFindings.filter((item) => !checkedTransfers[item.id]).length,
    [filteredFindings, checkedTransfers]
  );

  const handleCopyRecap = async () => {
    if (filteredFindings.length === 0) return;
    const text = buildRecapText(filteredFindings, checkedTransfers);
    try {
      await navigator.clipboard.writeText(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 2200);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand('copy');
      document.body.removeChild(textarea);
      setCopied(true);
      setTimeout(() => setCopied(false), 2200);
    }
  };

  const activeNaikParFindings = useMemo(
    () =>
      findings.filter(
        (item) => item.status === 'Naik PAR' && !checkedTransfers[item.id]
      ),
    [findings, checkedTransfers]
  );

  const currentNaikParHash = useMemo(
    () => buildNaikParPayloadHash(activeNaikParFindings),
    [activeNaikParFindings]
  );

  const effectivePublishMeta = useMemo<SamplingPublishMeta | null>(() => {
    const cloudMeta = sharedNaikParBundle?.meta;
    const cloudItemCount = sharedNaikParBundle?.items.length || 0;
    const cloudWasCleared = Boolean(
      cloudMeta &&
        cloudMeta.syncSource === 'cloud' &&
        cloudMeta.totalItems === 0 &&
        cloudItemCount === 0
    );

    if (cloudWasCleared) {
      if (
        lastPublishMeta &&
        lastPublishMeta.syncSource === 'local' &&
        lastPublishMeta.totalItems > 0 &&
        lastPublishMeta.publishedAtMs > (cloudMeta?.publishedAtMs || 0)
      ) {
        return lastPublishMeta;
      }
      return null;
    }

    if (
      cloudMeta &&
      (!lastPublishMeta || cloudMeta.publishedAtMs >= lastPublishMeta.publishedAtMs)
    ) {
      if (cloudMeta.totalItems > 0 || cloudItemCount > 0) {
        return {
          publishedAtMs: cloudMeta.publishedAtMs,
          publishedAtLabel: cloudMeta.publishedAtLabel,
          publishedByName: cloudMeta.publishedByName,
          payloadHash: cloudMeta.payloadHash,
          totalItems: cloudItemCount > 0 ? cloudItemCount : cloudMeta.totalItems,
          staffCount: cloudMeta.staffCount,
          syncSource: cloudMeta.syncSource,
        };
      }
    }
    if (lastPublishMeta && lastPublishMeta.totalItems > 0) {
      return lastPublishMeta;
    }
    return null;
  }, [lastPublishMeta, sharedNaikParBundle]);

  const isCurrentNaikParPendingCloud = Boolean(
    activeNaikParFindings.length > 0 &&
      effectivePublishMeta &&
      effectivePublishMeta.syncSource === 'local' &&
      effectivePublishMeta.payloadHash === currentNaikParHash
  );

  const isCurrentNaikParAlreadySent = Boolean(
    activeNaikParFindings.length > 0 &&
      effectivePublishMeta &&
      effectivePublishMeta.syncSource === 'cloud' &&
      effectivePublishMeta.payloadHash === currentNaikParHash
  );

  const handlePublishNaikParToStaff = useCallback(async () => {
    if (
      isPublishingNaikPar ||
      activeNaikParFindings.length === 0 ||
      isCurrentNaikParAlreadySent
    ) {
      return;
    }

    setIsPublishingNaikPar(true);
    setPublishFeedback('');
    setResetCloudError('');
    try {
      const res = await publishSharedNaikParToBranch({
        branchKey: resolvedBranchKey,
        findings,
        checkedTransfers,
        publishedByName: publisherName,
        publishedByRole: publisherRole,
        transactionDateLabel: transactionDateInfo.label,
        previousRevision: sharedNaikParBundle?.meta?.revision || 0,
        staffDirectory,
      });

      if (res.ok && res.bundle.meta) {
        const nextMeta: SamplingPublishMeta = {
          publishedAtMs: res.bundle.meta.publishedAtMs,
          publishedAtLabel: res.bundle.meta.publishedAtLabel,
          publishedByName: res.bundle.meta.publishedByName,
          payloadHash: res.bundle.meta.payloadHash,
          totalItems: res.bundle.meta.totalItems,
          staffCount: res.bundle.meta.staffCount,
          syncSource: res.syncedToCloud ? 'cloud' : 'local',
        };
        setLastPublishMeta(nextMeta);
        setPublishFeedback(res.message);
        onSharedNaikParPublished?.(res.bundle);
        onNotify?.(
          res.syncedToCloud
            ? 'Kenaikan PAR Dibagikan ke Staf'
            : 'Kenaikan PAR Tersimpan Lokal',
          res.message,
          res.syncedToCloud ? 'success' : 'warning'
        );
      }
    } finally {
      setIsPublishingNaikPar(false);
    }
  }, [
    isPublishingNaikPar,
    activeNaikParFindings.length,
    isCurrentNaikParAlreadySent,
    resolvedBranchKey,
    findings,
    checkedTransfers,
    publisherName,
    publisherRole,
    transactionDateInfo.label,
    sharedNaikParBundle,
    staffDirectory,
    onSharedNaikParPublished,
    onNotify,
  ]);

  const hasAnySessionState =
    hasAnalyzed ||
    uploadedFiles.length > 0 ||
    manualResolutions.length > 0 ||
    combinedErrors.length > 0 ||
    combinedIgnoredIrrelevant.length > 0 ||
    Boolean(effectivePublishMeta && effectivePublishMeta.totalItems > 0) ||
    Boolean(resetCloudError);

  return (
    <div className="bg-slate-50 text-slate-900 flex flex-col rounded-2xl border border-slate-200 shadow-xs overflow-x-clip">
      {/* Compact Sticky Top Bar */}
      <header className="sticky top-16 z-20 bg-white/95 backdrop-blur-md border-b border-slate-200 rounded-t-2xl">
        <div className="max-w-7xl mx-auto px-3 sm:px-5 min-h-[44px] sm:min-h-[48px] py-1.5 flex flex-wrap items-center justify-between gap-2 sm:gap-3">
          <div className="flex items-center gap-2 min-w-0">
            <div className="w-7 h-7 rounded-lg bg-teal-600 text-white flex items-center justify-center shrink-0">
              <FileText className="w-3.5 h-3.5" strokeWidth={2} />
            </div>
            <div className="min-w-0">
              <h1 className="text-[13px] sm:text-[15px] font-bold tracking-tight text-slate-900 leading-tight truncate">
                Sampling PAR dan Tabungan
              </h1>
              {activeUploaderDisplayName && (
                <p className="text-[11px] font-normal text-slate-500 leading-tight truncate mt-0.5">
                  Diinput oleh {activeUploaderDisplayName}
                </p>
              )}
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0 ml-auto">
            {!progress.isProcessing && activeNaikParFindings.length > 0 && (
              <button
                type="button"
                disabled={isPublishingNaikPar || isCurrentNaikParAlreadySent}
                onClick={() => void handlePublishNaikParToStaff()}
                title={
                  isCurrentNaikParAlreadySent && effectivePublishMeta
                    ? `Sudah dikirim pada ${effectivePublishMeta.publishedAtLabel}`
                    : `Bagikan ${activeNaikParFindings.length} data Naik PAR ke staf terkait`
                }
                className={`min-h-[30px] sm:min-h-[34px] px-2.5 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg transition-colors inline-flex items-center gap-1 sm:gap-1.5 whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 ${
                  isCurrentNaikParAlreadySent
                    ? 'bg-emerald-50 text-emerald-700 border border-emerald-200 cursor-default'
                    : 'bg-rose-600 hover:bg-rose-700 active:scale-[0.99] text-white shadow-xs cursor-pointer disabled:opacity-60'
                }`}
              >
                {isCurrentNaikParAlreadySent ? (
                  <>
                    <CheckCircle2 className="w-3.5 h-3.5 shrink-0" strokeWidth={2.2} />
                    <span>Terkirim ke Staf</span>
                  </>
                ) : (
                  <>
                    <Send className="w-3 h-3 sm:w-3.5 sm:h-3.5 shrink-0" strokeWidth={2} />
                    <span>
                      {isPublishingNaikPar
                        ? 'Mengirim...'
                        : isCurrentNaikParPendingCloud
                          ? `Kirim ke Cloud (${activeNaikParFindings.length})`
                          : effectivePublishMeta
                            ? `Bagikan Pembaruan (${activeNaikParFindings.length})`
                            : `Bagikan ke Staf (${activeNaikParFindings.length})`}
                    </span>
                  </>
                )}
              </button>
            )}

            {(hasAnySessionState || progress.isProcessing) && (
              <button
                type="button"
                disabled={isResettingAll}
                onClick={requestResetAll}
                className="min-h-[30px] sm:min-h-[34px] px-2.5 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 disabled:opacity-60 rounded-lg transition-colors inline-flex items-center gap-1 sm:gap-1.5 whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 cursor-pointer"
              >
                <RotateCcw
                  className={`w-3 h-3 sm:w-3.5 sm:h-3.5 ${isResettingAll ? 'animate-spin' : ''}`}
                  strokeWidth={2}
                />
                {isResettingAll ? 'Mereset...' : 'Reset Semua'}
              </button>
            )}
          </div>
        </div>

        {/* Sent status & timestamp bar for Naik PAR publication */}
        {effectivePublishMeta && (activeNaikParFindings.length > 0 || effectivePublishMeta.totalItems > 0) && (
          <div className="max-w-7xl mx-auto px-3 sm:px-5 pb-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] border-t border-slate-100 pt-1">
            <div className="flex flex-wrap items-center gap-1.5 text-slate-600">
              <span
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md font-semibold ${
                  resetCloudError
                    ? 'bg-rose-50 text-rose-700 border border-rose-200'
                    : isCurrentNaikParAlreadySent ||
                        (activeNaikParFindings.length === 0 &&
                          effectivePublishMeta.syncSource === 'cloud')
                      ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                      : 'bg-amber-50 text-amber-800 border border-amber-200'
                }`}
              >
                {resetCloudError ? (
                  <AlertTriangle className="w-3 h-3 shrink-0" strokeWidth={2} />
                ) : (
                  <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                )}
                {resetCloudError
                  ? 'Pembagian Cloud Masih Aktif (Belum Tercabut)'
                  : isCurrentNaikParAlreadySent
                    ? 'Naik PAR Terkirim ke Cloud'
                    : activeNaikParFindings.length === 0 &&
                        effectivePublishMeta.syncSource === 'cloud'
                      ? 'Pembagian Naik PAR Aktif di Staf'
                      : isCurrentNaikParPendingCloud
                        ? 'Tersimpan Lokal · Belum Sinkron Cloud'
                        : 'Ada Perubahan Belum Dibagikan'}
              </span>
              <span className="tabular-nums font-medium text-slate-700">
                Terakhir kirim: <strong>{effectivePublishMeta.publishedAtLabel}</strong>
              </span>
              <span className="text-slate-500">
                · {effectivePublishMeta.totalItems} Naik PAR ({effectivePublishMeta.staffCount} staf)
                {effectivePublishMeta.syncSource === 'local' ? ' · Offline/Lokal' : ''}
              </span>
            </div>
            {publishFeedback && (
              <span className="text-teal-700 font-medium">{publishFeedback}</span>
            )}
          </div>
        )}

        {/* Clear cloud revocation error banner (keeps sync status honest on offline/permission errors) */}
        {resetCloudError && (
          <div
            role="alert"
            className="max-w-7xl mx-auto px-3 sm:px-5 pb-2 pt-1.5 border-t border-rose-100 bg-rose-50/70"
          >
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs text-rose-800">
              <div className="flex items-start gap-2 min-w-0">
                <AlertTriangle
                  className="w-4 h-4 text-rose-600 shrink-0 mt-0.5"
                  strokeWidth={2}
                />
                <span className="leading-relaxed font-medium">{resetCloudError}</span>
              </div>
              <button
                type="button"
                disabled={isResettingAll}
                onClick={() => void handleRetryClearCloudNaikPar()}
                className="self-start sm:self-center shrink-0 min-h-[30px] px-3 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-60 text-white text-[11px] font-bold transition-colors cursor-pointer"
              >
                {isResettingAll ? 'Mencabut...' : 'Coba Cabut Lagi'}
              </button>
            </div>
          </div>
        )}
      </header>

      {/* Main Content */}
      <div className="flex-1 max-w-7xl w-full mx-auto px-2.5 sm:px-5 py-2 sm:py-3.5 space-y-2 sm:space-y-3">
        {/* Unified Upload Bar & Modal / Progress Area */}
        <UploadZone
          onPendapatanFilesSelected={handlePendapatanFilesSelected}
          onDetailFilesSelected={handleDetailFilesSelected}
          onTransferFilesSelected={handleTransferFilesSelected}
          onClearPendapatan={requestClearPendapatan}
          onClearDetail={requestClearDetail}
          onClearTransfer={requestClearTransfer}
          pendapatanFileCount={fileCounts.pendapatan}
          detailFileCount={fileCounts.detil}
          transferFileCount={fileCounts.transfer}
          pendapatanFileNames={fileNamesByKind.pendapatan}
          detailFileNames={fileNamesByKind.detil}
          transferFileNames={fileNamesByKind.transfer}
          storageScopeKey={resolvedBranchKey}
          activeUploadKind={activeUploadKind}
          progress={progress}
          errors={combinedErrors}
          ignoredIrrelevantFiles={combinedIgnoredIrrelevant}
          ignoredNonPdfCount={combinedIgnoredNonPdfCount}
          compact={hasAnySessionState}
          isConfirmOpen={pendingConfirm !== null}
        />

        {/* Post-Analysis Results */}
        {!progress.isProcessing && (uploadedFiles.length > 0 || manualResolutions.length > 0) && (
          <>
            <SummaryCards
              pendapatanFileCount={fileCounts.pendapatan}
              detilFileCount={fileCounts.detil}
              transferFileCount={fileCounts.transfer}
              parBaruCount={summaryStats.parBaruCount}
              parBaruOsTotal={summaryStats.parBaruOsTotal}
              osBerkurangCount={summaryStats.osBerkurangCount}
              osBerkurangOsTotal={summaryStats.osBerkurangOsTotal}
              turunParCount={summaryStats.turunParCount}
              turunParOsTotal={summaryStats.turunParOsTotal}
              sukarelaCount={sukarelaSummary.count}
              sukarelaTotal={sukarelaSummary.total}
              transactionDateLabel={transactionDateInfo.label}
              transactionDateTooltip={transactionDateInfo.tooltip}
              onSelectSukarelaTab={() => setActiveTab('sukarela')}
            />

            {uploadedFiles.length > 0 && (
              <UploadedFileList
                files={uploadedFiles}
                onDeleteFile={requestDeleteFile}
                collapseTrigger={listCollapseVersion}
              />
            )}

            {fileCounts.pendapatan === 0 && manualResolutions.length === 0 ? (
              <div className="bg-white border border-slate-200 rounded-xl p-5 text-center space-y-2.5">
                <div>
                  <h2 className="text-sm sm:text-base font-semibold text-slate-900">
                    Data Pembanding Sudah Terbaca ({fileCounts.detil} Detail · {fileCounts.transfer} Transfer)
                  </h2>
                  <p className="text-xs sm:text-sm text-slate-500 mt-1 max-w-lg mx-auto">
                    Silakan unggah <span className="font-semibold text-slate-700">Folder Pendapatan</span> di atas untuk memproses deteksi Naik PAR, OS Berkurang, Turun PAR, serta Pengambilan Simpanan Sukarela.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setIsManualModalOpen(true)}
                  className="min-h-[34px] px-3 py-1.5 bg-teal-600 hover:bg-teal-700 text-white text-xs sm:text-sm font-semibold rounded-lg transition-colors inline-flex items-center justify-center gap-1.5"
                >
                  <Plus className="w-4 h-4" strokeWidth={2.25} />
                  Tambah Penyelesaian Manual
                </button>
              </div>
            ) : (
              <>
                {/* 1. Unified Compact Mode Controls: + | PAR | TAB | CTR NOL */}
                <div
                  role="tablist"
                  aria-label="Input Penyelesaian Manual dan Mode Sampling"
                  className="bg-white border border-slate-200 rounded-xl p-1 grid grid-cols-[auto_minmax(0,1fr)_minmax(0,1fr)_minmax(0,1.25fr)] sm:inline-flex items-center gap-1 w-full sm:w-auto"
                >
                  <button
                    type="button"
                    onClick={() => setIsManualModalOpen(true)}
                    title="Tambah Penyelesaian PAR Manual"
                    aria-label="Tambah Penyelesaian PAR Manual"
                    className="w-8 sm:w-9 min-h-[32px] sm:min-h-[34px] rounded-lg bg-teal-50 hover:bg-teal-100 active:scale-[0.98] border border-teal-300 text-teal-700 hover:text-teal-800 inline-flex items-center justify-center shrink-0 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600"
                  >
                    <Plus className="w-4 h-4" strokeWidth={2.5} />
                  </button>

                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'par'}
                    aria-label="Sampling PAR"
                    title="Sampling PAR"
                    onClick={() => setActiveTab('par')}
                    className={`min-w-0 min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-3 py-1 rounded-lg text-[11px] sm:text-xs font-bold tracking-tight transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap ${
                      activeTab === 'par'
                        ? 'bg-teal-600 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                    }`}
                  >
                    <FileText
                      className="hidden sm:block w-3.5 h-3.5 shrink-0"
                      strokeWidth={2}
                    />
                    <span>PAR</span>
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] sm:text-[11px] tabular-nums font-bold leading-none shrink-0 ${
                        activeTab === 'par'
                          ? 'bg-teal-700 text-white'
                          : 'bg-slate-100 text-slate-700'
                      }`}
                    >
                      {findings.length}
                    </span>
                  </button>

                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'sukarela'}
                    aria-label="Sampling Tabungan"
                    title="Sampling Tabungan"
                    onClick={() => setActiveTab('sukarela')}
                    className={`min-w-0 min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-3 py-1 rounded-lg text-[11px] sm:text-xs font-bold tracking-tight transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap ${
                      activeTab === 'sukarela'
                        ? 'bg-teal-600 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                    }`}
                  >
                    <Wallet
                      className="hidden sm:block w-3.5 h-3.5 shrink-0"
                      strokeWidth={2}
                    />
                    <span>TAB</span>
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] sm:text-[11px] tabular-nums font-bold leading-none shrink-0 ${
                        activeTab === 'sukarela'
                          ? 'bg-teal-700 text-white'
                          : sukarelaFindings.length > 0
                            ? 'bg-red-50 text-red-700 border border-red-200'
                            : 'bg-slate-100 text-slate-700'
                      }`}
                    >
                      {sukarelaFindings.length}
                    </span>
                  </button>

                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'center_nol'}
                    aria-label="Center Nol Pendapatan"
                    title="Center Nol Pendapatan"
                    onClick={() => setActiveTab('center_nol')}
                    className={`min-w-0 min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-3 py-1 rounded-lg text-[11px] sm:text-xs font-bold tracking-tight transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap ${
                      activeTab === 'center_nol'
                        ? 'bg-teal-600 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                    }`}
                  >
                    <Building2
                      className="hidden sm:block w-3.5 h-3.5 shrink-0"
                      strokeWidth={2}
                    />
                    <span className="truncate">CTR NOL</span>
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] sm:text-[11px] tabular-nums font-bold leading-none shrink-0 ${
                        activeTab === 'center_nol'
                          ? 'bg-teal-700 text-white'
                          : centerNolItems.length > 0
                            ? 'bg-red-50 text-red-700 border border-red-200'
                            : 'bg-slate-100 text-slate-700'
                      }`}
                    >
                      {centerNolItems.length}
                    </span>
                  </button>
                </div>

                {activeTab === 'par' ? (
                  <>
                    {findings.length > 0 && (
                      /* 2. Combined Row: Status Dropdown + Count + Salin Rekap + Data Transfer (.xlsx) */
                      <FilterBar
                        filters={filters}
                        onChange={setFilters}
                        totalCount={findings.length}
                        filteredCount={filteredFindings.length}
                        actions={
                          <div className="contents sm:flex sm:items-center sm:gap-1.5 sm:ml-auto">
                            <button
                              type="button"
                              disabled={filteredFindings.length === 0}
                              onClick={handleCopyRecap}
                              title={`Salin Rekap Teks (${activeRecapCount})`}
                              className="w-full sm:w-auto min-w-0 min-h-[32px] sm:min-h-[34px] px-2 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border border-teal-600 text-teal-700 bg-white hover:bg-teal-50 disabled:opacity-40 disabled:pointer-events-none transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap"
                            >
                              {copied ? (
                                <>
                                  <Check className="w-3.5 h-3.5 text-teal-700 shrink-0" strokeWidth={2} />
                                  <span className="truncate">Tersalin</span>
                                </>
                              ) : (
                                <>
                                  <Copy className="hidden sm:block w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
                                  <span className="truncate">Salin Rekap ({activeRecapCount})</span>
                                </>
                              )}
                            </button>

                            <button
                              type="button"
                              disabled={checkedTransferCount === 0 && transferRows.length === 0}
                              onClick={() =>
                                exportDataTransferExcel(findings, checkedTransfers, transferRows)
                              }
                              title="Download Data Transfer (.xlsx)"
                              className="w-full sm:w-auto min-w-0 min-h-[32px] sm:min-h-[34px] px-2 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border border-teal-700 bg-teal-50 hover:bg-teal-100 text-teal-800 disabled:opacity-40 disabled:pointer-events-none transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap"
                            >
                              <Download className="hidden sm:block w-3.5 h-3.5 text-teal-700 shrink-0" strokeWidth={2} />
                              <span className="sm:hidden truncate">Transfer (.xlsx)</span>
                              <span className="hidden sm:inline">Data Transfer (.xlsx)</span>
                            </button>
                          </div>
                        }
                      />
                    )}

                    {/* 3. Findings List */}
                    <FindingsView
                      items={filteredFindings}
                      totalFindingsCount={findings.length}
                      sortField={sortField}
                      sortDirection={sortDirection}
                      onSortChange={handleSortChange}
                      onUpdateKeterangan={handleUpdateKeterangan}
                      onUpdateRtl={handleUpdateRtl}
                      checkedTransfers={checkedTransfers}
                      onToggleTransfer={handleToggleTransfer}
                      checkedDobelAngsuran={checkedDobelAngsuran}
                      onToggleDobelAngsuran={handleToggleDobelAngsuran}
                      onDeleteManualResolution={requestDeleteManualResolutionById}
                    />
                  </>
                ) : activeTab === 'sukarela' ? (
                  <div className="space-y-2 sm:space-y-2.5">
                    {/* Sub-Mode Switcher inside Sampling Tabungan: Sukarela & Hari Raya */}
                    <div
                      role="tablist"
                      aria-label="Sub-Mode Sampling Tabungan"
                      className="bg-white border border-slate-200 rounded-xl p-0.5 sm:p-1 grid grid-cols-2 sm:inline-flex items-center gap-1 w-full sm:w-auto"
                    >
                      <button
                        type="button"
                        role="tab"
                        aria-selected={savingsSubTab === 'sukarela'}
                        onClick={() => setSavingsSubTab('sukarela')}
                        className={`min-w-0 min-h-[30px] sm:min-h-[32px] px-2.5 sm:px-3 py-1 rounded-lg text-[11px] sm:text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap ${
                          savingsSubTab === 'sukarela'
                            ? 'bg-teal-600 text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                        }`}
                      >
                        <span className="truncate">Sukarela</span>
                        <span
                          className={`px-1.5 py-0.5 rounded text-[10px] sm:text-[11px] tabular-nums font-bold leading-none shrink-0 ${
                            savingsSubTab === 'sukarela'
                              ? 'bg-teal-700 text-white'
                              : sukarelaFindings.length > 0
                                ? 'bg-red-50 text-red-700 border border-red-200'
                                : 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          {sukarelaFindings.length}
                        </span>
                      </button>

                      <button
                        type="button"
                        role="tab"
                        aria-selected={savingsSubTab === 'hari_raya'}
                        onClick={() => setSavingsSubTab('hari_raya')}
                        className={`min-w-0 min-h-[30px] sm:min-h-[32px] px-2.5 sm:px-3 py-1 rounded-lg text-[11px] sm:text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap ${
                          savingsSubTab === 'hari_raya'
                            ? 'bg-teal-600 text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                        }`}
                      >
                        <span className="truncate">Hari Raya</span>
                        <span
                          className={`px-1.5 py-0.5 rounded text-[10px] sm:text-[11px] tabular-nums font-bold leading-none shrink-0 ${
                            savingsSubTab === 'hari_raya'
                              ? 'bg-teal-700 text-white'
                              : hariRayaFindings.length > 0
                                ? 'bg-amber-50 text-amber-800 border border-amber-200'
                                : 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          {hariRayaFindings.length}
                        </span>
                      </button>
                    </div>

                    {savingsSubTab === 'sukarela' ? (
                      <SukarelaFindingsView
                        allItems={sukarelaFindings}
                        savingsRows={pendapatanSavings}
                        detilRows={detilRows}
                        onUpdateKeterangan={handleUpdateSukarelaKeterangan}
                      />
                    ) : (
                      <HariRayaFindingsView
                        allItems={hariRayaFindings}
                        savingsRows={pendapatanSavings}
                        onUpdateKeterangan={handleUpdateHariRayaKeterangan}
                      />
                    )}
                  </div>
                ) : (
                  <CenterNolPendapatanView
                    allItems={centerNolItems}
                    transactionDateLabel={transactionDateInfo.label}
                  />
                )}
              </>
            )}
          </>
        )}

        {/* Case when uploaded files were all ignored */}
        {hasAnalyzed &&
          !progress.isProcessing &&
          uploadedFiles.length === 0 &&
          manualResolutions.length === 0 && (
            <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
              <h2 className="text-base font-semibold text-slate-900">
                Tidak Ada Laporan yang Terbaca
              </h2>
              <p className="text-sm text-slate-500 mt-1 max-w-lg mx-auto">
                Pastikan file di Folder Pendapatan berisi Review Pendapatan Center, Folder Detail berisi Detil Transaksi Center, dan Data Transfer memiliki kolom Nama Anggota / ID / Center.
              </p>
            </div>
          )}
      </div>

      {/* Manual PAR Resolution Modal */}
      <ManualResolutionModal
        open={isManualModalOpen}
        isConfirmOpen={pendingConfirm !== null}
        staffSuggestions={staffSuggestions}
        existingItems={manualResolutions}
        onSave={handleSaveManualResolution}
        onRequestDelete={requestDeleteManualResolutionItem}
        onClose={() => setIsManualModalOpen(false)}
      />

      {/* Confirmation Modal for Delete / Reset Actions */}
      <ConfirmDialog
        open={pendingConfirm !== null}
        title={
          pendingConfirm?.type === 'delete_file'
            ? 'Hapus File Ini?'
            : pendingConfirm?.type === 'delete_manual_resolution'
              ? 'Hapus Penyelesaian Manual?'
              : pendingConfirm?.type === 'clear_kind'
                ? 'Hapus Isi Kartu Upload?'
                : 'Reset Semua Data?'
        }
        targetLabel={
          pendingConfirm?.type === 'delete_file'
            ? pendingConfirm.fileName
            : pendingConfirm?.type === 'delete_manual_resolution'
              ? pendingConfirm.namaAnggota
              : pendingConfirm?.type === 'clear_kind'
                ? pendingConfirm.kind === 'pendapatan'
                  ? `1. Folder Pendapatan (${fileCounts.pendapatan} file)`
                  : pendingConfirm.kind === 'detil_transaksi'
                    ? `2. Folder Detail (${fileCounts.detil} file)`
                    : `3. Data Transfer (${fileCounts.transfer} file)`
                : undefined
        }
        description={
          pendingConfirm?.type === 'delete_file'
            ? 'File ini beserta data temuan, centang Transfer & Dobel Angsuran, Keterangan Manual, dan RTL yang terkait dengannya akan dihapus dari sesi ini.'
            : pendingConfirm?.type === 'delete_manual_resolution'
              ? 'Item penyelesaian manual ini akan dihapus dari daftar Turun PAR, Total Penurunan PAR, dan rekap teks.'
              : pendingConfirm?.type === 'clear_kind'
                ? pendingConfirm.kind === 'pendapatan'
                  ? 'Seluruh file pada 1. Folder Pendapatan beserta daftar temuan, centang Transfer & Dobel Angsuran, Keterangan Manual, dan RTL akan dibersihkan. Data pada Folder Detail, Data Transfer, dan Penyelesaian Manual tetap dipertahankan.'
                  : pendingConfirm.kind === 'detil_transaksi'
                    ? 'Seluruh file pada 2. Folder Detail akan dihapus, dan status verifikasi detail serta deteksi Turun PAR (Top Up Khusus) akan diperbarui ulang. Data Pendapatan dan Data Transfer tetap dipertahankan.'
                    : 'Seluruh file pada 3. Data Transfer akan dihapus, dan penyaringan otomatis anggota transfer akan dibersihkan. Data Pendapatan dan Folder Detail tetap dipertahankan.'
                : 'Reset keseluruhan data dan pembagian ke staf.'
        }
        confirmLabel={
          pendingConfirm?.type === 'reset_all' ? 'Reset Semua' : 'Ya, Hapus'
        }
        cancelLabel="Batal"
        isBusy={pendingConfirm?.type === 'reset_all' && isResettingAll}
        busyLabel="Mereset & Mencabut..."
        onConfirm={() => void handleConfirmAction()}
        onCancel={handleCancelConfirm}
      />
    </div>
  );
}
