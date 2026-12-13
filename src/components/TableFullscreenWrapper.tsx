import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
  type RefObject,
} from 'react';
import { createPortal } from 'react-dom';
import {
  ChevronLeft,
  ChevronRight,
  Maximize2,
  RotateCw,
  Settings2,
  X,
} from 'lucide-react';
import type {
  TableBuiltinColumnDef,
  TableCustomizationEntry,
} from '../types/branch';
import {
  useTableCustomization,
  type TableCustomizationBranchOverrides,
} from '../contexts/TableCustomizationContext';
import { DynamicExcelRangeTable } from './DynamicExcelRangeTable';
import { TableCustomizeModal } from './TableCustomizeModal';

interface LockableScreenOrientation {
  lock?: (orientation: string) => Promise<void>;
  unlock?: () => void;
}

export interface FullscreenPortalContextValue {
  isFullscreen: boolean;
  isCssLandscape: boolean;
}

const FullscreenPortalContext = createContext<FullscreenPortalContextValue>({
  isFullscreen: false,
  isCssLandscape: false,
});

export function useFullscreenPortalContext(): FullscreenPortalContextValue {
  return useContext(FullscreenPortalContext);
}

function getIsPortraitViewport(): boolean {
  if (typeof window === 'undefined') return false;
  return window.innerHeight > window.innerWidth;
}

function getIsLikelyMobileViewport(): boolean {
  if (typeof window === 'undefined') return false;
  return Math.min(window.innerWidth, window.innerHeight) <= 900;
}

export function useLandscapeFullscreen(isOpen: boolean, onClose: () => void) {
  const [isPortrait, setIsPortrait] = useState<boolean>(getIsPortraitViewport);
  const [isCssLandscape, setIsCssLandscape] = useState<boolean>(false);
  const onCloseRef = useRef(onClose);
  onCloseRef.current = onClose;

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const handleResize = () => {
      const portrait = getIsPortraitViewport();
      setIsPortrait(portrait);
      // If user physically rotates device to landscape, disable CSS 90deg fallback automatically
      if (!portrait) {
        setIsCssLandscape(false);
      }
    };
    window.addEventListener('resize', handleResize);
    window.addEventListener('orientationchange', handleResize);
    return () => {
      window.removeEventListener('resize', handleResize);
      window.removeEventListener('orientationchange', handleResize);
    };
  }, []);

  const exitNativeFullscreenAndOrientation = useCallback(() => {
    try {
      const orient = window.screen?.orientation as
        | LockableScreenOrientation
        | undefined;
      if (orient && typeof orient.unlock === 'function') {
        orient.unlock();
      }
    } catch {
      // Ignore browsers that restrict orientation unlock
    }
    try {
      if (
        typeof document !== 'undefined' &&
        document.fullscreenElement &&
        typeof document.exitFullscreen === 'function'
      ) {
        void document.exitFullscreen().catch(() => {});
      }
    } catch {
      // Ignore exitFullscreen errors
    }
  }, []);

  useEffect(() => {
    if (!isOpen) {
      setIsCssLandscape(false);
      exitNativeFullscreenAndOrientation();
      return;
    }

    const prevOverflow =
      typeof document !== 'undefined' ? document.body.style.overflow : '';
    if (typeof document !== 'undefined') {
      document.body.style.overflow = 'hidden';
    }

    let cancelled = false;

    const activateLandscape = async () => {
      let lockedNatively = false;
      try {
        if (
          typeof document !== 'undefined' &&
          !document.fullscreenElement &&
          typeof document.documentElement?.requestFullscreen === 'function'
        ) {
          await document.documentElement.requestFullscreen();
        }
      } catch {
        // Ignore if browser or iframe blocks requestFullscreen
      }

      try {
        const orient = window.screen?.orientation as
          | LockableScreenOrientation
          | undefined;
        if (orient && typeof orient.lock === 'function') {
          await orient.lock('landscape');
          lockedNatively = true;
        }
      } catch {
        // iOS Safari & many mobile browsers block screen.orientation.lock
      }

      if (cancelled) return;

      // Automatic CSS Landscape fallback for portrait phones when native lock is unavailable
      if (
        !lockedNatively &&
        getIsPortraitViewport() &&
        getIsLikelyMobileViewport()
      ) {
        setIsCssLandscape(true);
      }
    };

    void activateLandscape();

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (
          typeof document !== 'undefined' &&
          document.querySelector('[data-topmost-modal="true"]')
        ) {
          return;
        }
        onCloseRef.current();
      }
    };
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      cancelled = true;
      window.removeEventListener('keydown', handleKeyDown);
      if (typeof document !== 'undefined') {
        document.body.style.overflow = prevOverflow;
      }
      setIsCssLandscape(false);
      exitNativeFullscreenAndOrientation();
    };
  }, [isOpen, exitNativeFullscreenAndOrientation]);

  const toggleCssLandscape = useCallback(() => {
    setIsCssLandscape((prev) => !prev);
  }, []);

  return {
    isPortrait,
    isCssLandscape,
    toggleCssLandscape,
    exitNativeFullscreenAndOrientation,
  };
}

interface FullscreenTablePortalProps {
  open: boolean;
  title: string;
  subtitle?: string;
  onClose: () => void;
  headerExtra?: ReactNode;
  scrollRef?: RefObject<HTMLDivElement | null>;
  children: ReactNode;
}

export function FullscreenTablePortal({
  open,
  title,
  subtitle = 'Mode layar penuh · Kolom pertama & judul terkunci',
  onClose,
  headerExtra,
  scrollRef,
  children,
}: FullscreenTablePortalProps) {
  const internalScrollRef = useRef<HTMLDivElement | null>(null);
  const activeScrollRef = scrollRef ?? internalScrollRef;

  const {
    isPortrait,
    isCssLandscape,
    toggleCssLandscape,
    exitNativeFullscreenAndOrientation,
  } = useLandscapeFullscreen(open, onClose);

  const handleCloseClick = () => {
    exitNativeFullscreenAndOrientation();
    onClose();
  };

  const portalContextValue = useMemo<FullscreenPortalContextValue>(
    () => ({ isFullscreen: true, isCssLandscape }),
    [isCssLandscape]
  );

  if (!open || typeof document === 'undefined') return null;

  const modalInner = (
    <FullscreenPortalContext.Provider value={portalContextValue}>
      <div className="bg-[#08383d] text-white px-2.5 sm:px-6 py-2 sm:py-3 flex items-center justify-between border-b border-cyan-800 shrink-0 gap-2">
        <div className="min-w-0 flex-1">
          <h3 className="text-xs sm:text-base font-extrabold leading-tight truncate">
            {title}
          </h3>
          <p className="text-[10.5px] sm:text-xs text-cyan-200 truncate">
            {subtitle}
          </p>
        </div>

        <div className="flex items-center gap-1 sm:gap-2 shrink-0">
          {headerExtra}

          <div className="hidden sm:inline-flex items-center rounded-lg bg-[#0f5c63] border border-cyan-700 overflow-hidden">
            <button
              type="button"
              onClick={() =>
                activeScrollRef.current?.scrollBy({
                  left: -260,
                  behavior: 'smooth',
                })
              }
              className="px-2 py-1.5 text-white hover:bg-[#17737b] cursor-pointer"
              aria-label="Geser kiri"
              title="Geser kiri"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() =>
                activeScrollRef.current?.scrollBy({
                  left: 260,
                  behavior: 'smooth',
                })
              }
              className="px-2 py-1.5 text-white hover:bg-[#17737b] border-l border-cyan-700 cursor-pointer"
              aria-label="Geser kanan"
              title="Geser kanan"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          {(isPortrait || isCssLandscape) && (
            <button
              type="button"
              onClick={toggleCssLandscape}
              className={`inline-flex items-center gap-1 sm:gap-1.5 px-2 sm:px-3 py-1.5 rounded-xl text-[11px] sm:text-xs font-bold border transition-colors cursor-pointer whitespace-nowrap ${
                isCssLandscape
                  ? 'bg-teal-500/25 border-teal-300/60 text-teal-100 hover:bg-teal-500/35'
                  : 'bg-[#0f5c63] border-cyan-600 text-white hover:bg-[#157078]'
              }`}
              title={
                isCssLandscape
                  ? 'Kembalikan ke tampilan potret'
                  : 'Putar ke mode Landscape otomatis'
              }
            >
              <RotateCw className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden sm:inline">
                {isCssLandscape ? 'Normal' : 'Putar Landscape'}
              </span>
              <span className="sm:hidden">
                {isCssLandscape ? 'Normal' : 'Putar'}
              </span>
            </button>
          )}

          <button
            type="button"
            onClick={handleCloseClick}
            className="inline-flex items-center gap-1 sm:gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-[11px] sm:text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
          >
            <X className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" />
            <span>Tutup</span>
          </button>
        </div>
      </div>

      <div
        ref={activeScrollRef}
        className="table-scroll-x flex-1 bg-white overflow-auto"
      >
        {children}
      </div>
    </FullscreenPortalContext.Provider>
  );

  if (isCssLandscape) {
    return createPortal(
      <div className="fixed inset-0 z-50 bg-slate-950 overflow-hidden">
        <div className="landscape-rotate-shell bg-white flex flex-col">
          {modalInner}
        </div>
      </div>,
      document.body
    );
  }

  return createPortal(
    <div className="fixed inset-0 z-50 bg-white flex flex-col">
      {modalInner}
    </div>,
    document.body
  );
}

interface TableFullscreenWrapperProps {
  title: string;
  subtitle?: string;
  scrollRef?: RefObject<HTMLDivElement | null>;
  maxHeightClass?: string;
  containerClassName?: string;
  borderClassName?: string;
  headerExtra?: ReactNode;
  toolbarLeftExtra?: ReactNode;
  toolbarExtra?: ReactNode;
  /** Unique table identifier for Branch Manager "Atur Tabel" customization */
  tableId?: string;
  defaultSheet?: string;
  defaultStartCol?: string;
  defaultEndCol?: string;
  defaultHeaderRow?: number;
  defaultDataStartRow?: number;
  rangeNative?: boolean;
  builtinColumns?: TableBuiltinColumnDef[];
  getSaveTableCustomizationExtraConfig?: (
    entry: TableCustomizationEntry
  ) => TableCustomizationBranchOverrides | undefined;
  getResetTableCustomizationExtraConfig?: () =>
    | TableCustomizationBranchOverrides
    | undefined;
  onSaveTableCustomizationExtra?: (entry: TableCustomizationEntry) => void;
  onResetTableCustomizationExtra?: () => void;
  children: ReactNode;
}

export function TableFullscreenWrapper({
  title,
  subtitle,
  scrollRef,
  maxHeightClass = 'max-h-[500px]',
  containerClassName = '',
  borderClassName = 'border-slate-200',
  headerExtra,
  toolbarLeftExtra,
  toolbarExtra,
  tableId,
  defaultSheet = 'BULANAN',
  defaultStartCol = 'A',
  defaultEndCol = 'J',
  defaultHeaderRow = 1,
  defaultDataStartRow = 2,
  rangeNative = false,
  builtinColumns,
  getSaveTableCustomizationExtraConfig,
  getResetTableCustomizationExtraConfig,
  onSaveTableCustomizationExtra,
  onResetTableCustomizationExtra,
  children,
}: TableFullscreenWrapperProps) {
  const [isOpen, setIsOpen] = useState(false);
  const [isCustomizeOpen, setIsCustomizeOpen] = useState(false);
  const { canCustomizeTables, tableCustomizations } = useTableCustomization();

  const activeCustomEntry = tableId ? tableCustomizations[tableId] : undefined;
  const isCustomRangeOverride = Boolean(
    !rangeNative && activeCustomEntry?.useRangeMode
  );
  const hasAnyCustomization = Boolean(activeCustomEntry);

  const effectiveTableNode =
    isCustomRangeOverride && activeCustomEntry ? (
      <DynamicExcelRangeTable config={activeCustomEntry} />
    ) : (
      children
    );

  const effectiveSubtitle =
    isCustomRangeOverride && activeCustomEntry
      ? `Sheet ${activeCustomEntry.sheet} (${activeCustomEntry.startCol}–${activeCustomEntry.endCol}) · Kolom pertama & judul terkunci`
      : subtitle;

  return (
    <>
      <div
        className={`rounded-xl border ${borderClassName} overflow-hidden bg-white ${containerClassName}`}
      >
        <div className="flex items-center justify-between gap-2 px-2.5 sm:px-3 py-1.5 bg-slate-50/90 border-b border-slate-200/80">
          <div
            className={`flex items-center gap-2 min-w-0 ${
              !toolbarLeftExtra && toolbarExtra ? 'hidden lg:flex' : ''
            }`}
          >
            {toolbarLeftExtra}
            <span
              className={`text-[10px] sm:text-[11px] font-semibold text-slate-500 truncate min-w-0 ${
                toolbarLeftExtra
                  ? 'hidden md:inline'
                  : toolbarExtra
                  ? 'hidden lg:inline'
                  : ''
              }`}
            >
              {isCustomRangeOverride && activeCustomEntry
                ? `Rentang ${activeCustomEntry.sheet} (${activeCustomEntry.startCol}–${activeCustomEntry.endCol}) · Kolom pertama & judul terkunci`
                : 'Geser ke samping · Kolom pertama & judul terkunci'}
            </span>
          </div>
          <div className="flex items-center gap-1.5 shrink-0 ml-auto min-w-0 max-w-full overflow-x-auto">
            {toolbarExtra}
            {canCustomizeTables && tableId && (
              <button
                type="button"
                onClick={() => setIsCustomizeOpen(true)}
                className={`inline-flex items-center gap-1.5 px-2 sm:px-2.5 py-1 rounded-lg border text-[11px] font-bold shadow-2xs transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                  hasAnyCustomization
                    ? 'bg-teal-50 hover:bg-teal-100 text-[#0f5c63] border-teal-300'
                    : 'bg-white hover:bg-teal-50 text-slate-700 hover:text-[#0f5c63] border-slate-200 hover:border-teal-300'
                }`}
                title={`Atur Tabel "${title}" (Khusus Manajer Cabang)`}
                aria-label={`Atur tabel ${title}`}
              >
                <Settings2 className="w-3.5 h-3.5 shrink-0" />
                <span className="hidden sm:inline">Atur Tabel</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setIsOpen(true)}
              className="inline-flex items-center gap-1.5 px-2 sm:px-2.5 py-1 rounded-lg bg-white hover:bg-teal-50 text-[#0f5c63] border border-slate-200 hover:border-teal-300 text-[11px] font-bold shadow-2xs transition-colors cursor-pointer whitespace-nowrap shrink-0"
              title={`Buka "${title}" dalam Layar Penuh (Landscape)`}
              aria-label={`Layar penuh ${title}`}
            >
              <Maximize2 className="w-3.5 h-3.5 shrink-0" />
              <span>Layar Penuh</span>
            </button>
          </div>
        </div>

        <div
          ref={scrollRef}
          className={`table-scroll-x w-full overflow-x-auto overflow-y-auto ${maxHeightClass}`}
        >
          {!isOpen ? (
            effectiveTableNode
          ) : (
            <div className="py-10 text-center text-xs text-slate-400">
              Tabel sedang dibuka dalam mode Layar Penuh...
            </div>
          )}
        </div>
      </div>

      <FullscreenTablePortal
        open={isOpen}
        title={title}
        subtitle={effectiveSubtitle}
        onClose={() => setIsOpen(false)}
        headerExtra={
          <>
            {headerExtra}
            {canCustomizeTables && tableId && (
              <button
                type="button"
                onClick={() => setIsCustomizeOpen(true)}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#0f5c63] hover:bg-[#157078] border border-cyan-600 text-white text-[11px] sm:text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
                title={`Atur Tabel "${title}"`}
              >
                <Settings2 className="w-3.5 h-3.5 shrink-0" />
                <span className="hidden sm:inline">Atur Tabel</span>
              </button>
            )}
          </>
        }
      >
        {effectiveTableNode}
      </FullscreenTablePortal>

      {canCustomizeTables && tableId && (
        <TableCustomizeModal
          open={isCustomizeOpen}
          onClose={() => setIsCustomizeOpen(false)}
          tableId={tableId}
          tableTitle={title}
          defaultSheet={defaultSheet}
          defaultStartCol={defaultStartCol}
          defaultEndCol={defaultEndCol}
          defaultHeaderRow={defaultHeaderRow}
          defaultDataStartRow={defaultDataStartRow}
          rangeNative={rangeNative}
          builtinColumns={builtinColumns}
          getSaveExtraConfig={getSaveTableCustomizationExtraConfig}
          getResetExtraConfig={getResetTableCustomizationExtraConfig}
          onSaveExtra={onSaveTableCustomizationExtra}
          onResetExtra={onResetTableCustomizationExtra}
        />
      )}
    </>
  );
}
