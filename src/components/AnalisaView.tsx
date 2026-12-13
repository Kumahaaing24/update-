import { useEffect, useMemo, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronUp,
  ClipboardCheck,
  Copy,
  Lock,
  RotateCcw,
  X,
} from 'lucide-react';
import type {
  AdmChecklistMap,
  CustomObrolanScriptsMap,
  ExcelSheetsMap,
  ManagerAssignedTarget,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  ParThresholdsConfig,
  RekapSheetConfig,
  StaffTargetReport,
  UserProfile,
  ViewId,
} from '../types/branch';
import {
  computeBranchAnalysis,
  getActionPlanScripts,
} from '../utils/branchAnalyticsEngine';
import { createGlobalStaffSessionFilter } from '../utils/excelParser';
import { BranchHealthCockpit } from './BranchHealthCockpit';
import { ParRiskFocusSection } from './ParRiskFocusSection';
import { ParRootCauseSection } from './ParRootCauseSection';
import { TeamRadarSection } from './TeamRadarSection';
import { WeeklyParTrafficChart } from './WeeklyParTrafficChart';

interface AnalisaViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  admChecklist: AdmChecklistMap;
  bulananConfig?: Partial<RekapSheetConfig> | null;
  parColumns?: Partial<ParColumnsConfig> | null;
  monitoringColumns?: Partial<MonitoringColumnsConfig> | null;
  parThresholds?: Partial<ParThresholdsConfig> | null;
  staffTargets: StaffTargetReport[];
  managerAssignedTargets?: ManagerAssignedTarget[];
  customObrolanScripts?: CustomObrolanScriptsMap;
  onSaveCustomObrolanScripts?: (
    next: CustomObrolanScriptsMap
  ) => Promise<{ ok: boolean }>;
  isReadOnlyGuest?: boolean;
  onNavigate?: (view: ViewId) => void;
  onShowToast?: (
    title: string,
    message: string,
    type?: 'success' | 'warning' | 'error' | 'info'
  ) => void;
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fallback below
  }

  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
}

const EMPTY_MANAGER_ASSIGNED_TARGETS: ManagerAssignedTarget[] = [];
const EMPTY_CUSTOM_OBROLAN_SCRIPTS: CustomObrolanScriptsMap = {};

export function AnalisaView({
  sheets,
  profile,
  admChecklist,
  bulananConfig,
  parColumns,
  monitoringColumns,
  parThresholds,
  staffTargets,
  managerAssignedTargets = EMPTY_MANAGER_ASSIGNED_TARGETS,
  customObrolanScripts = EMPTY_CUSTOM_OBROLAN_SCRIPTS,
  onSaveCustomObrolanScripts,
  isReadOnlyGuest = false,
  onNavigate,
  onShowToast,
}: AnalisaViewProps) {
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const isLockedFieldStaff = sessionFilter.isStaffRestricted;
  const lockedStaffName =
    sessionFilter.displayName || profile.assignedStaff || profile.name || '';
  const effectiveReadOnly = isReadOnlyGuest || sessionFilter.isReadOnlyGuest;

  const [selectedStaff, setSelectedStaff] = useState<string>(
    isLockedFieldStaff ? lockedStaffName : 'ALL'
  );
  const [copiedBriefing, setCopiedBriefing] = useState(false);
  const [openScriptCards, setOpenScriptCards] = useState<
    Record<string, boolean>
  >({});
  const [copiedScriptKey, setCopiedScriptKey] = useState<string | null>(null);
  const [editingScriptKey, setEditingScriptKey] = useState<string | null>(null);
  const [draftScriptLabel, setDraftScriptLabel] = useState<string>('');
  const [draftScriptText, setDraftScriptText] = useState<string>('');
  const [scriptEditError, setScriptEditError] = useState<string | null>(null);
  const [isSavingScript, setIsSavingScript] = useState<boolean>(false);

  // Synchronize scope immediately if user role / profile switches
  useEffect(() => {
    if (isLockedFieldStaff) {
      setSelectedStaff(lockedStaffName);
    } else {
      setSelectedStaff((prev) => (prev ? prev : 'ALL'));
    }
    setOpenScriptCards({});
    setEditingScriptKey(null);
    setScriptEditError(null);
  }, [isLockedFieldStaff, lockedStaffName]);

  const effectiveSelectedStaff = isLockedFieldStaff
    ? lockedStaffName
    : selectedStaff;

  const report = useMemo(
    () =>
      computeBranchAnalysis({
        sheets,
        bulananConfig,
        parColumns,
        monitoringColumns,
        parThresholds,
        admChecklist,
        staffTargets,
        managerAssignedTargets,
        selectedStaff: effectiveSelectedStaff,
        lockedStaffNik: isLockedFieldStaff ? profile.nik : null,
        branchDisplayName: profile.idTitle || 'Cabang mY Branch',
      }),
    [
      sheets,
      bulananConfig,
      parColumns,
      monitoringColumns,
      parThresholds,
      admChecklist,
      staffTargets,
      managerAssignedTargets,
      effectiveSelectedStaff,
      isLockedFieldStaff,
      profile.nik,
      profile.idTitle,
    ]
  );

  // Reset dropdown back to ALL if previously selected staff is no longer in uploaded workbook
  useEffect(() => {
    if (
      !isLockedFieldStaff &&
      selectedStaff !== 'ALL' &&
      report.availableStaffOptions.length > 0 &&
      !report.availableStaffOptions.includes(selectedStaff)
    ) {
      setSelectedStaff('ALL');
    }
  }, [isLockedFieldStaff, selectedStaff, report.availableStaffOptions]);

  const handleCopyBriefing = async () => {
    const ok = await copyTextToClipboard(report.whatsappBriefing);
    if (ok) {
      setCopiedBriefing(true);
      onShowToast?.(
        'Berhasil Disalin',
        'Teks briefing berhasil disalin!',
        'success'
      );
      window.setTimeout(() => setCopiedBriefing(false), 2400);
    } else {
      onShowToast?.(
        'Gagal Menyalin',
        'Perangkat tidak mengizinkan akses clipboard otomatis.',
        'warning'
      );
    }
  };

  const toggleScriptCard = (cardId: string) => {
    setOpenScriptCards((prev) => ({
      ...prev,
      [cardId]: !prev[cardId],
    }));
  };

  const handleCopyScript = async (scriptKey: string, text: string) => {
    const ok = await copyTextToClipboard(text);
    if (ok) {
      setCopiedScriptKey(scriptKey);
      onShowToast?.(
        'Obrolan Tersalin',
        'Contoh obrolan siap dikirim ke WhatsApp.',
        'success'
      );
      window.setTimeout(() => {
        setCopiedScriptKey((current) =>
          current === scriptKey ? null : current
        );
      }, 2200);
    } else {
      onShowToast?.(
        'Gagal Menyalin',
        'Perangkat tidak mengizinkan akses clipboard otomatis.',
        'warning'
      );
    }
  };

  const handleStartEditScript = (
    scriptKey: string,
    currentLabel: string,
    currentText: string
  ) => {
    setEditingScriptKey(scriptKey);
    setDraftScriptLabel(currentLabel);
    setDraftScriptText(currentText);
    setScriptEditError(null);
  };

  const handleCancelEditScript = () => {
    setEditingScriptKey(null);
    setDraftScriptLabel('');
    setDraftScriptText('');
    setScriptEditError(null);
  };

  const handleSaveEditedScript = async (scriptId: string) => {
    const cleanLabel = draftScriptLabel.trim();
    const cleanText = draftScriptText.trim();
    if (!cleanLabel) {
      setScriptEditError('Judul gaya obrolan tidak boleh kosong.');
      return;
    }
    if (!cleanText) {
      setScriptEditError('Isi kalimat obrolan tidak boleh kosong.');
      return;
    }
    setScriptEditError(null);
    setIsSavingScript(true);
    try {
      const nextMap: CustomObrolanScriptsMap = {
        ...customObrolanScripts,
        [scriptId]: {
          label: cleanLabel.slice(0, 120),
          text: cleanText.slice(0, 1500),
          updatedBy: (profile.name || '').trim().slice(0, 120),
          updatedAt: new Date().toISOString(),
        },
      };
      if (onSaveCustomObrolanScripts) {
        await onSaveCustomObrolanScripts(nextMap);
      }
      setEditingScriptKey(null);
      setDraftScriptLabel('');
      setDraftScriptText('');
    } finally {
      setIsSavingScript(false);
    }
  };

  const handleResetScriptToDefault = async (
    scriptId: string,
    defaultLabel: string,
    defaultText: string
  ) => {
    setScriptEditError(null);
    if (!customObrolanScripts[scriptId]) {
      setDraftScriptLabel(defaultLabel);
      setDraftScriptText(defaultText);
      onShowToast?.(
        'Teks Bawaan',
        'Teks obrolan dikembalikan ke versi bawaan.',
        'info'
      );
      return;
    }
    setIsSavingScript(true);
    try {
      const nextMap: CustomObrolanScriptsMap = { ...customObrolanScripts };
      delete nextMap[scriptId];
      if (onSaveCustomObrolanScripts) {
        await onSaveCustomObrolanScripts(nextMap);
      }
      setEditingScriptKey(null);
      setDraftScriptLabel('');
      setDraftScriptText('');
    } finally {
      setIsSavingScript(false);
    }
  };

  const handleJumpToSection = (
    sectionId: 'analisa-peta-par' | 'analisa-langkah-nyata'
  ) => {
    const el = document.getElementById(sectionId);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  };

  return (
    <section className="animate-view space-y-6">
      {/* Header & Role-Synchronized Scope Selector */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold tracking-tight text-slate-900 font-display">
            Analisa Cabang & Pantauan Target
          </h1>
        </div>

        <div className="flex items-center gap-2.5 shrink-0">
          {isLockedFieldStaff ? (
            <div className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl bg-teal-50 border border-teal-200 text-[#0f5c63] text-xs font-bold">
              <Lock className="w-3.5 h-3.5 shrink-0" />
              <span>Analisa Pribadi: {lockedStaffName || profile.name}</span>
            </div>
          ) : (
            <div className="flex items-center gap-2 w-full sm:w-auto">
              <label
                htmlFor="analisa-staff-select"
                className="text-xs font-bold text-slate-600 whitespace-nowrap"
              >
                Pilih Staf:
              </label>
              <select
                id="analisa-staff-select"
                value={effectiveSelectedStaff}
                onChange={(e) => setSelectedStaff(e.target.value)}
                className="flex-1 sm:w-56 px-3.5 py-2 rounded-xl bg-white border border-slate-300 text-xs sm:text-sm font-semibold text-slate-800 shadow-xs focus:outline-none focus:ring-2 focus:ring-[#0f5c63] cursor-pointer"
              >
                <option value="ALL">Semua Cabang (Akumulasi)</option>
                {report.availableStaffOptions.map((staff) => (
                  <option key={staff} value={staff}>
                    {staff}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>
      </div>

      {/* Health Cockpit: Cek Kondisi Cabang, 4 KPI Mini Grafik & Target vs Hasil Nyata */}
      <BranchHealthCockpit
        report={report}
        effectiveReadOnly={effectiveReadOnly}
        isLockedFieldStaff={isLockedFieldStaff}
        onNavigate={onNavigate}
        onJumpToSection={handleJumpToSection}
      />

      {/* Peta PAR & Fokus Tagihan */}
      <div id="analisa-peta-par" className="scroll-mt-20">
        <ParRiskFocusSection
          ctapRisk={report.ctapRisk}
          scopeLabel={report.scopeLabel}
        />
      </div>

      {/* Naik-Turun PAR Mingguan & Kenapa PAR Naik? */}
      <div className="space-y-4">
        <WeeklyParTrafficChart
          traffic={report.weeklyParTraffic}
          title="Naik-Turun PAR Mingguan"
          compact
        />

        {/* Kenapa PAR Naik? (Grafik Donat Interaktif + Bar Gradien) */}
        <ParRootCauseSection
          rootCause={report.parRootCause}
          scopeKey={effectiveSelectedStaff}
        />
      </div>

      {/* Rapor & Pantauan Tim (Hanya Mode Cabang / Bukan Staf Lapang) */}
      {!isLockedFieldStaff && (
        <TeamRadarSection
          staffRadar={report.staffRadar}
          thresholds={report.health.thresholds}
          effectiveSelectedStaff={effectiveSelectedStaff}
          onSelectStaff={(staffName) => setSelectedStaff(staffName)}
          onResetToBranch={() => setSelectedStaff('ALL')}
        />
      )}

      {/* Langkah Nyata di Lapangan & Salin Briefing WA */}
      <div
        id="analisa-langkah-nyata"
        className="scroll-mt-20 bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4"
      >
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
              <ClipboardCheck className="w-5 h-5" />
            </div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
              Langkah Nyata di Lapangan
            </h2>
          </div>

          <button
            type="button"
            onClick={() => void handleCopyBriefing()}
            className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0c4a50] text-white text-xs sm:text-sm font-bold shadow-xs transition-colors cursor-pointer whitespace-nowrap self-start sm:self-auto"
          >
            {copiedBriefing ? (
              <>
                <Check className="w-4 h-4 text-emerald-300" />
                <span>Briefing WA Tersalin</span>
              </>
            ) : (
              <>
                <Copy className="w-4 h-4" />
                <span>Salin Briefing WA</span>
              </>
            )}
          </button>
        </div>

        <div className="space-y-3">
          {report.actionPlan.map((item, idx) => {
            const strategyStyleMap: Record<
              typeof item.strategyKey,
              {
                borderCls: string;
                numBgCls: string;
                badgeCls: string;
                cardBgCls: string;
                quoteBorderCls: string;
                toggleBtnCls: string;
              }
            > = {
              RECOVERY_CENTER: {
                borderCls: 'border-l-indigo-600',
                numBgCls: 'bg-indigo-600 text-white',
                badgeCls:
                  'bg-indigo-600 text-white border-indigo-700 shadow-2xs',
                cardBgCls: 'bg-indigo-50/35',
                quoteBorderCls: 'border-l-indigo-500',
                toggleBtnCls:
                  'border-indigo-200 bg-white/90 text-indigo-800 hover:bg-indigo-50',
              },
              TANGGUNG_RENTENG: {
                borderCls: 'border-l-teal-600',
                numBgCls: 'bg-[#0f5c63] text-white',
                badgeCls: 'bg-[#0f5c63] text-white border-[#0b474d] shadow-2xs',
                cardBgCls: 'bg-teal-50/35',
                quoteBorderCls: 'border-l-[#0f5c63]',
                toggleBtnCls:
                  'border-teal-200 bg-white/90 text-[#0f5c63] hover:bg-teal-50',
              },
              TPK: {
                borderCls: 'border-l-rose-600',
                numBgCls: 'bg-rose-600 text-white',
                badgeCls: 'bg-rose-600 text-white border-rose-700 shadow-2xs',
                cardBgCls: 'bg-rose-50/35',
                quoteBorderCls: 'border-l-rose-500',
                toggleBtnCls:
                  'border-rose-200 bg-white/90 text-rose-800 hover:bg-rose-50',
              },
              KUNJUNGAN_NEGOSIASI: {
                borderCls: 'border-l-amber-600',
                numBgCls: 'bg-amber-600 text-white',
                badgeCls: 'bg-amber-600 text-white border-amber-700 shadow-2xs',
                cardBgCls: 'bg-amber-50/35',
                quoteBorderCls: 'border-l-amber-500',
                toggleBtnCls:
                  'border-amber-200 bg-white/90 text-amber-800 hover:bg-amber-50',
              },
              MONITORING_ADM: {
                borderCls: 'border-l-sky-600',
                numBgCls: 'bg-sky-600 text-white',
                badgeCls: 'bg-sky-600 text-white border-sky-700 shadow-2xs',
                cardBgCls: 'bg-sky-50/35',
                quoteBorderCls: 'border-l-sky-500',
                toggleBtnCls:
                  'border-sky-200 bg-white/90 text-sky-800 hover:bg-sky-50',
              },
              SUPERVISI_CABANG: {
                borderCls: 'border-l-purple-600',
                numBgCls: 'bg-purple-600 text-white',
                badgeCls:
                  'bg-purple-600 text-white border-purple-700 shadow-2xs',
                cardBgCls: 'bg-purple-50/35',
                quoteBorderCls: 'border-l-purple-500',
                toggleBtnCls:
                  'border-purple-200 bg-white/90 text-purple-800 hover:bg-purple-50',
              },
            };
            const sStyle =
              strategyStyleMap[item.strategyKey] ||
              strategyStyleMap.TANGGUNG_RENTENG;
            const isScriptsOpen = Boolean(openScriptCards[item.id]);
            const scripts = getActionPlanScripts(
              item.strategyKey,
              report.staffRadar.topPointStaff?.nama
            );

            return (
              <div
                key={item.id}
                className={`rounded-xl border border-slate-200 border-l-4 ${sStyle.borderCls} ${sStyle.cardBgCls} p-3.5 sm:p-4 flex items-start gap-3 sm:gap-3.5 shadow-2xs`}
              >
                <div
                  className={`w-7 h-7 sm:w-8 sm:h-8 rounded-xl ${sStyle.numBgCls} text-xs sm:text-sm font-extrabold flex items-center justify-center shrink-0 mt-0.5 shadow-2xs`}
                >
                  {idx + 1}
                </div>
                <div className="min-w-0 flex-1 space-y-1.5">
                  <div className="flex flex-wrap items-center gap-2">
                    <span
                      className={`inline-flex items-center px-2.5 py-0.5 rounded-md border text-[10px] sm:text-[11px] font-extrabold uppercase tracking-wider ${sStyle.badgeCls}`}
                    >
                      {item.category}
                    </span>
                  </div>
                  <h3 className="text-[13px] sm:text-[15px] font-extrabold text-slate-900 leading-snug">
                    {item.title}
                  </h3>
                  <p className="text-xs sm:text-[13px] text-slate-700 leading-relaxed">
                    {item.detail}
                  </p>

                  <div className="pt-1.5">
                    <button
                      type="button"
                      onClick={() => toggleScriptCard(item.id)}
                      aria-expanded={isScriptsOpen}
                      className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border text-[11px] sm:text-xs font-bold transition-colors cursor-pointer shadow-2xs ${sStyle.toggleBtnCls}`}
                    >
                      <span aria-hidden="true">💬</span>
                      <span>
                        {isScriptsOpen
                          ? 'Tutup Contoh Obrolan'
                          : 'Lihat Contoh Obrolan'}
                      </span>
                      {isScriptsOpen ? (
                        <ChevronUp className="w-3.5 h-3.5 shrink-0" />
                      ) : (
                        <ChevronDown className="w-3.5 h-3.5 shrink-0" />
                      )}
                    </button>

                    {isScriptsOpen && (
                      <div className="mt-2.5 space-y-2.5">
                        {scripts.map((script) => {
                          const scriptKey = `${item.id}:${script.id}`;
                          const override = customObrolanScripts[script.id];
                          const displayLabel =
                            override?.label?.trim() || script.label;
                          const displayText =
                            override?.text?.trim() || script.text;
                          const isCustomized = Boolean(
                            override &&
                              (displayLabel !== script.label ||
                                displayText !== script.text)
                          );
                          const isCopied = copiedScriptKey === scriptKey;
                          const isEditing = editingScriptKey === scriptKey;
                          const isSantai =
                            script.tone === 'Santai / Persuasif';

                          return (
                            <div
                              key={scriptKey}
                              className={`rounded-lg border border-slate-200/90 border-l-[3px] ${sStyle.quoteBorderCls} bg-white/95 p-3 shadow-2xs space-y-2`}
                            >
                              {isEditing ? (
                                <div className="space-y-2.5">
                                  <div className="flex flex-wrap items-center justify-between gap-2">
                                    <span className="text-[11px] font-extrabold uppercase tracking-wide text-[#0f5c63]">
                                      Edit Contoh Obrolan
                                    </span>
                                    <span
                                      className={`inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold border ${
                                        isSantai
                                          ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                          : 'bg-amber-50 text-amber-800 border-amber-200'
                                      }`}
                                    >
                                      {script.tone}
                                    </span>
                                  </div>

                                  <div className="space-y-1">
                                    <label className="block text-[11px] font-bold text-slate-600">
                                      Judul Gaya Obrolan
                                    </label>
                                    <input
                                      type="text"
                                      value={draftScriptLabel}
                                      maxLength={120}
                                      disabled={isSavingScript}
                                      onChange={(e) => {
                                        setDraftScriptLabel(e.target.value);
                                        if (scriptEditError) {
                                          setScriptEditError(null);
                                        }
                                      }}
                                      placeholder="Judul contoh obrolan..."
                                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs sm:text-[13px] font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#0f5c63]/30 focus:border-[#0f5c63]"
                                    />
                                  </div>

                                  <div className="space-y-1">
                                    <label className="block text-[11px] font-bold text-slate-600">
                                      Isi Kalimat Obrolan
                                    </label>
                                    <textarea
                                      rows={4}
                                      value={draftScriptText}
                                      maxLength={1500}
                                      disabled={isSavingScript}
                                      onChange={(e) => {
                                        setDraftScriptText(e.target.value);
                                        if (scriptEditError) {
                                          setScriptEditError(null);
                                        }
                                      }}
                                      placeholder="Tulis kalimat obrolan lapangan di sini..."
                                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs sm:text-[13px] text-slate-800 leading-relaxed focus:outline-none focus:ring-2 focus:ring-[#0f5c63]/30 focus:border-[#0f5c63] resize-y"
                                    />
                                  </div>

                                  {scriptEditError && (
                                    <p className="text-[11px] font-bold text-rose-600">
                                      {scriptEditError}
                                    </p>
                                  )}

                                  <div className="flex flex-wrap items-center gap-2 pt-0.5">
                                    <button
                                      type="button"
                                      disabled={isSavingScript}
                                      onClick={() =>
                                        void handleSaveEditedScript(script.id)
                                      }
                                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0c4a50] disabled:opacity-60 text-white text-[11px] sm:text-xs font-bold transition-colors cursor-pointer shadow-2xs"
                                    >
                                      <Check className="w-3.5 h-3.5" />
                                      <span>
                                        {isSavingScript
                                          ? 'Menyimpan...'
                                          : 'Simpan'}
                                      </span>
                                    </button>

                                    <button
                                      type="button"
                                      disabled={isSavingScript}
                                      onClick={handleCancelEditScript}
                                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-60 text-slate-700 text-[11px] sm:text-xs font-bold transition-colors cursor-pointer"
                                    >
                                      <X className="w-3.5 h-3.5" />
                                      <span>Batal</span>
                                    </button>

                                    <button
                                      type="button"
                                      disabled={isSavingScript}
                                      onClick={() =>
                                        void handleResetScriptToDefault(
                                          script.id,
                                          script.label,
                                          script.text
                                        )
                                      }
                                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-amber-200 bg-amber-50 hover:bg-amber-100 disabled:opacity-60 text-amber-800 text-[11px] sm:text-xs font-bold transition-colors cursor-pointer ml-auto"
                                    >
                                      <RotateCcw className="w-3 h-3" />
                                      <span>Reset Bawaan</span>
                                    </button>
                                  </div>
                                </div>
                              ) : (
                                <>
                                  <div className="flex flex-wrap items-center justify-between gap-2">
                                    <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                                      <span className="text-[11px] sm:text-xs font-extrabold text-slate-800">
                                        {displayLabel}
                                      </span>
                                      <span
                                        className={`inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold border ${
                                          isSantai
                                            ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                            : 'bg-amber-50 text-amber-800 border-amber-200'
                                        }`}
                                      >
                                        {script.tone}
                                      </span>
                                      {isCustomized && (
                                        <span className="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold border bg-teal-50 text-[#0f5c63] border-teal-200">
                                          Diedit
                                        </span>
                                      )}
                                    </div>

                                    <div className="flex items-center gap-1.5 shrink-0">
                                      <button
                                        type="button"
                                        onClick={() =>
                                          void handleCopyScript(
                                            scriptKey,
                                            displayText
                                          )
                                        }
                                        className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md border text-[11px] font-bold transition-colors cursor-pointer shrink-0 ${
                                          isCopied
                                            ? 'bg-emerald-50 border-emerald-300 text-emerald-700'
                                            : 'bg-slate-50 hover:bg-slate-100 border-slate-200 text-slate-700'
                                        }`}
                                      >
                                        {isCopied ? (
                                          <>
                                            <Check className="w-3 h-3" />
                                            <span>Tersalin</span>
                                          </>
                                        ) : (
                                          <>
                                            <Copy className="w-3 h-3" />
                                            <span>Salin</span>
                                          </>
                                        )}
                                      </button>

                                      {!effectiveReadOnly && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            handleStartEditScript(
                                              scriptKey,
                                              displayLabel,
                                              displayText
                                            )
                                          }
                                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-[11px] font-bold text-slate-700 transition-colors cursor-pointer shrink-0"
                                        >
                                          <span aria-hidden="true">✏️</span>
                                          <span>Edit</span>
                                        </button>
                                      )}
                                    </div>
                                  </div>

                                  <blockquote className="text-xs sm:text-[13px] text-slate-700 leading-relaxed italic whitespace-pre-line">
                                    “{displayText}”
                                  </blockquote>
                                </>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </section>
  );
}
