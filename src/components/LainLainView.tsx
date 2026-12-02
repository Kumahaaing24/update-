import { useMemo, useState } from 'react';
import {
  CheckCircle2,
  Plus,
  Search,
  Send,
  Trash2,
  Users,
} from 'lucide-react';
import type {
  ExcelSheetsMap,
  ParEstimationEntry,
  StaffTargetReport,
  UserProfile,
} from '../types/branch';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface LainLainViewProps {
  profile: UserProfile;
  isManagerOrAdmin: boolean;
  cloudUserUid: string | null;
  branchNotes: string[];
  sheets: ExcelSheetsMap;
  staffTargets: StaffTargetReport[];
  onSubmitTarget: (input: {
    am: string;
    ak: string;
    monitoring: string;
    tpk: string;
    parNaikAgt: string;
    parNaikOs: string;
    parNaikItems: ParEstimationEntry[];
    parTurunAgt: string;
    parTurunOs: string;
    parTurunItems: ParEstimationEntry[];
    netParAgt: string;
    netParOs: string;
    rencanaTarget: string;
  }) => Promise<void> | void;
  onDeleteTarget: (targetId: string) => Promise<void> | void;
  onClearAllTargets: () => Promise<void> | void;
  onAddNote: (note: string) => void;
  onDeleteNote: (index: number) => void;
}

const createEmptyParEntry = (): ParEstimationEntry => ({
  namaAnggota: '',
  center: '',
  outstanding: '',
  keterangan: '',
});

function parseTargetNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const raw = String(val ?? '')
    .replace(/rp/gi, '')
    .replace(/\s+/g, '')
    .trim();
  if (!raw || raw === '-' || raw.toLowerCase() === 'nan') return 0;

  // Handle Indonesian thousand-separated numbers like "15.000.000" or "-15.000.000"
  const dotGroups = raw.match(/^-?\d{1,3}(?:\.\d{3})+$/);
  if (dotGroups) {
    const normalized = dotGroups[0].replace(/\./g, '');
    const parsed = parseFloat(normalized);
    return Number.isFinite(parsed) ? parsed : 0;
  }

  const numMatch = raw.replace(',', '.').match(/-?\d+(?:\.\d+)?/);
  if (!numMatch) return 0;
  const parsed = parseFloat(numMatch[0]);
  return Number.isFinite(parsed) ? parsed : 0;
}

function sanitizeRupiahInput(val: string): string {
  const digits = val.replace(/\D/g, '').slice(0, 15);
  if (!digits) return '';
  return Number(digits).toLocaleString('id-ID');
}

function formatSignedCount(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedRupiah(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return formatRupiah(safe);
  return 'Rp 0';
}

function getNetParColorClass(val: number, isDarkSurface = false): string {
  const safe = Number.isFinite(val) ? val : 0;
  if (safe > 0) return isDarkSurface ? 'text-teal-300' : 'text-[#004d4d]';
  if (safe < 0) return isDarkSurface ? 'text-orange-300' : 'text-orange-600';
  return isDarkSurface ? 'text-white' : 'text-slate-900';
}

function hasParEntryContent(entry?: ParEstimationEntry | null): boolean {
  if (!entry) return false;
  return Boolean(
    entry.namaAnggota?.trim() ||
      entry.center?.trim() ||
      parseTargetNumber(entry.outstanding) > 0 ||
      entry.keterangan?.trim()
  );
}

function countMembersInEntry(entry: ParEstimationEntry): number {
  const rawName = (entry.namaAnggota || '').trim();
  if (rawName) {
    const parts = rawName
      .split(/[\n,;]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    return parts.length > 0 ? parts.length : 1;
  }
  if (hasParEntryContent(entry)) return 1;
  return 0;
}

function getParSideSummary(
  items: ParEstimationEntry[] | undefined,
  fallbackAgt: unknown,
  fallbackOs: unknown
): { entries: ParEstimationEntry[]; totalAgt: number; totalOs: number } {
  const validEntries = Array.isArray(items)
    ? items.filter((e) => hasParEntryContent(e))
    : [];

  if (validEntries.length > 0) {
    let totalAgt = 0;
    let totalOs = 0;
    validEntries.forEach((e) => {
      const osVal = parseTargetNumber(e.outstanding);
      totalOs += osVal;
      totalAgt += countMembersInEntry(e);
    });
    return { entries: validEntries, totalAgt, totalOs };
  }

  const agt = parseTargetNumber(fallbackAgt);
  const os = parseTargetNumber(fallbackOs);
  return {
    entries: [],
    totalAgt: Number.isFinite(agt) ? agt : 0,
    totalOs: Number.isFinite(os) ? os : 0,
  };
}

export function LainLainView({
  profile,
  isManagerOrAdmin,
  cloudUserUid,
  branchNotes,
  sheets,
  staffTargets,
  onSubmitTarget,
  onDeleteTarget,
  onClearAllTargets,
  onAddNote,
  onDeleteNote,
}: LainLainViewProps) {
  const [noteInput, setNoteInput] = useState('');

  // Form inputs: AM, AK, Monitoring, TPK, Keterangan / Rencana
  const [amInput, setAmInput] = useState('');
  const [akInput, setAkInput] = useState('');
  const [monitoringInput, setMonitoringInput] = useState('');
  const [tpkInput, setTpkInput] = useState('');
  const [rencanaInput, setRencanaInput] = useState('');

  // Form inputs: Estimasi Kenaikan & Penurunan PAR (multi-anggota)
  const [parNaikRows, setParNaikRows] = useState<ParEstimationEntry[]>([
    createEmptyParEntry(),
  ]);
  const [parTurunRows, setParTurunRows] = useState<ParEstimationEntry[]>([
    createEmptyParEntry(),
  ]);

  const [submitting, setSubmitting] = useState(false);
  const [managerSearch, setManagerSearch] = useState('');
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const lainRows = sheets['LAIN-LAIN'] || [];
  const keys =
    lainRows.length > 0
      ? Object.keys(lainRows[0]).filter((k) => k !== '_cols')
      : [];

  const liveAm = parseTargetNumber(amInput);
  const liveAk = parseTargetNumber(akInput);
  const liveNet = liveAm - liveAk;

  const liveParNaikSummary = useMemo(
    () => getParSideSummary(parNaikRows, 0, 0),
    [parNaikRows]
  );
  const liveParTurunSummary = useMemo(
    () => getParSideSummary(parTurunRows, 0, 0),
    [parTurunRows]
  );
  const liveNetParAgt =
    liveParTurunSummary.totalAgt - liveParNaikSummary.totalAgt;
  const liveNetParOs = liveParTurunSummary.totalOs - liveParNaikSummary.totalOs;

  // Staf: melihat laporan target terbaru miliknya sendiri (1 data terbaru per staf)
  const myTargets = useMemo(() => {
    const activeName = (profile.name || '').trim().toUpperCase();
    const seen = new Set<string>();
    return staffTargets
      .filter((item) => {
        const sameStaffName =
          item.staffName.trim().toUpperCase() === activeName;
        if (cloudUserUid && !isManagerOrAdmin) {
          return (
            sameStaffName &&
            (item.createdByUid === cloudUserUid ||
              item.createdByUid === 'local')
          );
        }
        return sameStaffName;
      })
      .filter((item) => {
        const key = item.staffName.trim().toUpperCase();
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      });
  }, [staffTargets, cloudUserUid, profile.name, isManagerOrAdmin]);

  // Manajer: tabel laporan yang otomatis masuk dari staf (hanya data terbaru per staf)
  const managerSentTargets = useMemo(() => {
    const q = managerSearch.trim().toLowerCase();
    const seen = new Set<string>();
    const latestPerStaff = staffTargets
      .filter((item) => item.status === 'SENT')
      .filter((item) => {
        const key = (item.staffName || '').trim().toUpperCase();
        if (!key) return true;
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      });

    return latestPerStaff.filter((item) => {
      if (!q) return true;
      const inNaikItems = (item.parNaikItems || []).some(
        (e) =>
          (e.namaAnggota || '').toLowerCase().includes(q) ||
          (e.center || '').toLowerCase().includes(q) ||
          (e.keterangan || '').toLowerCase().includes(q)
      );
      const inTurunItems = (item.parTurunItems || []).some(
        (e) =>
          (e.namaAnggota || '').toLowerCase().includes(q) ||
          (e.center || '').toLowerCase().includes(q) ||
          (e.keterangan || '').toLowerCase().includes(q)
      );
      return (
        item.staffName.toLowerCase().includes(q) ||
        item.staffNik.toLowerCase().includes(q) ||
        item.rencanaTarget.toLowerCase().includes(q) ||
        item.am.toLowerCase().includes(q) ||
        item.ak.toLowerCase().includes(q) ||
        item.monitoring.toLowerCase().includes(q) ||
        (item.tpk || '').toLowerCase().includes(q) ||
        (item.parNaikAgt || '').toLowerCase().includes(q) ||
        (item.parNaikOs || '').toLowerCase().includes(q) ||
        (item.parTurunAgt || '').toLowerCase().includes(q) ||
        (item.parTurunOs || '').toLowerCase().includes(q) ||
        inNaikItems ||
        inTurunItems
      );
    });
  }, [staffTargets, managerSearch]);

  const managerTotals = useMemo(() => {
    return managerSentTargets.reduce(
      (acc, item) => {
        const amVal = parseTargetNumber(item.am);
        const akVal = parseTargetNumber(item.ak);
        const monVal = parseTargetNumber(item.monitoring);
        const tpkVal = parseTargetNumber(item.tpk);
        const naikSummary = getParSideSummary(
          item.parNaikItems,
          item.parNaikAgt,
          item.parNaikOs
        );
        const turunSummary = getParSideSummary(
          item.parTurunItems,
          item.parTurunAgt,
          item.parTurunOs
        );
        return {
          am: acc.am + amVal,
          ak: acc.ak + akVal,
          net: acc.net + (amVal - akVal),
          monitoring: acc.monitoring + monVal,
          tpk: acc.tpk + tpkVal,
          parNaikAgt: acc.parNaikAgt + naikSummary.totalAgt,
          parNaikOs: acc.parNaikOs + naikSummary.totalOs,
          parTurunAgt: acc.parTurunAgt + turunSummary.totalAgt,
          parTurunOs: acc.parTurunOs + turunSummary.totalOs,
          netParAgt:
            acc.netParAgt + (turunSummary.totalAgt - naikSummary.totalAgt),
          netParOs: acc.netParOs + (turunSummary.totalOs - naikSummary.totalOs),
        };
      },
      {
        am: 0,
        ak: 0,
        net: 0,
        monitoring: 0,
        tpk: 0,
        parNaikAgt: 0,
        parNaikOs: 0,
        parTurunAgt: 0,
        parTurunOs: 0,
        netParAgt: 0,
        netParOs: 0,
      }
    );
  }, [managerSentTargets]);

  const updateParNaikRow = (
    idx: number,
    field: keyof ParEstimationEntry,
    value: string
  ) => {
    setParNaikRows((prev) =>
      prev.map((row, i) =>
        i === idx
          ? {
              ...row,
              [field]:
                field === 'outstanding' ? sanitizeRupiahInput(value) : value,
            }
          : row
      )
    );
  };

  const updateParTurunRow = (
    idx: number,
    field: keyof ParEstimationEntry,
    value: string
  ) => {
    setParTurunRows((prev) =>
      prev.map((row, i) =>
        i === idx
          ? {
              ...row,
              [field]:
                field === 'outstanding' ? sanitizeRupiahInput(value) : value,
            }
          : row
      )
    );
  };

  const handleTargetSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const am = amInput.trim();
    const ak = akInput.trim();
    const monitoring = monitoringInput.trim();
    const tpk = tpkInput.trim();
    const rencanaTarget = rencanaInput.trim();

    const cleanNaikItems: ParEstimationEntry[] = parNaikRows
      .filter((row) => hasParEntryContent(row))
      .map((row) => ({
        namaAnggota: row.namaAnggota.trim(),
        center: row.center.trim(),
        outstanding: String(parseTargetNumber(row.outstanding)),
        keterangan: row.keterangan.trim(),
      }));

    const cleanTurunItems: ParEstimationEntry[] = parTurunRows
      .filter((row) => hasParEntryContent(row))
      .map((row) => ({
        namaAnggota: row.namaAnggota.trim(),
        center: row.center.trim(),
        outstanding: String(parseTargetNumber(row.outstanding)),
        keterangan: row.keterangan.trim(),
      }));

    if (
      !am &&
      !ak &&
      !monitoring &&
      !tpk &&
      cleanNaikItems.length === 0 &&
      cleanTurunItems.length === 0 &&
      !rencanaTarget
    ) {
      return;
    }

    setSubmitting(true);
    try {
      await onSubmitTarget({
        am: am || '0',
        ak: ak || '0',
        monitoring: monitoring || '0',
        tpk: tpk || '0',
        parNaikAgt: String(liveParNaikSummary.totalAgt),
        parNaikOs: String(liveParNaikSummary.totalOs),
        parNaikItems: cleanNaikItems,
        parTurunAgt: String(liveParTurunSummary.totalAgt),
        parTurunOs: String(liveParTurunSummary.totalOs),
        parTurunItems: cleanTurunItems,
        netParAgt: String(liveNetParAgt),
        netParOs: String(liveNetParOs),
        rencanaTarget: rencanaTarget || '-',
      });
      setAmInput('');
      setAkInput('');
      setMonitoringInput('');
      setTpkInput('');
      setParNaikRows([createEmptyParEntry()]);
      setParTurunRows([createEmptyParEntry()]);
      setRencanaInput('');
    } finally {
      setSubmitting(false);
    }
  };

  const handleNoteSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = noteInput.trim();
    if (!trimmed) return;
    onAddNote(trimmed);
    setNoteInput('');
  };

  return (
    <section className="animate-view space-y-6">
      <div>
        <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
          Lain - Lain &amp; Target Operasional
        </h1>
        <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
          Capaian lainnya dan input target
        </p>
      </div>

      {/* FORM INPUT TARGET OPERASIONAL STAF (LANGSUNG SIMPAN & KIRIM) */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Form Input Target Staf
            </h2>
          </div>
          <span className="text-xs font-semibold text-[#0f5c63]">
            Staf Login: {profile.name}
          </span>
        </div>

        <form onSubmit={handleTargetSubmit} className="space-y-3.5">
          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1">
              Nama Staf
            </label>
            <input
              type="text"
              readOnly
              value={`${profile.name}${profile.nik && profile.nik !== '-' ? ` · NIK: ${profile.nik}` : ''}`}
              className="w-full text-xs sm:text-sm font-bold px-3.5 py-2.5 rounded-xl border border-teal-200 bg-[#eaf6f7] text-[#0f5c63] outline-none min-h-[42px] cursor-default"
            />
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                Anggota Masuk (AM)
              </label>
              <input
                type="number"
                min={0}
                step="any"
                value={amInput}
                onChange={(e) => setAmInput(e.target.value)}
                placeholder="0"
                className="w-full text-xs sm:text-sm font-mono font-bold px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[42px]"
              />
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                Anggota Keluar (AK)
              </label>
              <input
                type="number"
                min={0}
                step="any"
                value={akInput}
                onChange={(e) => setAkInput(e.target.value)}
                placeholder="0"
                className="w-full text-xs sm:text-sm font-mono font-bold px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[42px]"
              />
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                Jumlah Monitoring
              </label>
              <input
                type="number"
                min={0}
                step="any"
                value={monitoringInput}
                onChange={(e) => setMonitoringInput(e.target.value)}
                placeholder="0"
                className="w-full text-xs sm:text-sm font-mono font-bold px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[42px]"
              />
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                Target TPK
              </label>
              <input
                type="number"
                min={0}
                step="any"
                value={tpkInput}
                onChange={(e) => setTpkInput(e.target.value)}
                placeholder="0"
                className="w-full text-xs sm:text-sm font-mono font-bold px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[42px]"
              />
            </div>
          </div>

          <div className="px-3.5 py-2 rounded-xl bg-slate-50 border border-slate-200/80 flex items-center justify-between text-xs">
            <span className="font-semibold text-slate-600">
              Net Anggota (Anggota Masuk − Anggota Keluar):
            </span>
            <span
              className={`font-mono font-extrabold text-sm ${
                liveNet > 0
                  ? 'text-teal-700'
                  : liveNet < 0
                  ? 'text-rose-600'
                  : 'text-slate-900'
              }`}
            >
              {liveNet > 0 ? `+${formatNumberID(liveNet)}` : formatNumberID(liveNet)}
            </span>
          </div>

          {/* Estimasi Kenaikan & Penurunan PAR (4 kolom input tanpa penomoran) */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5 pt-1">
            {/* Estimasi Kenaikan PAR */}
            <div className="rounded-xl border border-slate-200/90 bg-slate-50/70 p-3.5 space-y-3">
              <div className="text-xs font-extrabold text-slate-800">
                Estimasi Kenaikan PAR
              </div>

              <div className="space-y-3">
                {parNaikRows.map((row, idx) => (
                  <div
                    key={`naik_${idx}`}
                    className={
                      parNaikRows.length > 1
                        ? 'rounded-xl border border-slate-200 bg-white/80 p-3 space-y-2.5'
                        : 'space-y-2.5'
                    }
                  >
                    {parNaikRows.length > 1 && (
                      <div className="flex justify-end">
                        <button
                          type="button"
                          onClick={() =>
                            setParNaikRows((prev) =>
                              prev.filter((_, i) => i !== idx)
                            )
                          }
                          className="inline-flex items-center gap-1 text-[11px] font-bold text-rose-600 hover:text-rose-800 px-2 py-0.5 rounded-md hover:bg-rose-50 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3 h-3" />
                          <span>Hapus</span>
                        </button>
                      </div>
                    )}

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Nama Anggota
                        </label>
                        <input
                          type="text"
                          value={row.namaAnggota}
                          onChange={(e) =>
                            updateParNaikRow(idx, 'namaAnggota', e.target.value)
                          }
                          maxLength={200}
                          placeholder="Nama anggota..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Center
                        </label>
                        <input
                          type="text"
                          value={row.center}
                          onChange={(e) =>
                            updateParNaikRow(idx, 'center', e.target.value)
                          }
                          maxLength={64}
                          placeholder="Kode / nama center..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Nilai Outstanding
                        </label>
                        <div className="relative">
                          <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                            Rp
                          </span>
                          <input
                            type="text"
                            inputMode="numeric"
                            value={row.outstanding}
                            onChange={(e) =>
                              updateParNaikRow(
                                idx,
                                'outstanding',
                                e.target.value
                              )
                            }
                            placeholder="0"
                            className="w-full text-xs sm:text-sm font-mono font-bold pl-9 pr-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                          />
                        </div>
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Keterangan
                        </label>
                        <input
                          type="text"
                          value={row.keterangan}
                          onChange={(e) =>
                            updateParNaikRow(idx, 'keterangan', e.target.value)
                          }
                          maxLength={300}
                          placeholder="Alasan / catatan kenaikan..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <button
                type="button"
                onClick={() =>
                  setParNaikRows((prev) => [...prev, createEmptyParEntry()])
                }
                className="w-full inline-flex items-center justify-center gap-1.5 text-xs font-bold py-2 px-3 rounded-xl border border-teal-200 bg-white hover:bg-teal-50 text-[#0f5c63] transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>+ Tambah Anggota Naik</span>
              </button>
            </div>

            {/* Estimasi Penurunan PAR */}
            <div className="rounded-xl border border-slate-200/90 bg-slate-50/70 p-3.5 space-y-3">
              <div className="text-xs font-extrabold text-slate-800">
                Estimasi Penurunan PAR
              </div>

              <div className="space-y-3">
                {parTurunRows.map((row, idx) => (
                  <div
                    key={`turun_${idx}`}
                    className={
                      parTurunRows.length > 1
                        ? 'rounded-xl border border-slate-200 bg-white/80 p-3 space-y-2.5'
                        : 'space-y-2.5'
                    }
                  >
                    {parTurunRows.length > 1 && (
                      <div className="flex justify-end">
                        <button
                          type="button"
                          onClick={() =>
                            setParTurunRows((prev) =>
                              prev.filter((_, i) => i !== idx)
                            )
                          }
                          className="inline-flex items-center gap-1 text-[11px] font-bold text-rose-600 hover:text-rose-800 px-2 py-0.5 rounded-md hover:bg-rose-50 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3 h-3" />
                          <span>Hapus</span>
                        </button>
                      </div>
                    )}

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Nama Anggota
                        </label>
                        <input
                          type="text"
                          value={row.namaAnggota}
                          onChange={(e) =>
                            updateParTurunRow(
                              idx,
                              'namaAnggota',
                              e.target.value
                            )
                          }
                          maxLength={200}
                          placeholder="Nama anggota..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Center
                        </label>
                        <input
                          type="text"
                          value={row.center}
                          onChange={(e) =>
                            updateParTurunRow(idx, 'center', e.target.value)
                          }
                          maxLength={64}
                          placeholder="Kode / nama center..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Nilai Outstanding
                        </label>
                        <div className="relative">
                          <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                            Rp
                          </span>
                          <input
                            type="text"
                            inputMode="numeric"
                            value={row.outstanding}
                            onChange={(e) =>
                              updateParTurunRow(
                                idx,
                                'outstanding',
                                e.target.value
                              )
                            }
                            placeholder="0"
                            className="w-full text-xs sm:text-sm font-mono font-bold pl-9 pr-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                          />
                        </div>
                      </div>

                      <div>
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Keterangan
                        </label>
                        <input
                          type="text"
                          value={row.keterangan}
                          onChange={(e) =>
                            updateParTurunRow(idx, 'keterangan', e.target.value)
                          }
                          maxLength={300}
                          placeholder="Alasan / catatan penurunan..."
                          className="w-full text-xs sm:text-sm px-3 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[40px]"
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <button
                type="button"
                onClick={() =>
                  setParTurunRows((prev) => [...prev, createEmptyParEntry()])
                }
                className="w-full inline-flex items-center justify-center gap-1.5 text-xs font-bold py-2 px-3 rounded-xl border border-teal-200 bg-white hover:bg-teal-50 text-[#0f5c63] transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>+ Tambah Anggota Turun</span>
              </button>
            </div>
          </div>

          {/* Keterangan / Rencana Mencapai Target (tepat di bawah Estimasi PAR) */}
          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1">
              Keterangan / Rencana Mencapai Target
            </label>
            <textarea
              rows={3}
              value={rencanaInput}
              onChange={(e) => setRencanaInput(e.target.value)}
              maxLength={1000}
              placeholder="Tuliskan keterangan, rencana kunjungan center, atau strategi pencapaian target..."
              className="w-full text-xs sm:text-sm px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none"
            />
          </div>

          <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
            <button
              type="submit"
              disabled={submitting}
              className="inline-flex items-center justify-center gap-2 text-xs sm:text-sm font-bold px-5 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]"
            >
              <Send className="w-4 h-4" />
              <span>
                {submitting ? 'Menyimpan & Mengirim...' : 'Simpan & Kirim'}
              </span>
            </button>
          </div>
        </form>

        {/* Rekapitulasi Inputan Staf (tampil setelah tombol Simpan & Kirim) */}
        <div className="pt-3 border-t border-slate-100 space-y-3">
          <div className="flex items-center justify-between">
            <h3 className="text-xs sm:text-sm font-extrabold text-slate-800">
              Rekapitulasi Inputan Staf ({myTargets.length})
            </h3>
          </div>

          {myTargets.length === 0 ? (
            <div className="py-6 text-center text-xs text-slate-400 bg-slate-50 rounded-xl border border-slate-200/60">
              Belum ada target yang dikirim. Isi form di atas lalu tekan{' '}
              <strong>Simpan &amp; Kirim</strong>.
            </div>
          ) : (
            <div className="space-y-3">
              {myTargets.map((item) => {
                const amVal = parseTargetNumber(item.am);
                const akVal = parseTargetNumber(item.ak);
                const netVal = amVal - akVal;
                const monVal = parseTargetNumber(item.monitoring);
                const tpkVal = parseTargetNumber(item.tpk);
                const naikSummary = getParSideSummary(
                  item.parNaikItems,
                  item.parNaikAgt,
                  item.parNaikOs
                );
                const turunSummary = getParSideSummary(
                  item.parTurunItems,
                  item.parTurunAgt,
                  item.parTurunOs
                );
                const netParAgt =
                  turunSummary.totalAgt - naikSummary.totalAgt;
                const netParOs = turunSummary.totalOs - naikSummary.totalOs;
                const isConfirmingThis = confirmDeleteId === `my_${item.id}`;

                return (
                  <div
                    key={item.id}
                    className="rounded-xl p-4 border bg-[#eaf6f7] border-teal-200/80 space-y-3"
                  >
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div className="space-y-0.5">
                        <div className="text-xs sm:text-sm font-extrabold text-slate-900">
                          {item.staffName}{' '}
                          <span className="text-xs font-mono font-medium text-slate-500">
                            · NIK: {item.staffNik || '-'}
                          </span>
                        </div>
                        <div className="flex items-center gap-2 text-xs font-bold">
                          <span className="inline-flex items-center gap-1.5 text-[#0f5c63]">
                            <CheckCircle2 className="w-4 h-4 shrink-0" />
                            <span>Terkirim ke Manajer</span>
                          </span>
                          <span className="text-slate-400" aria-hidden="true">
                            ·
                          </span>
                          <span className="text-slate-600 font-medium">
                            {item.sentAtLabel || item.createdAtLabel || '-'}
                          </span>
                        </div>
                      </div>

                      {!isConfirmingThis ? (
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(`my_${item.id}`)}
                          className="inline-flex items-center gap-1 text-xs font-bold px-2.5 py-1.5 rounded-lg bg-white border border-rose-200 text-rose-700 hover:bg-rose-50 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                          <span>Hapus</span>
                        </button>
                      ) : (
                        <div className="flex items-center gap-1.5 bg-white px-2.5 py-1.5 rounded-lg border border-rose-200 text-xs">
                          <span className="font-semibold text-rose-800">
                            Hapus data ini?
                          </span>
                          <button
                            type="button"
                            onClick={() => {
                              setConfirmDeleteId(null);
                              void onDeleteTarget(item.id);
                            }}
                            className="px-2 py-0.5 rounded bg-rose-700 text-white font-bold hover:bg-rose-800 cursor-pointer"
                          >
                            Ya
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-bold hover:bg-slate-200 cursor-pointer"
                          >
                            Batal
                          </button>
                        </div>
                      )}
                    </div>

                    <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 text-xs">
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Anggota Masuk
                        </div>
                        <div className="font-mono font-extrabold text-slate-900 mt-0.5">
                          {formatNumberID(amVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Anggota Keluar
                        </div>
                        <div className="font-mono font-extrabold text-slate-900 mt-0.5">
                          {formatNumberID(akVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Net Anggota
                        </div>
                        <div
                          className={`font-mono font-extrabold mt-0.5 ${
                            netVal > 0
                              ? 'text-teal-700'
                              : netVal < 0
                              ? 'text-rose-600'
                              : 'text-slate-900'
                          }`}
                        >
                          {netVal > 0
                            ? `+${formatNumberID(netVal)}`
                            : formatNumberID(netVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Monitoring
                        </div>
                        <div className="font-mono font-extrabold text-slate-900 mt-0.5">
                          {formatNumberID(monVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80 col-span-2 sm:col-span-1">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Target TPK
                        </div>
                        <div className="font-mono font-extrabold text-slate-900 mt-0.5">
                          {formatNumberID(tpkVal)}
                        </div>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-500">
                            Estimasi Kenaikan PAR
                          </span>
                          <span className="font-mono font-extrabold text-slate-900">
                            {formatRupiah(naikSummary.totalOs)}
                          </span>
                        </div>
                        {naikSummary.entries.length > 0 ? (
                          <div className="space-y-1.5">
                            {naikSummary.entries.map((entry, eIdx) => (
                              <div
                                key={`my_naik_${eIdx}`}
                                className="rounded-lg bg-slate-50 border border-slate-200/70 px-2.5 py-2 space-y-0.5 text-[11px]"
                              >
                                <div className="flex flex-wrap items-center justify-between gap-1">
                                  <span className="font-bold text-slate-900">
                                    {entry.namaAnggota || '-'}
                                  </span>
                                  <span className="font-mono font-bold text-rose-700">
                                    {formatRupiah(
                                      parseTargetNumber(entry.outstanding)
                                    )}
                                  </span>
                                </div>
                                <div className="text-slate-600">
                                  Center:{' '}
                                  <strong className="text-slate-800">
                                    {entry.center || '-'}
                                  </strong>
                                </div>
                                {entry.keterangan && (
                                  <div className="text-slate-600">
                                    Ket: {entry.keterangan}
                                  </div>
                                )}
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div className="font-mono font-bold text-slate-700 text-[11px]">
                            {formatNumberID(naikSummary.totalAgt)} Agt ·{' '}
                            {formatRupiah(naikSummary.totalOs)}
                          </div>
                        )}
                      </div>

                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-500">
                            Estimasi Penurunan PAR
                          </span>
                          <span className="font-mono font-extrabold text-slate-900">
                            {formatRupiah(turunSummary.totalOs)}
                          </span>
                        </div>
                        {turunSummary.entries.length > 0 ? (
                          <div className="space-y-1.5">
                            {turunSummary.entries.map((entry, eIdx) => (
                              <div
                                key={`my_turun_${eIdx}`}
                                className="rounded-lg bg-slate-50 border border-slate-200/70 px-2.5 py-2 space-y-0.5 text-[11px]"
                              >
                                <div className="flex flex-wrap items-center justify-between gap-1">
                                  <span className="font-bold text-slate-900">
                                    {entry.namaAnggota || '-'}
                                  </span>
                                  <span className="font-mono font-bold text-teal-800">
                                    {formatRupiah(
                                      parseTargetNumber(entry.outstanding)
                                    )}
                                  </span>
                                </div>
                                <div className="text-slate-600">
                                  Center:{' '}
                                  <strong className="text-slate-800">
                                    {entry.center || '-'}
                                  </strong>
                                </div>
                                {entry.keterangan && (
                                  <div className="text-slate-600">
                                    Ket: {entry.keterangan}
                                  </div>
                                )}
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div className="font-mono font-bold text-slate-700 text-[11px]">
                            {formatNumberID(turunSummary.totalAgt)} Agt ·{' '}
                            {formatRupiah(turunSummary.totalOs)}
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="rounded-lg border border-teal-200/90 bg-white p-3 space-y-2 text-xs">
                      <div className="text-[11px] font-extrabold text-[#004d4d]">
                        Net Estimasi PAR
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 border border-slate-200/70 flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-600">
                            Net Anggota PAR
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getNetParColorClass(
                              netParAgt
                            )}`}
                          >
                            {formatSignedCount(netParAgt)}
                          </span>
                        </div>
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 border border-slate-200/70 flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-600">
                            Net Outstanding PAR (Rp)
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getNetParColorClass(
                              netParOs
                            )}`}
                          >
                            {formatSignedRupiah(netParOs)}
                          </span>
                        </div>
                      </div>
                    </div>

                    <div className="bg-white rounded-lg p-3 border border-slate-200/80 text-xs">
                      <div className="text-[11px] font-semibold text-slate-500">
                        Keterangan / Rencana Mencapai Target
                      </div>
                      <div className="text-slate-800 mt-1 whitespace-pre-line leading-relaxed">
                        {item.rencanaTarget || '-'}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>

      {/* TABEL LAPORAN TARGET KESELURUHAN (KHUSUS AKUN MANAJER / ADMIN) */}
      {isManagerOrAdmin && (
        <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-[#eaf6f7] text-[#0f5c63] flex items-center justify-center shrink-0">
                <Users className="w-4 h-4" />
              </div>
              <div>
                <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
                  Laporan Target Staf — Akun Manajer ({managerSentTargets.length})
                </h2>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="relative w-full sm:w-64">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={managerSearch}
                  onChange={(e) => setManagerSearch(e.target.value)}
                  placeholder="Cari nama staf / anggota / center..."
                  className="w-full text-xs pl-9 pr-3 py-2 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[38px]"
                />
              </div>

              {staffTargets.length > 0 && !confirmClearAll && (
                <button
                  type="button"
                  onClick={() => setConfirmClearAll(true)}
                  className="inline-flex items-center gap-1.5 text-xs font-bold px-3 py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 transition-colors cursor-pointer min-h-[38px]"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Hapus Data Target</span>
                </button>
              )}
            </div>
          </div>

          {confirmClearAll && (
            <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-rose-900">
                Hapus seluruh data target staf di halaman ini? (Data Excel/CSV
                di Pengaturan tidak akan terpengaruh.)
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setConfirmClearAll(false);
                    void onClearAllTargets();
                  }}
                  className="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-bold cursor-pointer"
                >
                  Ya, Hapus Semua
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmClearAll(false)}
                  className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 font-bold hover:bg-slate-50 cursor-pointer"
                >
                  Batal
                </button>
              </div>
            </div>
          )}

          <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[560px]">
            <table className="w-full min-w-[1240px] text-left border-collapse text-xs">
              <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-3 px-3.5 font-bold">Nama Staf</th>
                  <th className="py-3 px-3 font-bold text-right">
                    Anggota Masuk
                  </th>
                  <th className="py-3 px-3 font-bold text-right">
                    Anggota Keluar
                  </th>
                  <th className="py-3 px-3 font-bold text-right">
                    Net Anggota
                  </th>
                  <th className="py-3 px-3 font-bold text-right">
                    Jumlah Monitoring
                  </th>
                  <th className="py-3 px-3 font-bold text-right">TPK</th>
                  <th className="py-3 px-3 font-bold">Estimasi Naik PAR</th>
                  <th className="py-3 px-3 font-bold">Estimasi Turun PAR</th>
                  <th className="py-3 px-3 font-bold text-right">
                    Net Estimasi PAR
                  </th>
                  <th className="py-3 px-3.5 font-bold">Keterangan</th>
                  <th className="py-3 px-3 font-bold text-center">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {managerSentTargets.length === 0 ? (
                  <tr>
                    <td
                      colSpan={11}
                      className="py-10 text-center text-slate-400"
                    >
                      Belum ada data target yang masuk dari staf.
                    </td>
                  </tr>
                ) : (
                  managerSentTargets.map((item) => {
                    const amVal = parseTargetNumber(item.am);
                    const akVal = parseTargetNumber(item.ak);
                    const netVal = amVal - akVal;
                    const monVal = parseTargetNumber(item.monitoring);
                    const tpkVal = parseTargetNumber(item.tpk);
                    const naikSummary = getParSideSummary(
                      item.parNaikItems,
                      item.parNaikAgt,
                      item.parNaikOs
                    );
                    const turunSummary = getParSideSummary(
                      item.parTurunItems,
                      item.parTurunAgt,
                      item.parTurunOs
                    );
                    const netParAgt =
                      turunSummary.totalAgt - naikSummary.totalAgt;
                    const netParOs =
                      turunSummary.totalOs - naikSummary.totalOs;
                    const isConfirmingMgr =
                      confirmDeleteId === `mgr_${item.id}`;

                    return (
                      <tr
                        key={`mgr_${item.id}`}
                        className="hover:bg-teal-50/40 transition-colors align-top"
                      >
                        <td className="py-3 px-3.5">
                          <div className="font-extrabold text-slate-900">
                            {item.staffName}
                          </div>
                          <div className="text-[11px] text-slate-500 font-mono mt-0.5">
                            {item.sentAtLabel || '-'}
                          </div>
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-bold text-slate-900">
                          {formatNumberID(amVal)}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-bold text-slate-900">
                          {formatNumberID(akVal)}
                        </td>
                        <td
                          className={`py-3 px-3 text-right font-mono tabular-nums font-extrabold ${
                            netVal > 0
                              ? 'text-teal-700'
                              : netVal < 0
                              ? 'text-rose-600'
                              : 'text-slate-700'
                          }`}
                        >
                          {netVal > 0
                            ? `+${formatNumberID(netVal)}`
                            : formatNumberID(netVal)}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-bold text-slate-900">
                          {formatNumberID(monVal)}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-bold text-[#0f5c63]">
                          {formatNumberID(tpkVal)}
                        </td>
                        <td className="py-3 px-3 min-w-[200px]">
                          {naikSummary.entries.length > 0 ? (
                            <div className="space-y-1.5">
                              {naikSummary.entries.map((entry, eIdx) => (
                                <div
                                  key={`mgr_naik_${item.id}_${eIdx}`}
                                  className="rounded-lg bg-slate-50 border border-slate-200/80 px-2 py-1.5 text-[11px] space-y-0.5"
                                >
                                  <div className="font-bold text-slate-900">
                                    {entry.namaAnggota || '-'}
                                  </div>
                                  <div className="flex flex-wrap items-center justify-between gap-1 text-slate-600">
                                    <span>Ctr: {entry.center || '-'}</span>
                                    <span className="font-mono font-bold text-rose-700">
                                      {formatRupiah(
                                        parseTargetNumber(entry.outstanding)
                                      )}
                                    </span>
                                  </div>
                                  {entry.keterangan && (
                                    <div className="text-slate-500">
                                      {entry.keterangan}
                                    </div>
                                  )}
                                </div>
                              ))}
                              <div className="text-[11px] font-mono font-bold text-slate-700">
                                Total: {formatRupiah(naikSummary.totalOs)}
                              </div>
                            </div>
                          ) : (
                            <div className="font-mono tabular-nums">
                              <div className="font-bold text-slate-900">
                                {formatNumberID(naikSummary.totalAgt)} Agt
                              </div>
                              <div className="text-[11px] text-slate-500 mt-0.5">
                                {formatRupiah(naikSummary.totalOs)}
                              </div>
                            </div>
                          )}
                        </td>
                        <td className="py-3 px-3 min-w-[200px]">
                          {turunSummary.entries.length > 0 ? (
                            <div className="space-y-1.5">
                              {turunSummary.entries.map((entry, eIdx) => (
                                <div
                                  key={`mgr_turun_${item.id}_${eIdx}`}
                                  className="rounded-lg bg-slate-50 border border-slate-200/80 px-2 py-1.5 text-[11px] space-y-0.5"
                                >
                                  <div className="font-bold text-slate-900">
                                    {entry.namaAnggota || '-'}
                                  </div>
                                  <div className="flex flex-wrap items-center justify-between gap-1 text-slate-600">
                                    <span>Ctr: {entry.center || '-'}</span>
                                    <span className="font-mono font-bold text-teal-800">
                                      {formatRupiah(
                                        parseTargetNumber(entry.outstanding)
                                      )}
                                    </span>
                                  </div>
                                  {entry.keterangan && (
                                    <div className="text-slate-500">
                                      {entry.keterangan}
                                    </div>
                                  )}
                                </div>
                              ))}
                              <div className="text-[11px] font-mono font-bold text-slate-700">
                                Total: {formatRupiah(turunSummary.totalOs)}
                              </div>
                            </div>
                          ) : (
                            <div className="font-mono tabular-nums">
                              <div className="font-bold text-slate-900">
                                {formatNumberID(turunSummary.totalAgt)} Agt
                              </div>
                              <div className="text-[11px] text-slate-500 mt-0.5">
                                {formatRupiah(turunSummary.totalOs)}
                              </div>
                            </div>
                          )}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                          <div
                            className={`font-extrabold ${getNetParColorClass(
                              netParAgt
                            )}`}
                          >
                            {formatSignedCount(netParAgt)} Agt
                          </div>
                          <div
                            className={`text-[11px] font-bold mt-0.5 ${getNetParColorClass(
                              netParOs
                            )}`}
                          >
                            {formatSignedRupiah(netParOs)}
                          </div>
                        </td>
                        <td className="py-3 px-3.5 text-slate-700 whitespace-pre-line leading-relaxed max-w-xs">
                          {item.rencanaTarget || '-'}
                        </td>
                        <td className="py-3 px-3 text-center whitespace-nowrap">
                          {!isConfirmingMgr ? (
                            <button
                              type="button"
                              onClick={() =>
                                setConfirmDeleteId(`mgr_${item.id}`)
                              }
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] transition-colors cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>Hapus</span>
                            </button>
                          ) : (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  setConfirmDeleteId(null);
                                  void onDeleteTarget(item.id);
                                }}
                                className="px-2 py-1 rounded bg-rose-700 text-white font-bold text-[11px] hover:bg-rose-800 cursor-pointer"
                              >
                                Ya
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteId(null)}
                                className="px-2 py-1 rounded bg-slate-100 text-slate-700 font-bold text-[11px] hover:bg-slate-200 cursor-pointer"
                              >
                                Batal
                              </button>
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
              {managerSentTargets.length > 0 && (
                <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0">
                  <tr>
                    <td className="py-3 px-3.5 text-left">
                      TOTAL KESELURUHAN ({managerSentTargets.length})
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">
                      {formatNumberID(managerTotals.am)}
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">
                      {formatNumberID(managerTotals.ak)}
                    </td>
                    <td
                      className={`py-3 px-3 text-right font-mono tabular-nums ${
                        managerTotals.net > 0
                          ? 'text-teal-300'
                          : managerTotals.net < 0
                          ? 'text-rose-300'
                          : 'text-white'
                      }`}
                    >
                      {managerTotals.net > 0
                        ? `+${formatNumberID(managerTotals.net)}`
                        : formatNumberID(managerTotals.net)}
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">
                      {formatNumberID(managerTotals.monitoring)}
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums text-teal-300">
                      {formatNumberID(managerTotals.tpk)}
                    </td>
                    <td className="py-3 px-3 font-mono tabular-nums">
                      <div>{formatNumberID(managerTotals.parNaikAgt)} Agt</div>
                      <div className="text-[11px] text-cyan-200 font-semibold mt-0.5">
                        {formatRupiah(managerTotals.parNaikOs)}
                      </div>
                    </td>
                    <td className="py-3 px-3 font-mono tabular-nums">
                      <div>{formatNumberID(managerTotals.parTurunAgt)} Agt</div>
                      <div className="text-[11px] text-cyan-200 font-semibold mt-0.5">
                        {formatRupiah(managerTotals.parTurunOs)}
                      </div>
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums">
                      <div
                        className={getNetParColorClass(
                          managerTotals.netParAgt,
                          true
                        )}
                      >
                        {formatSignedCount(managerTotals.netParAgt)} Agt
                      </div>
                      <div
                        className={`text-[11px] font-bold mt-0.5 ${getNetParColorClass(
                          managerTotals.netParOs,
                          true
                        )}`}
                      >
                        {formatSignedRupiah(managerTotals.netParOs)}
                      </div>
                    </td>
                    <td className="py-3 px-3.5 text-cyan-200">—</td>
                    <td className="py-3 px-3 text-center text-cyan-200">—</td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>

          {/* Ringkasan Total Keseluruhan Khusus Manajer */}
          <div className="rounded-xl border border-teal-200 bg-[#eaf6f7] p-4 space-y-2.5">
            <div className="text-xs font-extrabold text-[#0f5c63]">
              Jumlah &amp; Total Hasil Keseluruhan Cabang
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5 text-xs">
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Anggota Masuk
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(managerTotals.am)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Anggota Keluar
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(managerTotals.ak)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Anggota
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${
                    managerTotals.net > 0
                      ? 'text-teal-700'
                      : managerTotals.net < 0
                      ? 'text-rose-600'
                      : 'text-slate-900'
                  }`}
                >
                  {managerTotals.net > 0
                    ? `+${formatNumberID(managerTotals.net)}`
                    : formatNumberID(managerTotals.net)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Monitoring
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(managerTotals.monitoring)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70 col-span-2 sm:col-span-1">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total TPK
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-[#0f5c63] mt-0.5">
                  {formatNumberID(managerTotals.tpk)}
                </div>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 text-xs">
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Estimasi Naik PAR
                </div>
                <div className="text-sm font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(managerTotals.parNaikAgt)} Agt ·{' '}
                  {formatRupiah(managerTotals.parNaikOs)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Estimasi Turun PAR
                </div>
                <div className="text-sm font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(managerTotals.parTurunAgt)} Agt ·{' '}
                  {formatRupiah(managerTotals.parTurunOs)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Anggota PAR
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${getNetParColorClass(
                    managerTotals.netParAgt
                  )}`}
                >
                  {formatSignedCount(managerTotals.netParAgt)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Outstanding PAR
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${getNetParColorClass(
                    managerTotals.netParOs
                  )}`}
                >
                  {formatSignedRupiah(managerTotals.netParOs)}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Pengumuman & Catatan */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
          Catatan &amp; Pengumuman Cabang
        </h2>

        <form onSubmit={handleNoteSubmit} className="flex flex-col sm:flex-row gap-2">
          <input
            type="text"
            value={noteInput}
            onChange={(e) => setNoteInput(e.target.value)}
            placeholder="Tulis pengumuman atau catatan cabang baru..."
            className="flex-1 text-xs sm:text-sm px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[42px]"
          />
          <button
            type="submit"
            className="inline-flex items-center justify-center gap-1.5 text-xs sm:text-sm font-bold px-4 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]"
          >
            <Plus className="w-4 h-4" />
            <span>Tambah Catatan</span>
          </button>
        </form>

        <div className="divide-y divide-slate-100 border-t border-slate-100">
          {branchNotes.length === 0 ? (
            <div className="py-6 text-center text-xs text-slate-400">
              Belum ada catatan cabang.
            </div>
          ) : (
            branchNotes.map((note, idx) => (
              <div
                key={`${idx}_${note.slice(0, 10)}`}
                className="py-3 flex items-center justify-between gap-4 text-xs sm:text-sm"
              >
                <span className="text-slate-700 leading-relaxed">{note}</span>
                <button
                  type="button"
                  onClick={() => onDeleteNote(idx)}
                  className="inline-flex items-center gap-1 text-rose-600 hover:text-rose-800 font-semibold text-xs px-2 py-1 rounded-lg hover:bg-rose-50 transition-colors shrink-0 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Hapus</span>
                </button>
              </div>
            ))
          )}
        </div>
      </div>

      {/* Isi Sheet LAIN-LAIN */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-3">
        <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
          Isi Sheet &ldquo;LAIN-LAIN&rdquo; dari Excel
        </h2>

        {lainRows.length === 0 ? (
          <div className="py-8 text-center text-xs text-slate-400 bg-slate-50 rounded-xl border border-slate-200/60">
            Sheet LAIN-LAIN kosong atau belum ada data tambahan pada file Excel.
          </div>
        ) : (
          <div className="table-scroll-x border border-slate-200 rounded-xl">
            <table className="w-full min-w-[480px] text-left text-xs border-collapse">
              <thead className="bg-[#0f5c63] text-white">
                <tr>
                  {keys.map((k) => (
                    <th key={k} className="py-2.5 px-3 font-bold">
                      {k}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {lainRows.map((r, rIdx) => (
                  <tr key={rIdx} className="hover:bg-slate-50">
                    {keys.map((k) => (
                      <td key={k} className="py-2 px-3 text-slate-700">
                        {String(r[k] ?? '')}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </section>
  );
}
