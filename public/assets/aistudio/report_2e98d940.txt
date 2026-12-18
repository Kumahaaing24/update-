export type FindingStatus = 'Naik PAR' | 'OS Berkurang' | 'Turun PAR';

export type DetailVerificationStatus = 'Terverifikasi Detail' | 'Belum Dicek Detail';

export type ReportKind = 'pendapatan' | 'detil_transaksi' | 'data_transfer';

export interface PendapatanMemberRow {
  rowKey: string;
  fileId: string;
  fileName: string;
  noCenter: string;
  normCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  kelompok: string;
  noId: string;
  normId: string;
  namaNasabah: string;
  normName: string;
  jenis: string;
  mgKe: number;
  mgReal: number;
  balance: number;
  dept: number;
}

export interface PendapatanSavingsRow {
  rowKey: string;
  fileId: string;
  fileName: string;
  noCenter: string;
  normCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  kelompok: string;
  noId: string;
  normId: string;
  namaNasabah: string;
  normName: string;
  loansDept: number;
  wajibDept: number;
  sukarelaBalance: number;
  sukarelaDept: number;
  sukarelaWithd: number;
  hariRayaBalance: number;
  hariRayaDept: number;
  hariRayaWithd: number;
}

export interface DetilTransaksiRow {
  fileId: string;
  fileName: string;
  noCenter: string;
  normCenter: string;
  clientId: string;
  normId: string;
  namaNasabah: string;
  normName: string;
  pencairan: number;
  dnr: number;
  cicilan: number;
  pokok: number;
  wajib?: number;
  sukarelaWithd?: number;
}

export interface DataTransferRow {
  fileId: string;
  fileName: string;
  noCenter: string;
  normCenter: string;
  noId: string;
  normId: string;
  namaNasabah: string;
  normName: string;
  kelompok: string;
  nominalCash: number;
  nominalTf: number;
  keterangan: string;
  namaStaf: string;
}

export interface FindingItem {
  id: string;
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  kelompok: string;
  noId: string;
  namaNasabah: string;
  jenis: string;
  loanIndex?: number;
  totalMemberLoans?: number;
  mgKe: number;
  mgReal: number;
  balance: number;
  dept: number;
  status: FindingStatus;
  konteks?: string;
  canToggleDobelAngsuran?: boolean;
  isManualResolution?: boolean;
  verifikasiDetail?: DetailVerificationStatus;
  jumlahOs: number;
  keterangan: string;
  rtl: string;
}

export interface ManualParResolution {
  id: string;
  namaAnggota: string;
  namaStaf: string;
  jumlahOs: number;
  keterangan: string;
  hariTanggal: string;
  createdAt: number;
}

export type SukarelaAutoStatus = 'Pengambilan melebihi angsuran' | 'Cukup angsuran';

export type SukarelaRuleReason =
  | 'Pengambilan melebihi angsuran (> Rp 150.000)'
  | 'Pengambilan melebihi angsuran'
  | 'Cukup angsuran (> Rp 150.000)';

export interface SukarelaFindingItem {
  id: string;
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  kelompok: string;
  noId: string;
  namaNasabah: string;
  loansDept: number;
  wajibDept: number;
  hariRayaDept: number;
  totalDebet: number;
  sukarelaBalance: number;
  sukarelaDept: number;
  jumlahPengambilan: number;
  keteranganOtomatis: SukarelaAutoStatus;
  alasan: SukarelaRuleReason;
  overLimit150k: boolean;
  overTotalDebet: boolean;
  keterangan: string;
  rtl: string;
}

export interface UploadedFileRecord {
  fileId: string;
  fileName: string;
  kind: ReportKind;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  totalRowsEvaluated: number;
}

export interface ParsedPendapatanFile {
  kind: 'pendapatan';
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  members: PendapatanMemberRow[];
  savingsRows: PendapatanSavingsRow[];
}

export interface ParsedDetilTransaksiFile {
  kind: 'detil_transaksi';
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  rows: DetilTransaksiRow[];
}

export interface ParsedDataTransferFile {
  kind: 'data_transfer';
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  rows: DataTransferRow[];
}

export interface FileParseError {
  fileName: string;
  reason: string;
}

export interface BatchProgress {
  processed: number;
  total: number;
  currentBatch: number;
  totalBatches: number;
  currentFileName: string;
  isProcessing: boolean;
}

export interface FilterState {
  search: string;
  namaStaf: string;
  noCenter: string;
  hariTanggal: string;
  status: 'Semua' | FindingStatus;
}

export type SortField =
  | 'namaNasabah'
  | 'noCenter'
  | 'hariTanggal'
  | 'namaStaf'
  | 'status'
  | 'jumlahOs';

export type SortDirection = 'asc' | 'desc';

export interface SukarelaFilterState {
  search: string;
  namaStaf: string;
  noCenter: string;
  alasan: 'Semua' | SukarelaAutoStatus | '> Rp 150.000';
}

export type SukarelaSortField =
  | 'namaNasabah'
  | 'noCenter'
  | 'hariTanggal'
  | 'namaStaf'
  | 'totalDebet'
  | 'jumlahPengambilan'
  | 'alasan';

export type HariRayaStatusFilter =
  | 'Semua'
  | 'Tidak nabung hari raya'
  | 'Mengambil simpanan hari raya';

export type HariRayaSortField =
  | 'namaNasabah'
  | 'noCenter'
  | 'hariRayaBalance'
  | 'keteranganHariRaya'
  | 'namaStaf'
  | 'nominalDiambil';

export interface HariRayaFindingItem {
  id: string;
  fileId: string;
  fileName: string;
  noCenter: string;
  namaCenter: string;
  hariTanggal: string;
  namaStaf: string;
  kelompok: string;
  noId: string;
  namaNasabah: string;
  hariRayaBalance: number;
  hariRayaDept: number;
  hariRayaWithd: number;
  tidakNabung: boolean;
  mengambil: boolean;
  adaTransfer: boolean;
  keteranganHariRaya: string;
  keterangan: string;
}

export type CenterNolSortField =
  | 'namaStaf'
  | 'jumlahAnggota'
  | 'noCenter'
  | 'hariMinggon';

export interface CenterNolPendapatanItem {
  id: string;
  fileId: string;
  fileName: string;
  namaStaf: string;
  jumlahAnggota: number;
  noCenter: string;
  namaCenter: string;
  hariMinggon: string;
  hariTanggal: string;
}
