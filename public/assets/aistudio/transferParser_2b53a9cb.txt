import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import type { DataTransferRow, ParsedDataTransferFile } from '../types/report';
import {
  normalizeCenter,
  normalizeMemberId,
  normalizeName,
  parseAmount,
} from './formatters';

interface TransferColMapping {
  headerRowIdx: number;
  namaIdx: number;
  idIdx: number;
  centerIdx: number;
  kelompokIdx: number;
  cashIdx: number;
  tfIdx: number;
  keteranganIdx: number;
  staffIdx: number;
  score: number;
}

function cleanHeaderCell(val: unknown): string {
  return String(val ?? '')
    .toUpperCase()
    .replace(/[^A-Z0-9\s/.-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function findTransferHeaderMapping(rows: unknown[][]): TransferColMapping | null {
  let best: TransferColMapping | null = null;
  const maxScan = Math.min(rows.length, 25);

  for (let r = 0; r < maxScan; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    let namaIdx = -1;
    let idIdx = -1;
    let centerIdx = -1;
    let kelompokIdx = -1;
    let cashIdx = -1;
    let tfIdx = -1;
    let keteranganIdx = -1;
    let staffIdx = -1;

    for (let c = 0; c < row.length; c++) {
      const h = cleanHeaderCell(row[c]);
      if (!h) continue;

      if (
        namaIdx === -1 &&
        (/^(?:NAMA\s*(?:ANGGOTA|NASABAH|AGT)|NAMA|NASABAH|ANGGOTA)$/.test(h) ||
          (/NAMA/.test(h) && !/STAF|STAFF|CENTER|CABANG|FILE/.test(h)))
      ) {
        namaIdx = c;
      } else if (
        idIdx === -1 &&
        /^(?:ID|NO\.?\s*ID|ID\s*(?:ANGGOTA|NASABAH|AGT)|CLIENT\s*ID|NO\.?\s*AGT)$/.test(h)
      ) {
        idIdx = c;
      } else if (
        centerIdx === -1 &&
        /^(?:CENTER|NO\.?\s*CENTER|CTR|KD\.?\s*CENTER)$/.test(h)
      ) {
        centerIdx = c;
      } else if (
        kelompokIdx === -1 &&
        /^(?:KELOMPOK|KEL|KLMPK|GROUP|GRUP)$/.test(h)
      ) {
        kelompokIdx = c;
      } else if (
        cashIdx === -1 &&
        /NOMINAL\s*CASH|^CASH$|^TUNAI$/.test(h)
      ) {
        cashIdx = c;
      } else if (
        tfIdx === -1 &&
        /NOMINAL\s*(?:TF|TRANSFER)|^TF$|^TRANSFER$/.test(h)
      ) {
        tfIdx = c;
      } else if (
        keteranganIdx === -1 &&
        /^(?:KETERANGAN|KET|CATATAN|NOTES?)$/.test(h)
      ) {
        keteranganIdx = c;
      } else if (
        staffIdx === -1 &&
        /^(?:STAFF|STAF|NAMA\s*STAF|NAMA\s*STAFF|LOAN\s*OFFICER|LO|PETUGAS)$/.test(h)
      ) {
        staffIdx = c;
      }
    }

    let score = 0;
    if (namaIdx !== -1) score += 3;
    if (idIdx !== -1) score += 2;
    if (centerIdx !== -1) score += 2;
    if (tfIdx !== -1) score += 2;
    if (cashIdx !== -1) score += 1;
    if (kelompokIdx !== -1) score += 1;
    if (keteranganIdx !== -1) score += 1;
    if (staffIdx !== -1) score += 1;

    // Require at least Nama or ID plus one identifying Transfer column (Center/TF/Cash/ID)
    const hasIdentity = namaIdx !== -1 || idIdx !== -1;
    const hasTransferMarker =
      centerIdx !== -1 || tfIdx !== -1 || cashIdx !== -1 || (namaIdx !== -1 && idIdx !== -1);

    if (hasIdentity && hasTransferMarker && (!best || score > best.score)) {
      best = {
        headerRowIdx: r,
        namaIdx,
        idIdx,
        centerIdx,
        kelompokIdx,
        cashIdx,
        tfIdx,
        keteranganIdx,
        staffIdx,
        score,
      };
    }
  }

  return best;
}

function isSummaryOrHeaderRowText(textUpper: string): boolean {
  if (!textUpper) return true;
  if (
    /^(?:TOTAL|SUB\s*TOTAL|GRAND\s*TOTAL|JUMLAH|REKAP|REKAPITULASI|KETERANGAN|CATATAN)\b/.test(
      textUpper
    )
  ) {
    return true;
  }
  if (/TOTAL\s+(?:CASH|TF|TRANSFER|NOMINAL|KESELURUHAN|SEMUA)/.test(textUpper)) {
    return true;
  }
  return false;
}

function extractTransferRowsFromGrid(
  rows: unknown[][],
  mapping: TransferColMapping,
  fileName: string,
  fileId: string
): DataTransferRow[] {
  const out: DataTransferRow[] = [];

  for (let r = mapping.headerRowIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    const rawNama = mapping.namaIdx !== -1 ? String(row[mapping.namaIdx] ?? '').trim() : '';
    const rawId = mapping.idIdx !== -1 ? String(row[mapping.idIdx] ?? '').trim() : '';
    const rawCenter =
      mapping.centerIdx !== -1 ? String(row[mapping.centerIdx] ?? '').trim() : '';
    const rawKelompok =
      mapping.kelompokIdx !== -1 ? String(row[mapping.kelompokIdx] ?? '').trim() : '';
    const rawCash = mapping.cashIdx !== -1 ? String(row[mapping.cashIdx] ?? '').trim() : '';
    const rawTf = mapping.tfIdx !== -1 ? String(row[mapping.tfIdx] ?? '').trim() : '';
    const rawKet =
      mapping.keteranganIdx !== -1 ? String(row[mapping.keteranganIdx] ?? '').trim() : '';
    const rawStaff =
      mapping.staffIdx !== -1 ? String(row[mapping.staffIdx] ?? '').trim() : '';

    if (!rawNama && !rawId) continue;

    const combinedUpper = `${rawNama} ${rawId} ${rawCenter}`.toUpperCase().trim();
    if (isSummaryOrHeaderRowText(combinedUpper)) continue;
    if (/^(?:NAMA\s*(?:ANGGOTA|NASABAH)|CLIENT\s*ID|NO\.?\s*ID)$/i.test(rawNama)) continue;

    // Must contain alphabetic name or numeric ID
    if (rawNama && !/[A-Za-z]/.test(rawNama) && !rawId) continue;
    if (!rawNama && !/\d/.test(rawId)) continue;

    const noCenter = rawCenter ? rawCenter.replace(/\.0+$/, '').trim() : '-';
    const normCenter = noCenter && noCenter !== '-' ? normalizeCenter(noCenter) : '';
    const noId = rawId.replace(/\.0+$/, '').trim();
    const normId = normalizeMemberId(noId);
    const normName = normalizeName(rawNama);

    if (!normName && !normId) continue;

    out.push({
      fileId,
      fileName,
      noCenter: noCenter || '-',
      normCenter,
      noId,
      normId,
      namaNasabah: rawNama || noId,
      normName,
      kelompok: rawKelompok || '-',
      nominalCash: parseAmount(rawCash),
      nominalTf: parseAmount(rawTf),
      keterangan: rawKet,
      namaStaf: rawStaff || '-',
    });
  }

  return out;
}

export function parseDataTransferSpreadsheet(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): ParsedDataTransferFile {
  const workbook = XLSX.read(buffer, { type: 'array' });
  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('File spreadsheet Data Transfer tidak memiliki sheet yang dapat dibaca.');
  }

  let selectedRows: DataTransferRow[] | null = null;
  let foundHeaderInAnySheet = false;

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const grid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    if (!grid || grid.length === 0) continue;

    const mapping = findTransferHeaderMapping(grid);
    if (mapping) {
      foundHeaderInAnySheet = true;
      const extracted = extractTransferRowsFromGrid(grid, mapping, fileName, fileId);
      if (extracted.length > 0) {
        selectedRows = extracted;
        break;
      }
      if (!selectedRows) {
        selectedRows = extracted;
      }
    }
  }

  if (!foundHeaderInAnySheet || selectedRows === null) {
    throw new Error(
      'Header kolom Data Transfer (Nama Anggota, ID, Center, Nominal Cash/TF) tidak ditemukan pada file ini.'
    );
  }

  const uniqueCenters = Array.from(
    new Set(selectedRows.map((r) => r.noCenter).filter((c) => c && c !== '-'))
  );
  const uniqueStaffs = Array.from(
    new Set(selectedRows.map((r) => r.namaStaf).filter((s) => s && s !== '-'))
  );

  return {
    kind: 'data_transfer',
    fileId,
    fileName,
    noCenter:
      uniqueCenters.length === 1
        ? uniqueCenters[0]
        : uniqueCenters.length > 1
          ? `${uniqueCenters.length} Center`
          : '-',
    namaCenter: '',
    hariTanggal: '-',
    namaStaf:
      uniqueStaffs.length === 1
        ? uniqueStaffs[0]
        : uniqueStaffs.length > 1
          ? `${uniqueStaffs.length} Staf`
          : '-',
    rows: selectedRows,
  };
}

/**
 * Parse Data Transfer exported as PDF (e.g. table PDF with Nama, ID, Center, Nominal Cash/TF).
 */
export async function parseDataTransferPdf(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): Promise<ParsedDataTransferFile> {
  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(buffer),
    verbosity: 0,
  });

  const pdf = await loadingTask.promise;

  try {
    const allTokensByPage: Array<Array<{ str: string; x: number; xEnd: number; y: number }>> = [];

    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const textContent = await page.getTextContent();
      const pageTokens = textContent.items
        .filter(
          (
            item
          ): item is {
            str: string;
            dir: string;
            transform: number[];
            width: number;
            height: number;
            fontName: string;
            hasEOL: boolean;
          } => 'str' in item && Array.isArray((item as { transform?: unknown }).transform)
        )
        .map((item) => {
          const x = item.transform[4];
          const y = item.transform[5];
          const w = item.width || item.str.length * 3.5;
          return {
            str: item.str.replace(/\u00a0/g, ' ').trim(),
            x,
            xEnd: x + w,
            y,
          };
        })
        .filter((t) => t.str.length > 0);
      allTokensByPage.push(pageTokens);
      page.cleanup();
    }

    const totalTokens = allTokensByPage.reduce((sum, list) => sum + list.length, 0);
    if (totalTokens === 0) {
      throw new Error('PDF Data Transfer tidak memiliki lapisan teks.');
    }

    // Group tokens into Y rows and split into grid columns by X gaps
    const grid: string[][] = [];
    for (const pageTokens of allTokensByPage) {
      const sorted = [...pageTokens].sort((a, b) =>
        Math.abs(b.y - a.y) > 2.2 ? b.y - a.y : a.x - b.x
      );
      const rows: Array<{ y: number; items: typeof pageTokens }> = [];
      for (const tok of sorted) {
        const last = rows[rows.length - 1];
        if (last && Math.abs(last.y - tok.y) <= 2.6) {
          last.items.push(tok);
        } else {
          rows.push({ y: tok.y, items: [tok] });
        }
      }

      for (const r of rows) {
        const lineItems = r.items.sort((a, b) => a.x - b.x);
        const cells: string[] = [];
        let curCell = '';
        let prevEnd = -Infinity;
        for (const item of lineItems) {
          if (prevEnd !== -Infinity && item.x - prevEnd > 8) {
            cells.push(curCell.trim());
            curCell = item.str;
          } else {
            curCell = curCell ? `${curCell} ${item.str}` : item.str;
          }
          prevEnd = Math.max(prevEnd, item.xEnd);
        }
        if (curCell.trim()) cells.push(curCell.trim());
        if (cells.length > 0) grid.push(cells);
      }
    }

    const mapping = findTransferHeaderMapping(grid);
    if (!mapping) {
      throw new Error(
        'Struktur tabel Data Transfer (Nama Anggota, ID, Center, Nominal Cash/TF) tidak ditemukan pada PDF ini.'
      );
    }

    const extracted = extractTransferRowsFromGrid(grid, mapping, fileName, fileId);
    const uniqueCenters = Array.from(
      new Set(extracted.map((r) => r.noCenter).filter((c) => c && c !== '-'))
    );
    const uniqueStaffs = Array.from(
      new Set(extracted.map((r) => r.namaStaf).filter((s) => s && s !== '-'))
    );

    return {
      kind: 'data_transfer',
      fileId,
      fileName,
      noCenter:
        uniqueCenters.length === 1
          ? uniqueCenters[0]
          : uniqueCenters.length > 1
            ? `${uniqueCenters.length} Center`
            : '-',
      namaCenter: '',
      hariTanggal: '-',
      namaStaf:
        uniqueStaffs.length === 1
          ? uniqueStaffs[0]
          : uniqueStaffs.length > 1
            ? `${uniqueStaffs.length} Staf`
            : '-',
      rows: extracted,
    };
  } finally {
    await pdf.cleanup();
    await loadingTask.destroy();
  }
}
