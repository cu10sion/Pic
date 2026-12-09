import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';

export const COLUMN_COUNT_A_TO_V = 22; // Columns A (1) through V (22) in 1-based ExcelJS
export const DEFAULT_PIC_COLUMN_INDEX = 18; // 0-based index 18 = Column S
export const DEFAULT_MAX_RECORDS_PER_FILE = 50;

export const COLUMN_LETTERS_A_TO_V = Array.from({ length: COLUMN_COUNT_A_TO_V }, (_, i) =>
  String.fromCharCode(65 + i)
);

export type ZipStructureMode = 'pic-zips' | 'pic-folders' | 'flat';
export type SplitStrategyMode =
  | 'pendaftar-grouping'
  | 'by-pic-column'
  | 'equal-individuals'
  | 'sequential-batches';
export type EqualDistributionMethod = 'blocks-of-50' | 'equal-records';
export type FileNamingMode = 'sequential-prefix' | 'prefix-with-pic' | 'pic-default';

export interface PendaftarRule {
  id: string;
  pendaftarName: string;
  memberNamesText: string;
}

export const DEFAULT_PENDAFTAR_RULES: PendaftarRule[] = [
  { id: 'don', pendaftarName: 'Don', memberNamesText: 'Ashawina, Rafidah' },
  { id: 'nawal', pendaftarName: 'Nawal', memberNamesText: 'Zihan, Nasir' },
  { id: 'zarif', pendaftarName: 'Zarif', memberNamesText: 'Atiqah, Haslyn' },
];

export const DEFAULT_PENDAFTAR_SPLIT_NAMES = 'Liza';

export interface CellSnapshot {
  value: ExcelJS.CellValue;
  style: Partial<ExcelJS.Style>;
}

export interface RowHorizontalMerge {
  left: number; // 1-based column (1..22)
  right: number; // 1-based column (1..22)
}

export interface ParsedRow {
  sourceRowNumber: number; // 1-based Excel row number (e.g. Baris 2)
  sourceRecordNumber: number; // 1-based data record number (Bil 1, 2, 3...)
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
  cells: (CellSnapshot | null)[]; // length 22 (A..V)
  displayValues: string[]; // length 22 (A..V)
  horizontalMerges: RowHorizontalMerge[];
}

export interface ColumnSnapshot {
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  style?: Partial<ExcelJS.Style>;
}

export interface CellRangeRect {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export interface SheetAnalysis {
  sheetName: string;
  headerRows: ParsedRow[];
  dataRows: ParsedRow[];
  columnHeaders: string[];
  columns: ColumnSnapshot[];
  headerMerges: CellRangeRect[];
  worksheetProperties: Partial<ExcelJS.WorksheetProperties>;
  pageSetup: Partial<ExcelJS.PageSetup>;
  views: Partial<ExcelJS.WorksheetView>[];
  headerFooter: Partial<ExcelJS.HeaderFooter>;
  autoFilter?: ExcelJS.AutoFilter;
  themes?: unknown;
}

export interface WorkbookData {
  fileName: string;
  sheetNames: string[];
  workbook: ExcelJS.Workbook;
}

export interface SplitFileChunk {
  id: string;
  picDisplayName: string;
  safePicName: string;
  sourcePicLabel?: string;
  assignedPendaftarName?: string;
  pendaftarOrder?: number;
  sequenceOrder?: number;
  partNumber: number;
  totalParts: number;
  fileName: string;
  folderPath: string;
  recordCount: number;
  startRecordIndex: number; // 1-based within PIC
  endRecordIndex: number; // 1-based within PIC
  bilList: number[]; // Original data record numbers (Bil) in this file
  bilSummary: string; // Compact range string e.g. "1–3, 5, 8–10"
  excelRowSummary: string; // Compact Excel row numbers e.g. "2–4, 6, 9–11"
  rows: ParsedRow[];
  writePicToColumnIndex?: number; // Writes assignedPendaftarName/picDisplayName (e.g. Column V)
  writeSourcePicToColumnIndex?: number; // Writes sourcePicLabel/picDisplayName (e.g. Column S in equal-individuals)
}

export interface PicGroup {
  key: string;
  picDisplayName: string;
  safePicName: string;
  assignedPendaftarName?: string;
  isBlankPic: boolean;
  totalRecords: number;
  bilList: number[];
  bilSummary: string;
  excelRowSummary: string;
  breakdownNote?: string;
  chunks: SplitFileChunk[];
}

export interface BilAllocationEntry {
  bilNumber: number;
  excelRowNumber: number;
  colAValue: string;
  picDisplayName: string;
  sourcePicLabel?: string;
  pendaftarName?: string;
  isBlankPic: boolean;
  fileName: string;
  partNumber: number;
  totalParts: number;
  recordInFile: number;
}

export interface SplitSummary {
  totalRecords: number;
  totalPics: number;
  totalFiles: number;
  picsOverLimit: number;
  blankPicRecords: number;
  groups: PicGroup[];
  allocationLog: BilAllocationEntry[];
}

export const COL_INDEX_M = 12; // 0-based Column M (1-based: 13)
export const COL_INDEX_N = 13; // 0-based Column N (1-based: 14)
export const COL_INDEX_O = 14; // 0-based Column O (1-based: 15)
export const COL_INDEX_P = 15; // 0-based Column P (1-based: 16)
export const COL_INDEX_S = 18; // 0-based Column S (1-based: 19)
export const COL_INDEX_V = 21; // 0-based Column V (1-based: 22)

export interface RowTransformOptions {
  stripLeadingZerosColM: boolean;
  extractSeksyenColNToO: boolean;
  standardizeMPColumns: boolean;
  mpFontName: string;
  mpFontSize: number;
}

export const DEFAULT_ROW_TRANSFORM_OPTIONS: RowTransformOptions = {
  stripLeadingZerosColM: true,
  extractSeksyenColNToO: true,
  standardizeMPColumns: true,
  mpFontName: 'Calibri',
  mpFontSize: 11,
};

export const DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT = 48;

export interface SplitConfig {
  headerRowNumber: number; // 1-based, default 1
  picColumnIndex: number; // 0-based, default 18 (Column S)
  maxRecordsPerFile: number; // default 50
  caseInsensitivePic: boolean;
  zipStructureMode: ZipStructureMode;
  includeAllocationReport: boolean;
  splitStrategy: SplitStrategyMode;
  individualNamesText: string;
  equalDistributionMethod: EqualDistributionMethod;
  writeAssignedNameToPicColumn: boolean;
  pendaftarRules: PendaftarRule[];
  pendaftarSplitNamesText: string;
  pendaftarSplitFileCount: number; // default 48 (0 = ikut had rekod/fail biasa)
  pendaftarTargetColumnIndex: number; // default 21 (Column V)
  writePendaftarToTargetColumn: boolean;
  fileNamingMode: FileNamingMode;
  fileLabelPrefix: string;
  stripLeadingZerosColM: boolean;
  extractSeksyenColNToO: boolean;
  standardizeMPColumns: boolean;
  mpFontName: string;
  mpFontSize: number;
}

export function transformColumnMDisplay(rawDisplay: string): string {
  const trimmed = rawDisplay.trim();
  if (!trimmed) return rawDisplay;
  return trimmed.replace(/^0+(?=\d)/, '');
}

function isZeroPaddedNumFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, '').trim();
  return /^0{2,}$/.test(cleaned);
}

export function transformColumnsNAndO(
  rawColN: string,
  rawColO: string
): { newN: string; newO: string; cleanedN: boolean; filledO: boolean } {
  if (!rawColN || !rawColN.trim()) {
    return { newN: rawColN, newO: rawColO, cleanedN: false, filledO: false };
  }

  const seksyenRegex = /\bseksyen(?:\s*[-:]?\s*[a-z0-9]+(?:\/[a-z0-9]+)?)?/i;
  const match = seksyenRegex.exec(rawColN);
  if (!match) {
    return { newN: rawColN, newO: rawColO, cleanedN: false, filledO: false };
  }

  const matchedText = match[0]
    .replace(/^seksyen/i, 'SEKSYEN')
    .replace(/\s*[-:]\s*/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();

  const before = rawColN.slice(0, match.index);
  const after = rawColN.slice(match.index + match[0].length);
  const hasCommaJoin = /,\s*$/.test(before) && /^\s*,/.test(after);
  const afterHadLeadingComma = /^\s*,/.test(after);
  const beforeHadTrailingComma = /,\s*$/.test(before);

  const left = before.replace(/[\s,;\-]+$/g, '').trim();
  const right = after.replace(/^[\s,;\-]+/g, '').trim();

  let newN = '';
  if (left && right) {
    newN =
      hasCommaJoin || afterHadLeadingComma || beforeHadTrailingComma
        ? `${left}, ${right}`
        : `${left} ${right}`;
  } else {
    newN = left || right;
  }

  const colOTrimmed = (rawColO || '').trim();
  const colOAlreadyFilled = colOTrimmed !== '' && colOTrimmed !== '-';

  return {
    newN,
    newO: colOAlreadyFilled ? rawColO : matchedText,
    cleanedN: true,
    filledO: !colOAlreadyFilled,
  };
}

export function getTransformedRowDisplayValues(
  row: ParsedRow,
  options: RowTransformOptions,
  assignedPicColIndex?: number,
  assignedPicName?: string,
  sourcePicColIndex?: number,
  sourcePicName?: string
): string[] {
  const values = [...row.displayValues];

  if (
    sourcePicColIndex !== undefined &&
    sourcePicName !== undefined &&
    sourcePicColIndex >= 0 &&
    sourcePicColIndex < COLUMN_COUNT_A_TO_V
  ) {
    values[sourcePicColIndex] = sourcePicName;
  }

  if (
    assignedPicColIndex !== undefined &&
    assignedPicName !== undefined &&
    assignedPicColIndex >= 0 &&
    assignedPicColIndex < COLUMN_COUNT_A_TO_V
  ) {
    values[assignedPicColIndex] = assignedPicName;
  }

  if (options.stripLeadingZerosColM) {
    values[COL_INDEX_M] = transformColumnMDisplay(values[COL_INDEX_M] || '');
  }

  if (options.extractSeksyenColNToO) {
    const res = transformColumnsNAndO(values[COL_INDEX_N] || '', values[COL_INDEX_O] || '');
    if (res.cleanedN) {
      values[COL_INDEX_N] = res.newN;
    }
    if (res.filledO) {
      values[COL_INDEX_O] = res.newO;
    }
  }

  if (options.standardizeMPColumns) {
    for (let idx = COL_INDEX_M; idx <= COL_INDEX_P; idx++) {
      if (values[idx]) {
        values[idx] = values[idx].toUpperCase();
      }
    }
  }

  return values;
}

export function formatChunksFileRange(chunks: SplitFileChunk[]): string {
  if (chunks.length === 0) return '-';
  if (chunks.length === 1) return chunks[0].fileName;

  const parsed = chunks.map((c) => {
    const m = /^(.*?)(\d+)(\.[^.]+)$/.exec(c.fileName);
    return m ? { prefix: m[1], num: parseInt(m[2], 10), ext: m[3] } : null;
  });

  if (
    parsed.every((p) => p !== null) &&
    parsed.every((p) => p!.prefix === parsed[0]!.prefix && p!.ext === parsed[0]!.ext)
  ) {
    const prefix = parsed[0]!.prefix;
    const nums = parsed.map((p) => p!.num).sort((a, b) => a - b);
    const runs: Array<{ start: number; end: number }> = [];
    let start = nums[0];
    let end = nums[0];
    for (let i = 1; i < nums.length; i++) {
      if (nums[i] === end + 1) {
        end = nums[i];
      } else {
        runs.push({ start, end });
        start = nums[i];
        end = nums[i];
      }
    }
    runs.push({ start, end });

    if (runs.length === 1 && chunks.length > 3) {
      return `${prefix}${runs[0].start}${parsed[0]!.ext} – ${prefix}${runs[0].end}${parsed[0]!.ext}`;
    }
    if (runs.length > 1) {
      return runs
        .map((r) => (r.start === r.end ? `${prefix}${r.start}` : `${prefix}${r.start}–${prefix}${r.end}`))
        .join(', ');
    }
  }

  if (chunks.length <= 3) {
    return chunks.map((c) => c.fileName).join(', ');
  }
  return `${chunks[0].fileName} – ${chunks[chunks.length - 1].fileName}`;
}

export function formatGroupFileRange(group: PicGroup): string {
  return formatChunksFileRange(group.chunks);
}

export interface PendaftarBreakdownRow {
  pendaftarName: string;
  memberPicsSummary: string;
  fileCount: number;
  recordCount: number;
  fileRange: string;
  bilSummary: string;
}

export interface PicBreakdownSummaryRow {
  sourcePicName: string;
  assignedPendaftarSummary: string;
  fileCount: number;
  recordCount: number;
  fileRange: string;
  bilSummary: string;
}

export interface PicToPendaftarRow {
  sourcePicName: string;
  pendaftarName: string;
  fileCount: number;
  recordCount: number;
  fileRange: string;
  bilSummary: string;
}

export interface PicAndPendaftarBreakdown {
  hasDistinctSourcePics: boolean;
  pendaftarRows: PendaftarBreakdownRow[];
  picRows: PicBreakdownSummaryRow[];
  picToPendaftarRows: PicToPendaftarRow[];
}

export function buildPicAndPendaftarBreakdown(summary: SplitSummary): PicAndPendaftarBreakdown {
  const orderedEntries: Array<{
    pendaftarName: string;
    pendaftarOrder: number;
    sourcePicName: string;
    chunk: SplitFileChunk;
    order: number;
  }> = [];

  let fallbackSeq = 0;
  for (const group of summary.groups) {
    for (const chunk of group.chunks) {
      const pendaftarName = (
        chunk.assignedPendaftarName ||
        group.assignedPendaftarName ||
        group.picDisplayName
      ).trim();
      const sourcePicName = (chunk.sourcePicLabel || group.picDisplayName).trim();
      orderedEntries.push({
        pendaftarName,
        pendaftarOrder:
          chunk.pendaftarOrder !== undefined ? chunk.pendaftarOrder : fallbackSeq,
        sourcePicName,
        chunk,
        order: chunk.sequenceOrder !== undefined ? chunk.sequenceOrder : fallbackSeq,
      });
      fallbackSeq += 1;
    }
  }
  orderedEntries.sort((a, b) => a.order - b.order);

  const hasDistinctSourcePics = orderedEntries.some(
    (item) => item.sourcePicName !== item.pendaftarName
  );

  const pendaftarMap = new Map<
    string,
    {
      pendaftarName: string;
      minOrder: number;
      chunks: SplitFileChunk[];
      sourceStats: Map<string, { files: number; records: number }>;
    }
  >();

  const picMap = new Map<
    string,
    {
      sourcePicName: string;
      chunks: SplitFileChunk[];
      pendaftarStats: Map<string, { files: number; records: number }>;
    }
  >();

  const pairMap = new Map<
    string,
    {
      sourcePicName: string;
      pendaftarName: string;
      chunks: SplitFileChunk[];
    }
  >();

  for (const item of orderedEntries) {
    let pendEntry = pendaftarMap.get(item.pendaftarName);
    if (!pendEntry) {
      pendEntry = {
        pendaftarName: item.pendaftarName,
        minOrder: item.pendaftarOrder,
        chunks: [],
        sourceStats: new Map(),
      };
      pendaftarMap.set(item.pendaftarName, pendEntry);
    } else if (item.pendaftarOrder < pendEntry.minOrder) {
      pendEntry.minOrder = item.pendaftarOrder;
    }
    pendEntry.chunks.push(item.chunk);
    const sStat = pendEntry.sourceStats.get(item.sourcePicName) || { files: 0, records: 0 };
    sStat.files += 1;
    sStat.records += item.chunk.recordCount;
    pendEntry.sourceStats.set(item.sourcePicName, sStat);

    let picEntry = picMap.get(item.sourcePicName);
    if (!picEntry) {
      picEntry = {
        sourcePicName: item.sourcePicName,
        chunks: [],
        pendaftarStats: new Map(),
      };
      picMap.set(item.sourcePicName, picEntry);
    }
    picEntry.chunks.push(item.chunk);
    const pStat = picEntry.pendaftarStats.get(item.pendaftarName) || { files: 0, records: 0 };
    pStat.files += 1;
    pStat.records += item.chunk.recordCount;
    picEntry.pendaftarStats.set(item.pendaftarName, pStat);

    const pairKey = `${item.sourcePicName}|||${item.pendaftarName}`;
    let pairEntry = pairMap.get(pairKey);
    if (!pairEntry) {
      pairEntry = {
        sourcePicName: item.sourcePicName,
        pendaftarName: item.pendaftarName,
        chunks: [],
      };
      pairMap.set(pairKey, pairEntry);
    }
    pairEntry.chunks.push(item.chunk);
  }

  const pendaftarRows: PendaftarBreakdownRow[] = Array.from(pendaftarMap.values())
    .sort((a, b) => a.minOrder - b.minOrder)
    .map((entry) => {
      const memberPicsSummary = Array.from(entry.sourceStats.entries())
        .map(([src, stats]) => `${src}: ${stats.records} (${stats.files} fail)`)
        .join(' · ');
      const allBils = entry.chunks.flatMap((c) => c.bilList);
      const totalData = entry.chunks.reduce((sum, c) => sum + c.recordCount, 0);

      return {
        pendaftarName: entry.pendaftarName,
        memberPicsSummary,
        fileCount: entry.chunks.length,
        recordCount: totalData,
        fileRange: formatChunksFileRange(entry.chunks),
        bilSummary: formatNumberRanges(allBils),
      };
    });

  const picRows: PicBreakdownSummaryRow[] = Array.from(picMap.values()).map((entry) => {
    const pendaftarEntries = Array.from(entry.pendaftarStats.entries());
    const assignedPendaftarSummary =
      pendaftarEntries.length === 1
        ? pendaftarEntries[0][0]
        : pendaftarEntries
            .map(([name, st]) => `${name} (${st.files} fail / ${st.records} data)`)
            .join(', ');

    const allBils = entry.chunks.flatMap((c) => c.bilList);
    const totalData = entry.chunks.reduce((sum, c) => sum + c.recordCount, 0);

    return {
      sourcePicName: entry.sourcePicName,
      assignedPendaftarSummary,
      fileCount: entry.chunks.length,
      recordCount: totalData,
      fileRange: formatChunksFileRange(entry.chunks),
      bilSummary: formatNumberRanges(allBils),
    };
  });

  const picToPendaftarRows: PicToPendaftarRow[] = Array.from(pairMap.values()).map((entry) => {
    const allBils = entry.chunks.flatMap((c) => c.bilList);
    const totalData = entry.chunks.reduce((sum, c) => sum + c.recordCount, 0);
    return {
      sourcePicName: entry.sourcePicName,
      pendaftarName: entry.pendaftarName,
      fileCount: entry.chunks.length,
      recordCount: totalData,
      fileRange: formatChunksFileRange(entry.chunks),
      bilSummary: formatNumberRanges(allBils),
    };
  });

  return {
    hasDistinctSourcePics,
    pendaftarRows,
    picRows,
    picToPendaftarRows,
  };
}

export function parseIndividualNames(text: string): string[] {
  const rawParts = text
    .split(/[\n,;]+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0);

  const seen = new Set<string>();
  const unique: string[] = [];
  for (const name of rawParts) {
    const key = name.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      unique.push(name);
    }
  }
  return unique;
}

export function extractUniquePicsFromSheet(
  analysis: SheetAnalysis,
  picColumnIndex: number,
  caseInsensitive: boolean
): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const row of analysis.dataRows) {
    const val = (row.displayValues[picColumnIndex] || '').trim();
    if (!val) continue;
    const key = caseInsensitive ? val.toLowerCase() : val;
    if (!seen.has(key)) {
      seen.add(key);
      result.push(val);
    }
  }
  return result;
}

export function formatNumberRanges(numbers: number[]): string {
  if (numbers.length === 0) return '-';
  const sorted = [...numbers].sort((a, b) => a - b);
  const ranges: string[] = [];
  let start = sorted[0];
  let end = sorted[0];

  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === end + 1) {
      end = sorted[i];
    } else {
      ranges.push(start === end ? `${start}` : `${start}–${end}`);
      start = sorted[i];
      end = sorted[i];
    }
  }
  ranges.push(start === end ? `${start}` : `${start}–${end}`);
  return ranges.join(', ');
}

function deepClone<T>(value: T): T {
  if (value === null || value === undefined) return value;
  if (value instanceof Date) return new Date(value.getTime()) as unknown as T;
  if (Array.isArray(value)) {
    return value.map((item) => deepClone(item)) as unknown as T;
  }
  if (typeof value === 'object') {
    const result: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        result[k] = deepClone(v);
      }
    }
    return result as T;
  }
  return value;
}

function formatDateDisplay(d: Date): string {
  const day = String(d.getUTCDate()).padStart(2, '0');
  const month = String(d.getUTCMonth() + 1).padStart(2, '0');
  const year = d.getUTCFullYear();
  return `${day}/${month}/${year}`;
}

function cloneCellValueForExport(value: ExcelJS.CellValue): ExcelJS.CellValue {
  if (value === null || value === undefined) return null;
  if (value instanceof Date) return new Date(value.getTime());

  if (typeof value === 'object') {
    const obj = value as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      if (obj.result !== undefined) {
        return cloneCellValueForExport(obj.result as ExcelJS.CellValue);
      }
      return null;
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      return {
        richText: obj.richText.map((part: Record<string, unknown>) => ({
          text: String(part.text ?? ''),
          font: part.font ? deepClone(part.font as Partial<ExcelJS.Font>) : undefined,
        })),
      };
    }
    if ('hyperlink' in obj && 'text' in obj) {
      return {
        text: String(obj.text ?? ''),
        hyperlink: String(obj.hyperlink ?? ''),
        tooltip: obj.tooltip ? String(obj.tooltip) : undefined,
      };
    }
    return deepClone(value);
  }

  return value;
}

function extractDisplayText(cell: ExcelJS.Cell | undefined): string {
  if (!cell) return '';
  const val = cell.value;
  if (val === null || val === undefined) return '';

  if (val instanceof Date) {
    return formatDateDisplay(val);
  }

  if (typeof val === 'object') {
    const obj = val as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      const res = obj.result;
      if (res === null || res === undefined) return '';
      if (res instanceof Date) return formatDateDisplay(res);
      if (typeof res === 'object' && 'error' in (res as Record<string, unknown>)) {
        return String((res as Record<string, unknown>).error ?? '');
      }
      return String(res);
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      return obj.richText.map((part: Record<string, unknown>) => String(part.text ?? '')).join('');
    }
    if ('hyperlink' in obj) {
      return String(obj.text ?? obj.hyperlink ?? '');
    }
    if ('error' in obj) {
      return String(obj.error ?? '');
    }
    return '';
  }

  return String(val);
}

function parseA1Range(rangeStr: string): CellRangeRect | null {
  const match = rangeStr.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!match) return null;
  const colToNum = (letters: string) => {
    let n = 0;
    const upper = letters.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
      n = n * 26 + (upper.charCodeAt(i) - 64);
    }
    return n;
  };
  return {
    left: colToNum(match[1]),
    top: parseInt(match[2], 10),
    right: colToNum(match[3]),
    bottom: parseInt(match[4], 10),
  };
}

export function sanitizeFileNamePart(name: string): string {
  const cleaned = name
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');

  if (!cleaned) return 'Tiada_PIC';
  return cleaned.slice(0, 80);
}

export async function readExcelFile(file: File): Promise<WorkbookData> {
  const buffer = await file.arrayBuffer();
  const ext = file.name.split('.').pop()?.toLowerCase() || '';

  const workbook = new ExcelJS.Workbook();

  if (ext === 'xlsx' || ext === 'xlsm') {
    await workbook.xlsx.load(buffer);
  } else {
    const legacyWb = XLSX.read(buffer, {
      type: 'array',
      cellDates: true,
      cellNF: true,
      cellStyles: true,
    });
    if (!legacyWb.SheetNames || legacyWb.SheetNames.length === 0) {
      throw new Error('Fail tidak mengandungi sebarang helaian (sheet).');
    }
    const convertedBuffer = XLSX.write(legacyWb, {
      bookType: 'xlsx',
      type: 'array',
      cellDates: true,
    });
    await workbook.xlsx.load(convertedBuffer);
  }

  const sheetNames = workbook.worksheets.map((ws) => ws.name);
  if (sheetNames.length === 0) {
    throw new Error('Fail Excel tidak mengandungi sebarang helaian (sheet).');
  }

  return {
    fileName: file.name,
    sheetNames,
    workbook,
  };
}

export function analyzeSheet(
  workbook: ExcelJS.Workbook,
  sheetName: string,
  headerRowNumber: number
): SheetAnalysis {
  const ws = workbook.getWorksheet(sheetName);
  if (!ws) {
    throw new Error(`Helaian "${sheetName}" tidak dijumpai.`);
  }

  const totalSheetRows = Math.max(ws.rowCount, ws.actualRowCount);
  const clampedHeaderRow = Math.max(1, Math.min(headerRowNumber, Math.max(1, totalSheetRows)));

  const rawMerges: string[] = Array.isArray((ws.model as { merges?: string[] }).merges)
    ? ((ws.model as { merges?: string[] }).merges as string[])
    : [];

  const headerMerges: CellRangeRect[] = [];
  const rowHorizontalMergesMap = new Map<number, RowHorizontalMerge[]>();

  for (const mergeStr of rawMerges) {
    const rect = parseA1Range(mergeStr);
    if (!rect) continue;
    if (rect.left >= 1 && rect.right <= COLUMN_COUNT_A_TO_V) {
      if (rect.bottom <= clampedHeaderRow) {
        headerMerges.push(rect);
      } else if (rect.top > clampedHeaderRow && rect.top === rect.bottom) {
        const list = rowHorizontalMergesMap.get(rect.top) || [];
        list.push({ left: rect.left, right: rect.right });
        rowHorizontalMergesMap.set(rect.top, list);
      }
    }
  }

  const readRow = (r: number, recordNum: number): ParsedRow => {
    const row = ws.getRow(r);
    const cells: (CellSnapshot | null)[] = [];
    const displayValues: string[] = [];

    for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
      const cell = row.getCell(c);
      const exportedValue = cloneCellValueForExport(cell.value);
      const style = cell.style ? deepClone(cell.style) : {};
      const hasStyle = Object.keys(style).length > 0;

      if (exportedValue === null && !hasStyle) {
        cells.push(null);
      } else {
        cells.push({
          value: exportedValue,
          style,
        });
      }
      displayValues.push(extractDisplayText(cell));
    }

    return {
      sourceRowNumber: r,
      sourceRecordNumber: recordNum,
      height: row.height,
      hidden: row.hidden,
      outlineLevel: row.outlineLevel,
      cells,
      displayValues,
      horizontalMerges: rowHorizontalMergesMap.get(r) || [],
    };
  };

  const headerRows: ParsedRow[] = [];
  for (let r = 1; r <= clampedHeaderRow; r++) {
    headerRows.push(readRow(r, 0));
  }

  const primaryHeaderRow = headerRows[headerRows.length - 1];
  const columnHeaders = COLUMN_LETTERS_A_TO_V.map((col, idx) => {
    const val = primaryHeaderRow?.displayValues[idx]?.trim();
    return val ? val : `Kolum ${col}`;
  });

  const dataRows: ParsedRow[] = [];
  let dataSeq = 1;
  for (let r = clampedHeaderRow + 1; r <= totalSheetRows; r++) {
    const parsed = readRow(r, dataSeq);
    const hasContent = parsed.displayValues.some((v) => v.trim() !== '');
    if (hasContent) {
      dataRows.push(parsed);
      dataSeq += 1;
    }
  }

  const columns: ColumnSnapshot[] = COLUMN_LETTERS_A_TO_V.map((_, idx) => {
    const col = ws.getColumn(idx + 1);
    const fallbackWidth = Math.max(12, Math.min(40, (columnHeaders[idx] || '').length + 4));
    return {
      width: col.width || fallbackWidth,
      hidden: col.hidden,
      outlineLevel: col.outlineLevel,
      style: col.style ? deepClone(col.style) : undefined,
    };
  });

  const themes = (workbook as unknown as { _themes?: unknown })._themes
    ? deepClone((workbook as unknown as { _themes?: unknown })._themes)
    : undefined;

  return {
    sheetName,
    headerRows,
    dataRows,
    columnHeaders,
    columns,
    headerMerges,
    worksheetProperties: ws.properties ? deepClone(ws.properties) : {},
    pageSetup: ws.pageSetup ? deepClone(ws.pageSetup) : {},
    views: ws.views ? deepClone(ws.views) : [],
    headerFooter: ws.headerFooter ? deepClone(ws.headerFooter) : {},
    autoFilter: ws.autoFilter ? deepClone(ws.autoFilter) : undefined,
    themes,
  };
}

function buildGroupFromSlices(
  key: string,
  picDisplayName: string,
  uniqueSafeName: string,
  isBlankPic: boolean,
  rowSlices: ParsedRow[][],
  zipStructureMode: ZipStructureMode,
  writePicToColumnIndex: number | undefined,
  allocationLog: BilAllocationEntry[]
): PicGroup {
  const totalParts = rowSlices.length;
  const padWidth = totalParts >= 10 ? String(totalParts).length : 1;
  const chunks: SplitFileChunk[] = [];
  let cumulativeIndex = 0;
  const allRows: ParsedRow[] = [];

  for (let partIdx = 0; partIdx < totalParts; partIdx++) {
    const sliceRows = rowSlices[partIdx];
    const partNumber = partIdx + 1;
    const partLabel = String(partNumber).padStart(padWidth, '0');
    const fileName =
      totalParts === 1
        ? `${uniqueSafeName}.xlsx`
        : `${uniqueSafeName}_Fail_${partLabel}.xlsx`;

    const bilList = sliceRows.map((r) => r.sourceRecordNumber);
    const excelRowList = sliceRows.map((r) => r.sourceRowNumber);
    const startRecordIndex = cumulativeIndex + 1;
    const endRecordIndex = cumulativeIndex + sliceRows.length;
    cumulativeIndex = endRecordIndex;

    for (let i = 0; i < sliceRows.length; i++) {
      const row = sliceRows[i];
      allRows.push(row);
      allocationLog.push({
        bilNumber: row.sourceRecordNumber,
        excelRowNumber: row.sourceRowNumber,
        colAValue: row.displayValues[0] || '',
        picDisplayName,
        sourcePicLabel: picDisplayName,
        pendaftarName: picDisplayName,
        isBlankPic,
        fileName,
        partNumber,
        totalParts,
        recordInFile: i + 1,
      });
    }

    chunks.push({
      id: `${key}__part_${partNumber}`,
      picDisplayName,
      safePicName: uniqueSafeName,
      partNumber,
      totalParts,
      fileName,
      folderPath:
        zipStructureMode === 'pic-zips'
          ? `${uniqueSafeName}.zip/${fileName}`
          : zipStructureMode === 'pic-folders'
          ? `${uniqueSafeName}/${fileName}`
          : fileName,
      recordCount: sliceRows.length,
      startRecordIndex,
      endRecordIndex,
      bilList,
      bilSummary: formatNumberRanges(bilList),
      excelRowSummary: formatNumberRanges(excelRowList),
      rows: sliceRows,
      writePicToColumnIndex,
    });
  }

  const groupBilList = allRows.map((r) => r.sourceRecordNumber);
  const groupExcelRows = allRows.map((r) => r.sourceRowNumber);

  return {
    key,
    picDisplayName,
    safePicName: uniqueSafeName,
    isBlankPic,
    totalRecords: allRows.length,
    bilList: groupBilList,
    bilSummary: formatNumberRanges(groupBilList),
    excelRowSummary: formatNumberRanges(groupExcelRows),
    chunks,
  };
}

function expandNameWithAliases(name: string): string[] {
  const clean = name.trim();
  if (!clean) return [];
  const lower = clean.toLowerCase();
  if (lower === 'ashawina') return ['Ashawina', 'Ashwina'];
  if (lower === 'ashwina') return ['Ashwina', 'Ashawina'];
  return [clean];
}

function matchPicNameList(rawPic: string, candidateNames: string[]): boolean {
  const trimmed = rawPic.trim();
  if (!trimmed || candidateNames.length === 0) return false;
  const lower = trimmed.toLowerCase();

  for (const baseCand of candidateNames) {
    for (const cand of expandNameWithAliases(baseCand)) {
      const candClean = cand.trim().toLowerCase();
      if (!candClean) continue;
      if (lower === candClean) return true;
      const escaped = candClean.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const rx = new RegExp(`(?:^|[^a-z])${escaped}(?:$|[^a-z])`, 'i');
      if (rx.test(trimmed)) return true;
    }
  }
  return false;
}

export function sheetHasPendaftarMembers(
  analysis: SheetAnalysis,
  picColumnIndex: number,
  rules: PendaftarRule[],
  splitNamesText: string
): boolean {
  const allNames = [
    ...rules.flatMap((r) => parseIndividualNames(r.memberNamesText)),
    ...parseIndividualNames(splitNamesText),
  ];
  if (allNames.length === 0) return false;
  for (const row of analysis.dataRows) {
    const rawVal = row.displayValues[picColumnIndex] || '';
    if (matchPicNameList(rawVal, allNames)) return true;
  }
  return false;
}

export function detectPendaftarPicColumnIndex(
  analysis: SheetAnalysis,
  preferredColIndex: number,
  rules: PendaftarRule[],
  splitNamesText: string
): { columnIndex: number; found: boolean } {
  const allNames = [
    ...rules.flatMap((r) => parseIndividualNames(r.memberNamesText)),
    ...parseIndividualNames(splitNamesText),
  ];
  if (allNames.length === 0) {
    return { columnIndex: preferredColIndex, found: false };
  }

  const countMatchesInCol = (colIdx: number): number => {
    let matches = 0;
    for (const row of analysis.dataRows) {
      const rawVal = row.displayValues[colIdx] || '';
      if (rawVal && matchPicNameList(rawVal, allNames)) {
        matches += 1;
      }
    }
    return matches;
  };

  if (countMatchesInCol(preferredColIndex) > 0) {
    return { columnIndex: preferredColIndex, found: true };
  }

  let bestCol = preferredColIndex;
  let bestCount = 0;
  for (let colIdx = 0; colIdx < COLUMN_COUNT_A_TO_V; colIdx++) {
    if (colIdx === preferredColIndex) continue;
    const count = countMatchesInCol(colIdx);
    if (count > bestCount) {
      bestCount = count;
      bestCol = colIdx;
    }
  }

  return { columnIndex: bestCol, found: bestCount > 0 };
}

function sliceRowsToExactFileCount(
  rows: ParsedRow[],
  targetFileCount: number,
  maxPerFile: number
): ParsedRow[][] {
  const total = rows.length;
  if (total === 0) return [];
  if (targetFileCount <= 0) {
    const slices: ParsedRow[][] = [];
    for (let i = 0; i < total; i += maxPerFile) {
      slices.push(rows.slice(i, i + maxPerFile));
    }
    return slices;
  }

  const count = Math.min(total, targetFileCount);
  if (Math.ceil(total / maxPerFile) === count) {
    const slices: ParsedRow[][] = [];
    for (let i = 0; i < total; i += maxPerFile) {
      slices.push(rows.slice(i, i + maxPerFile));
    }
    return slices;
  }

  const base = Math.floor(total / count);
  const extra = total % count;
  const slices: ParsedRow[][] = [];
  let cursor = 0;
  for (let i = 0; i < count; i++) {
    const take = base + (i < extra ? 1 : 0);
    if (take > 0) {
      slices.push(rows.slice(cursor, cursor + take));
      cursor += take;
    }
  }
  return slices;
}

interface ChunkDraftWithPendaftar {
  sourcePicLabel: string;
  assignedPendaftarName?: string;
  pendaftarOrder?: number;
  rows: ParsedRow[];
  sequenceOrder: number;
}

function buildGroupFromChunkDrafts(
  key: string,
  picDisplayName: string,
  uniqueSafeName: string,
  isBlankPic: boolean,
  drafts: ChunkDraftWithPendaftar[],
  zipStructureMode: ZipStructureMode,
  writePicToColumnIndex: number | undefined,
  allocationLog: BilAllocationEntry[],
  assignedPendaftarSummary?: string,
  writeSourcePicToColumnIndex?: number
): PicGroup {
  const totalParts = drafts.length;
  const padWidth = totalParts >= 10 ? String(totalParts).length : 1;
  const chunks: SplitFileChunk[] = [];
  let cumulativeIndex = 0;
  const allRows: ParsedRow[] = [];

  for (let partIdx = 0; partIdx < totalParts; partIdx++) {
    const draft = drafts[partIdx];
    const sliceRows = draft.rows;
    const partNumber = partIdx + 1;
    const partLabel = String(partNumber).padStart(padWidth, '0');
    const fileName =
      totalParts === 1
        ? `${uniqueSafeName}.xlsx`
        : `${uniqueSafeName}_Fail_${partLabel}.xlsx`;

    const bilList = sliceRows.map((r) => r.sourceRecordNumber);
    const excelRowList = sliceRows.map((r) => r.sourceRowNumber);
    const startRecordIndex = cumulativeIndex + 1;
    const endRecordIndex = cumulativeIndex + sliceRows.length;
    cumulativeIndex = endRecordIndex;

    const pendaftarLabel = draft.assignedPendaftarName || picDisplayName;
    const sourcePicLabel = draft.sourcePicLabel || picDisplayName;

    for (let i = 0; i < sliceRows.length; i++) {
      const row = sliceRows[i];
      allRows.push(row);
      allocationLog.push({
        bilNumber: row.sourceRecordNumber,
        excelRowNumber: row.sourceRowNumber,
        colAValue: row.displayValues[0] || '',
        picDisplayName: pendaftarLabel,
        sourcePicLabel,
        pendaftarName: draft.assignedPendaftarName,
        isBlankPic,
        fileName,
        partNumber,
        totalParts,
        recordInFile: i + 1,
      });
    }

    const safePendaftar = draft.assignedPendaftarName
      ? sanitizeFileNamePart(draft.assignedPendaftarName)
      : undefined;

    chunks.push({
      id: `${key}__part_${partNumber}`,
      picDisplayName,
      safePicName: uniqueSafeName,
      sourcePicLabel,
      assignedPendaftarName: draft.assignedPendaftarName,
      pendaftarOrder: draft.pendaftarOrder,
      sequenceOrder: draft.sequenceOrder,
      partNumber,
      totalParts,
      fileName,
      folderPath: safePendaftar
        ? zipStructureMode === 'pic-zips'
          ? `${safePendaftar}.zip/${uniqueSafeName}/${fileName}`
          : zipStructureMode === 'pic-folders'
          ? `${safePendaftar}/${uniqueSafeName}/${fileName}`
          : fileName
        : zipStructureMode === 'pic-zips'
        ? `${uniqueSafeName}.zip/${fileName}`
        : zipStructureMode === 'pic-folders'
        ? `${uniqueSafeName}/${fileName}`
        : fileName,
      recordCount: sliceRows.length,
      startRecordIndex,
      endRecordIndex,
      bilList,
      bilSummary: formatNumberRanges(bilList),
      excelRowSummary: formatNumberRanges(excelRowList),
      rows: sliceRows,
      writePicToColumnIndex: draft.assignedPendaftarName ? writePicToColumnIndex : undefined,
      writeSourcePicToColumnIndex,
    });
  }

  const groupBilList = allRows.map((r) => r.sourceRecordNumber);
  const groupExcelRows = allRows.map((r) => r.sourceRowNumber);

  return {
    key,
    picDisplayName,
    safePicName: uniqueSafeName,
    assignedPendaftarName: assignedPendaftarSummary,
    isBlankPic,
    totalRecords: allRows.length,
    bilList: groupBilList,
    bilSummary: formatNumberRanges(groupBilList),
    excelRowSummary: formatNumberRanges(groupExcelRows),
    chunks,
  };
}

export function groupAndSplitRecords(
  analysis: SheetAnalysis,
  config: SplitConfig
): SplitSummary {
  const maxPerFile = Math.max(1, Math.floor(config.maxRecordsPerFile || DEFAULT_MAX_RECORDS_PER_FILE));
  const picCol = Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.picColumnIndex));
  const allocationLog: BilAllocationEntry[] = [];

  if (config.splitStrategy === 'pendaftar-grouping') {
    const activeRules = (config.pendaftarRules || []).filter(
      (r) => r.pendaftarName.trim() !== ''
    );
    const parsedBuckets = activeRules.map((rule, ruleIdx) => {
      const memberNames = parseIndividualNames(rule.memberNamesText);
      return {
        id: rule.id,
        pendaftarOrder: ruleIdx,
        pendaftarName: rule.pendaftarName.trim(),
        memberSlots: memberNames.map((m) => ({
          label: m,
          rows: [] as ParsedRow[],
        })),
      };
    });

    const splitPoolNames = parseIndividualNames(config.pendaftarSplitNamesText || '');
    const splitPoolRows: ParsedRow[] = [];

    const unmappedMap = new Map<
      string,
      { key: string; picDisplayName: string; isBlankPic: boolean; rows: ParsedRow[] }
    >();
    let blankPicRecords = 0;

    for (const row of analysis.dataRows) {
      const rawValue = (row.displayValues[picCol] || '').trim();
      if (rawValue && matchPicNameList(rawValue, splitPoolNames)) {
        splitPoolRows.push(row);
        continue;
      }

      let matchedSlot: { label: string; rows: ParsedRow[] } | undefined;
      if (rawValue) {
        for (const bucket of parsedBuckets) {
          const found = bucket.memberSlots.find((slot) =>
            matchPicNameList(rawValue, [slot.label])
          );
          if (found) {
            matchedSlot = found;
            break;
          }
        }
      }

      if (matchedSlot) {
        matchedSlot.rows.push(row);
        continue;
      }

      const isBlank = rawValue === '';
      if (isBlank) blankPicRecords += 1;
      const displayName = isBlank ? '(Tiada PIC)' : rawValue;
      const key = isBlank
        ? '__BLANK_PIC__'
        : config.caseInsensitivePic
        ? rawValue.toLowerCase()
        : rawValue;

      const existing = unmappedMap.get(key);
      if (existing) {
        existing.rows.push(row);
      } else {
        unmappedMap.set(key, {
          key,
          picDisplayName: displayName,
          isBlankPic: isBlank,
          rows: [row],
        });
      }
    }

    const usedSafeNames = new Map<string, number>();
    const targetWriteCol = config.writePendaftarToTargetColumn
      ? Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.pendaftarTargetColumnIndex))
      : undefined;

    const groups: PicGroup[] = [];
    let seqOrder = 0;

    // Build per-PIC groups strictly in order:
    // Ashawina -> Rafidah -> Zihan -> Nasir -> Atiqah -> Haslyn -> Liza
    for (const bucket of parsedBuckets) {
      for (const slot of bucket.memberSlots) {
        if (slot.rows.length === 0) continue;

        const baseSafe = sanitizeFileNamePart(slot.label);
        const seenCount = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
        usedSafeNames.set(baseSafe.toLowerCase(), seenCount + 1);
        const uniqueSafeName = seenCount === 0 ? baseSafe : `${baseSafe}_${seenCount + 1}`;

        const drafts: ChunkDraftWithPendaftar[] = [];
        for (let j = 0; j < slot.rows.length; j += maxPerFile) {
          drafts.push({
            sourcePicLabel: slot.label,
            assignedPendaftarName: bucket.pendaftarName,
            pendaftarOrder: bucket.pendaftarOrder,
            rows: slot.rows.slice(j, j + maxPerFile),
            sequenceOrder: seqOrder++,
          });
        }

        const grp = buildGroupFromChunkDrafts(
          `pic_${bucket.id}_${slot.label}`,
          slot.label,
          uniqueSafeName,
          false,
          drafts,
          config.zipStructureMode,
          targetWriteCol,
          allocationLog,
          bucket.pendaftarName
        );
        grp.breakdownNote = `Pendaftar: ${bucket.pendaftarName}`;
        groups.push(grp);
      }
    }

    // Split Liza (or splitPoolRows) into configured exact file count (default 48)
    // and distribute files equally across all Pendaftar (e.g. 16 files each)
    const targetSplitFiles =
      typeof config.pendaftarSplitFileCount === 'number'
        ? config.pendaftarSplitFileCount
        : DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT;
    const splitSlices = sliceRowsToExactFileCount(splitPoolRows, targetSplitFiles, maxPerFile);
    const splitLabel = splitPoolNames.length > 0 ? splitPoolNames.join('/') : 'Agihan';
    const bucketCount = parsedBuckets.length;

    if (splitSlices.length > 0) {
      const baseSafe = sanitizeFileNamePart(splitLabel);
      const seenCount = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
      usedSafeNames.set(baseSafe.toLowerCase(), seenCount + 1);
      const uniqueSafeName = seenCount === 0 ? baseSafe : `${baseSafe}_${seenCount + 1}`;

      const lizaDrafts: ChunkDraftWithPendaftar[] = [];
      const lizaNoteParts: string[] = [];

      if (bucketCount > 0) {
        const baseFiles = Math.floor(splitSlices.length / bucketCount);
        const extraFiles = splitSlices.length % bucketCount;
        let fileCursor = 0;

        for (let rIdx = 0; rIdx < bucketCount; rIdx++) {
          const bucket = parsedBuckets[rIdx];
          const takeFiles = baseFiles + (rIdx < extraFiles ? 1 : 0);
          let assignedDataCount = 0;
          for (let k = 0; k < takeFiles; k++) {
            const slice = splitSlices[fileCursor++];
            assignedDataCount += slice.length;
            lizaDrafts.push({
              sourcePicLabel: splitLabel,
              assignedPendaftarName: bucket.pendaftarName,
              pendaftarOrder: bucket.pendaftarOrder,
              rows: slice,
              sequenceOrder: seqOrder++,
            });
          }
          if (takeFiles > 0) {
            lizaNoteParts.push(`${bucket.pendaftarName}: ${takeFiles} fail (${assignedDataCount} data)`);
          }
        }
      } else {
        for (const slice of splitSlices) {
          lizaDrafts.push({
            sourcePicLabel: splitLabel,
            rows: slice,
            sequenceOrder: seqOrder++,
          });
        }
      }

      const lizaAssignedSummary =
        parsedBuckets.length > 0
          ? parsedBuckets.map((b) => b.pendaftarName).join(', ')
          : undefined;

      const lizaGrp = buildGroupFromChunkDrafts(
        `pic_split_${splitLabel}`,
        splitLabel,
        uniqueSafeName,
        false,
        lizaDrafts,
        config.zipStructureMode,
        targetWriteCol,
        allocationLog,
        lizaAssignedSummary
      );
      if (lizaNoteParts.length > 0) {
        lizaGrp.breakdownNote = `Pendaftar: ${lizaNoteParts.join(' · ')}`;
      }
      groups.push(lizaGrp);
    }

    // Keep any unmapped PICs after the sequenced Pendaftar PICs so zero records are dropped
    const unmappedGroups = Array.from(unmappedMap.values()).sort((a, b) => {
      if (a.isBlankPic !== b.isBlankPic) return a.isBlankPic ? 1 : -1;
      return a.picDisplayName.localeCompare(b.picDisplayName, 'ms', { sensitivity: 'base' });
    });

    for (const ugrp of unmappedGroups) {
      const baseSafe = ugrp.isBlankPic ? 'Tiada_PIC' : sanitizeFileNamePart(ugrp.picDisplayName);
      const seenCount = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
      usedSafeNames.set(baseSafe.toLowerCase(), seenCount + 1);
      const uniqueSafeName = seenCount === 0 ? baseSafe : `${baseSafe}_${seenCount + 1}`;

      const drafts: ChunkDraftWithPendaftar[] = [];
      for (let j = 0; j < ugrp.rows.length; j += maxPerFile) {
        drafts.push({
          sourcePicLabel: ugrp.picDisplayName,
          rows: ugrp.rows.slice(j, j + maxPerFile),
          sequenceOrder: seqOrder++,
        });
      }

      const grp = buildGroupFromChunkDrafts(
        ugrp.key,
        ugrp.picDisplayName,
        uniqueSafeName,
        ugrp.isBlankPic,
        drafts,
        config.zipStructureMode,
        undefined,
        allocationLog
      );
      grp.breakdownNote = 'PIC di luar senarai pendaftar';
      groups.push(grp);
    }

    applyGlobalFileNaming(groups, allocationLog, config);
    allocationLog.sort((a, b) => a.bilNumber - b.bilNumber);

    const totalFiles = groups.reduce((sum, g) => sum + g.chunks.length, 0);
    const picsOverLimit = groups.filter((g) => g.totalRecords > maxPerFile).length;

    return {
      totalRecords: analysis.dataRows.length,
      totalPics: groups.length,
      totalFiles,
      picsOverLimit,
      blankPicRecords,
      groups,
      allocationLog,
    };
  }

  if (config.splitStrategy === 'sequential-batches') {
    const totalRecords = analysis.dataRows.length;
    const totalParts = Math.max(1, Math.ceil(totalRecords / maxPerFile));
    const slices: ParsedRow[][] = [];
    for (let i = 0; i < totalRecords; i += maxPerFile) {
      slices.push(analysis.dataRows.slice(i, i + maxPerFile));
    }

    const groups: PicGroup[] = slices.length > 0
      ? [
          buildGroupFromSlices(
            '__ALL_DATA__',
            'Semua Rekod',
            'Data_Pecahan',
            false,
            slices,
            config.zipStructureMode,
            undefined,
            allocationLog
          ),
        ]
      : [];

    applyGlobalFileNaming(groups, allocationLog, config);
    allocationLog.sort((a, b) => a.bilNumber - b.bilNumber);
    return {
      totalRecords,
      totalPics: groups.length,
      totalFiles: totalRecords > 0 ? totalParts : 0,
      picsOverLimit: totalRecords > maxPerFile ? 1 : 0,
      blankPicRecords: 0,
      groups,
      allocationLog,
    };
  }

  if (config.splitStrategy === 'equal-individuals') {
    const individuals = parseIndividualNames(config.individualNamesText);
    const totalRecords = analysis.dataRows.length;

    if (individuals.length === 0 || totalRecords === 0) {
      return {
        totalRecords,
        totalPics: 0,
        totalFiles: 0,
        picsOverLimit: 0,
        blankPicRecords: 0,
        groups: [],
        allocationLog: [],
      };
    }

    const usedSafeNames = new Map<string, number>();
    const writeColIdx = config.writeAssignedNameToPicColumn ? picCol : undefined;
    const targetWriteCol = config.writePendaftarToTargetColumn
      ? Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.pendaftarTargetColumnIndex))
      : undefined;
    const activeRules = (config.pendaftarRules || []).filter(
      (r) => r.pendaftarName.trim() !== ''
    );
    const parsedBuckets = activeRules.map((rule, ruleIdx) => ({
      id: rule.id,
      pendaftarOrder: ruleIdx,
      pendaftarName: rule.pendaftarName.trim(),
      memberNames: parseIndividualNames(rule.memberNamesText),
    }));
    const splitPoolNames = parseIndividualNames(config.pendaftarSplitNamesText || '');
    const targetSplitFiles =
      typeof config.pendaftarSplitFileCount === 'number'
        ? config.pendaftarSplitFileCount
        : DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT;
    const count = individuals.length;

    const slicesPerPerson: ParsedRow[][][] = Array.from({ length: count }, () => []);

    if (config.equalDistributionMethod === 'blocks-of-50') {
      // Slice entire dataset sequentially into blocks of maxPerFile (e.g. 50, 50, ..., remainder)
      const allBlocks: ParsedRow[][] = [];
      for (let i = 0; i < totalRecords; i += maxPerFile) {
        allBlocks.push(analysis.dataRows.slice(i, i + maxPerFile));
      }

      // Distribute blocks as evenly as possible in order across the individuals
      const totalBlocks = allBlocks.length;
      const baseBlocks = Math.floor(totalBlocks / count);
      const extraBlocks = totalBlocks % count;
      let blockCursor = 0;

      for (let personIdx = 0; personIdx < count; personIdx++) {
        const takeBlocks = baseBlocks + (personIdx < extraBlocks ? 1 : 0);
        if (takeBlocks > 0) {
          slicesPerPerson[personIdx] = allBlocks.slice(blockCursor, blockCursor + takeBlocks);
          blockCursor += takeBlocks;
        }
      }
    } else {
      // Equalize total records first, then split each individual's allocation by maxPerFile
      const baseRecords = Math.floor(totalRecords / count);
      const extraRecords = totalRecords % count;
      let recordCursor = 0;

      for (let personIdx = 0; personIdx < count; personIdx++) {
        const takeCount = baseRecords + (personIdx < extraRecords ? 1 : 0);
        if (takeCount > 0) {
          const personRows = analysis.dataRows.slice(recordCursor, recordCursor + takeCount);
          recordCursor += takeCount;
          const personSlices: ParsedRow[][] = [];
          for (let i = 0; i < personRows.length; i += maxPerFile) {
            personSlices.push(personRows.slice(i, i + maxPerFile));
          }
          slicesPerPerson[personIdx] = personSlices;
        }
      }
    }

    const groups: PicGroup[] = [];
    let seqOrder = 0;
    for (let personIdx = 0; personIdx < count; personIdx++) {
      const personSlices = slicesPerPerson[personIdx];
      if (personSlices.length === 0) continue;

      const name = individuals[personIdx];
      const baseSafe = sanitizeFileNamePart(name);
      const seenCount = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
      usedSafeNames.set(baseSafe.toLowerCase(), seenCount + 1);
      const uniqueSafeName = seenCount === 0 ? baseSafe : `${baseSafe}_${seenCount + 1}`;

      const isSplitPoolPerson =
        parsedBuckets.length > 0 && matchPicNameList(name, splitPoolNames);
      const matchedBucket = !isSplitPoolPerson
        ? parsedBuckets.find((b) => matchPicNameList(name, b.memberNames))
        : undefined;

      if (isSplitPoolPerson) {
        const allPersonRows = personSlices.flat();
        const finalSlices =
          targetSplitFiles > 0 && personSlices.length !== targetSplitFiles
            ? sliceRowsToExactFileCount(allPersonRows, targetSplitFiles, maxPerFile)
            : personSlices;

        const drafts: ChunkDraftWithPendaftar[] = [];
        const noteParts: string[] = [];
        const bucketCount = parsedBuckets.length;
        const baseFiles = Math.floor(finalSlices.length / bucketCount);
        const extraFiles = finalSlices.length % bucketCount;
        let fileCursor = 0;

        for (let rIdx = 0; rIdx < bucketCount; rIdx++) {
          const bucket = parsedBuckets[rIdx];
          const takeFiles = baseFiles + (rIdx < extraFiles ? 1 : 0);
          let assignedDataCount = 0;
          for (let k = 0; k < takeFiles; k++) {
            const slice = finalSlices[fileCursor++];
            assignedDataCount += slice.length;
            drafts.push({
              sourcePicLabel: name,
              assignedPendaftarName: bucket.pendaftarName,
              pendaftarOrder: bucket.pendaftarOrder,
              rows: slice,
              sequenceOrder: seqOrder++,
            });
          }
          if (takeFiles > 0) {
            noteParts.push(`${bucket.pendaftarName}: ${takeFiles} fail (${assignedDataCount} data)`);
          }
        }

        const assignedSummary = parsedBuckets.map((b) => b.pendaftarName).join(', ');
        const grp = buildGroupFromChunkDrafts(
          `ind_${personIdx}_${name}`,
          name,
          uniqueSafeName,
          false,
          drafts,
          config.zipStructureMode,
          targetWriteCol,
          allocationLog,
          assignedSummary,
          writeColIdx
        );
        if (noteParts.length > 0) {
          grp.breakdownNote = `Pendaftar: ${noteParts.join(' · ')}`;
        }
        groups.push(grp);
      } else if (matchedBucket) {
        const drafts: ChunkDraftWithPendaftar[] = personSlices.map((slice) => ({
          sourcePicLabel: name,
          assignedPendaftarName: matchedBucket.pendaftarName,
          pendaftarOrder: matchedBucket.pendaftarOrder,
          rows: slice,
          sequenceOrder: seqOrder++,
        }));
        const grp = buildGroupFromChunkDrafts(
          `ind_${personIdx}_${name}`,
          name,
          uniqueSafeName,
          false,
          drafts,
          config.zipStructureMode,
          targetWriteCol,
          allocationLog,
          matchedBucket.pendaftarName,
          writeColIdx
        );
        grp.breakdownNote = `Pendaftar: ${matchedBucket.pendaftarName}`;
        groups.push(grp);
      } else {
        const drafts: ChunkDraftWithPendaftar[] = personSlices.map((slice) => ({
          sourcePicLabel: name,
          rows: slice,
          sequenceOrder: seqOrder++,
        }));
        groups.push(
          buildGroupFromChunkDrafts(
            `ind_${personIdx}_${name}`,
            name,
            uniqueSafeName,
            false,
            drafts,
            config.zipStructureMode,
            undefined,
            allocationLog,
            undefined,
            writeColIdx
          )
        );
      }
    }

    applyGlobalFileNaming(groups, allocationLog, config);
    allocationLog.sort((a, b) => a.bilNumber - b.bilNumber);
    const totalFiles = groups.reduce((sum, g) => sum + g.chunks.length, 0);
    const picsOverLimit = groups.filter((g) => g.totalRecords > maxPerFile).length;

    return {
      totalRecords,
      totalPics: groups.length,
      totalFiles,
      picsOverLimit,
      blankPicRecords: 0,
      groups,
      allocationLog,
    };
  }

  // Default: 'by-pic-column' (group by existing values in Column S, applying Pendaftar rules if matched)
  const groupMap = new Map<
    string,
    {
      key: string;
      picDisplayName: string;
      isBlankPic: boolean;
      rows: ParsedRow[];
    }
  >();

  let blankPicRecords = 0;

  for (const row of analysis.dataRows) {
    const rawValue = (row.displayValues[picCol] || '').trim();
    const isBlank = rawValue === '';
    if (isBlank) blankPicRecords += 1;

    const displayName = isBlank ? '(Tiada PIC)' : rawValue;
    const key = isBlank
      ? '__BLANK_PIC__'
      : config.caseInsensitivePic
      ? rawValue.toLowerCase()
      : rawValue;

    const existing = groupMap.get(key);
    if (existing) {
      existing.rows.push(row);
    } else {
      groupMap.set(key, {
        key,
        picDisplayName: displayName,
        isBlankPic: isBlank,
        rows: [row],
      });
    }
  }

  const activeRules = (config.pendaftarRules || []).filter(
    (r) => r.pendaftarName.trim() !== ''
  );
  const parsedBuckets = activeRules.map((rule, ruleIdx) => ({
    id: rule.id,
    pendaftarOrder: ruleIdx,
    pendaftarName: rule.pendaftarName.trim(),
    memberNames: parseIndividualNames(rule.memberNamesText),
  }));
  const splitPoolNames = parseIndividualNames(config.pendaftarSplitNamesText || '');
  const targetSplitFiles =
    typeof config.pendaftarSplitFileCount === 'number'
      ? config.pendaftarSplitFileCount
      : DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT;
  const targetWriteCol = config.writePendaftarToTargetColumn
    ? Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.pendaftarTargetColumnIndex))
    : undefined;

  const getRuleSortRank = (picName: string, isBlank: boolean): number => {
    if (isBlank) return Number.MAX_SAFE_INTEGER;
    let rank = 0;
    for (const bucket of parsedBuckets) {
      for (const mName of bucket.memberNames) {
        if (matchPicNameList(picName, [mName])) return rank;
        rank += 1;
      }
    }
    if (matchPicNameList(picName, splitPoolNames)) return rank;
    return 10000;
  };

  const usedSafeNames = new Map<string, number>();
  const rawGroups = Array.from(groupMap.values()).sort((a, b) => {
    if (a.isBlankPic !== b.isBlankPic) return a.isBlankPic ? 1 : -1;
    const rankA = getRuleSortRank(a.picDisplayName, a.isBlankPic);
    const rankB = getRuleSortRank(b.picDisplayName, b.isBlankPic);
    if (rankA !== rankB) return rankA - rankB;
    return a.picDisplayName.localeCompare(b.picDisplayName, 'ms', { sensitivity: 'base' });
  });

  let seqOrder = 0;
  const groups: PicGroup[] = rawGroups.map((grp) => {
    const baseSafe = grp.isBlankPic ? 'Tiada_PIC' : sanitizeFileNamePart(grp.picDisplayName);
    const count = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
    usedSafeNames.set(baseSafe.toLowerCase(), count + 1);
    const uniqueSafeName = count === 0 ? baseSafe : `${baseSafe}_${count + 1}`;

    const isSplitPoolPic =
      !grp.isBlankPic &&
      parsedBuckets.length > 0 &&
      matchPicNameList(grp.picDisplayName, splitPoolNames);
    const matchedBucket =
      !grp.isBlankPic && !isSplitPoolPic
        ? parsedBuckets.find((b) => matchPicNameList(grp.picDisplayName, b.memberNames))
        : undefined;

    if (isSplitPoolPic) {
      const slices = sliceRowsToExactFileCount(grp.rows, targetSplitFiles, maxPerFile);
      const drafts: ChunkDraftWithPendaftar[] = [];
      const noteParts: string[] = [];
      const bucketCount = parsedBuckets.length;
      const baseFiles = Math.floor(slices.length / bucketCount);
      const extraFiles = slices.length % bucketCount;
      let fileCursor = 0;

      for (let rIdx = 0; rIdx < bucketCount; rIdx++) {
        const bucket = parsedBuckets[rIdx];
        const takeFiles = baseFiles + (rIdx < extraFiles ? 1 : 0);
        let assignedDataCount = 0;
        for (let k = 0; k < takeFiles; k++) {
          const slice = slices[fileCursor++];
          assignedDataCount += slice.length;
          drafts.push({
            sourcePicLabel: grp.picDisplayName,
            assignedPendaftarName: bucket.pendaftarName,
            pendaftarOrder: bucket.pendaftarOrder,
            rows: slice,
            sequenceOrder: seqOrder++,
          });
        }
        if (takeFiles > 0) {
          noteParts.push(`${bucket.pendaftarName}: ${takeFiles} fail (${assignedDataCount} data)`);
        }
      }

      const assignedSummary = parsedBuckets.map((b) => b.pendaftarName).join(', ');
      const built = buildGroupFromChunkDrafts(
        grp.key,
        grp.picDisplayName,
        uniqueSafeName,
        grp.isBlankPic,
        drafts,
        config.zipStructureMode,
        targetWriteCol,
        allocationLog,
        assignedSummary
      );
      if (noteParts.length > 0) {
        built.breakdownNote = `Pendaftar: ${noteParts.join(' · ')}`;
      }
      return built;
    }

    if (matchedBucket) {
      const drafts: ChunkDraftWithPendaftar[] = [];
      for (let i = 0; i < grp.rows.length; i += maxPerFile) {
        drafts.push({
          sourcePicLabel: grp.picDisplayName,
          assignedPendaftarName: matchedBucket.pendaftarName,
          pendaftarOrder: matchedBucket.pendaftarOrder,
          rows: grp.rows.slice(i, i + maxPerFile),
          sequenceOrder: seqOrder++,
        });
      }
      const built = buildGroupFromChunkDrafts(
        grp.key,
        grp.picDisplayName,
        uniqueSafeName,
        grp.isBlankPic,
        drafts,
        config.zipStructureMode,
        targetWriteCol,
        allocationLog,
        matchedBucket.pendaftarName
      );
      built.breakdownNote = `Pendaftar: ${matchedBucket.pendaftarName}`;
      return built;
    }

    const rowSlices: ParsedRow[][] = [];
    for (let i = 0; i < grp.rows.length; i += maxPerFile) {
      rowSlices.push(grp.rows.slice(i, i + maxPerFile));
    }

    const drafts: ChunkDraftWithPendaftar[] = rowSlices.map((slice) => ({
      sourcePicLabel: grp.picDisplayName,
      rows: slice,
      sequenceOrder: seqOrder++,
    }));

    return buildGroupFromChunkDrafts(
      grp.key,
      grp.picDisplayName,
      uniqueSafeName,
      grp.isBlankPic,
      drafts,
      config.zipStructureMode,
      undefined,
      allocationLog
    );
  });

  applyGlobalFileNaming(groups, allocationLog, config);
  allocationLog.sort((a, b) => a.bilNumber - b.bilNumber);

  const totalFiles = groups.reduce((sum, g) => sum + g.chunks.length, 0);
  const picsOverLimit = groups.filter((g) => g.totalRecords > maxPerFile).length;

  return {
    totalRecords: analysis.dataRows.length,
    totalPics: groups.length,
    totalFiles,
    picsOverLimit,
    blankPicRecords,
    groups,
    allocationLog,
  };
}

function applyGlobalFileNaming(
  groups: PicGroup[],
  allocationLog: BilAllocationEntry[],
  config: SplitConfig
): void {
  const mode = config.fileNamingMode || 'sequential-prefix';
  if (mode === 'pic-default') return;

  const cleanPrefix =
    (config.fileLabelPrefix || 'KPPU')
      .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
      .trim() || 'KPPU';

  const orderedEntries: Array<{ group: PicGroup; chunk: SplitFileChunk; order: number }> = [];
  let fallbackIdx = 0;
  for (const group of groups) {
    for (const chunk of group.chunks) {
      orderedEntries.push({
        group,
        chunk,
        order: chunk.sequenceOrder !== undefined ? chunk.sequenceOrder : fallbackIdx,
      });
      fallbackIdx += 1;
    }
  }
  orderedEntries.sort((a, b) => a.order - b.order);

  const bilToFileName = new Map<number, string>();
  let globalSeq = 1;

  for (const { group, chunk } of orderedEntries) {
    const nextName =
      mode === 'prefix-with-pic' && group.key !== '__ALL_DATA__'
        ? `${cleanPrefix}${globalSeq}_${chunk.safePicName}.xlsx`
        : `${cleanPrefix}${globalSeq}.xlsx`;

    chunk.fileName = nextName;
    chunk.folderPath =
      config.zipStructureMode === 'pic-zips' && group.key !== '__ALL_DATA__'
        ? `${chunk.safePicName}.zip/${nextName}`
        : config.zipStructureMode === 'pic-folders' && group.key !== '__ALL_DATA__'
        ? `${chunk.safePicName}/${nextName}`
        : nextName;

    for (const bil of chunk.bilList) {
      bilToFileName.set(bil, nextName);
    }
    globalSeq += 1;
  }

  for (const entry of allocationLog) {
    const updated = bilToFileName.get(entry.bilNumber);
    if (updated) {
      entry.fileName = updated;
    }
  }
}

function transformColumnMCellValue(
  rawDisplay: string,
  snap: CellSnapshot | null
): { value: ExcelJS.CellValue; clearZeroPadFmt: boolean } {
  const stripped = transformColumnMDisplay(rawDisplay);
  if (stripped === rawDisplay.trim() && snap && typeof snap.value === 'number') {
    return {
      value: snap.value,
      clearZeroPadFmt: isZeroPaddedNumFmt(snap.style?.numFmt),
    };
  }
  if (/^\d{1,15}$/.test(stripped)) {
    return {
      value: Number(stripped),
      clearZeroPadFmt: true,
    };
  }
  return {
    value: stripped === '' ? null : stripped,
    clearZeroPadFmt: true,
  };
}

function applyStandardFontToStyle(
  style: Partial<ExcelJS.Style> | undefined,
  fontName: string,
  fontSize: number
): Partial<ExcelJS.Style> {
  const next = style ? deepClone(style) : {};
  const prevFont = next.font ? { ...next.font } : {};
  delete (prevFont as Record<string, unknown>).scheme;
  next.font = {
    ...prevFont,
    name: fontName || 'Calibri',
    size: fontSize || 11,
  };
  return next;
}

function uppercaseExportCellValue(
  val: ExcelJS.CellValue,
  standardizeFont: boolean,
  fontName: string,
  fontSize: number
): ExcelJS.CellValue {
  if (typeof val === 'string') {
    return val.toUpperCase();
  }
  if (val && typeof val === 'object' && 'richText' in (val as unknown as Record<string, unknown>)) {
    const rt = (val as ExcelJS.CellRichTextValue).richText;
    if (Array.isArray(rt)) {
      return {
        richText: rt.map((part) => {
          const nextFont = standardizeFont
            ? (() => {
                const f = part.font ? { ...deepClone(part.font) } : {};
                delete (f as Record<string, unknown>).scheme;
                return { ...f, name: fontName || 'Calibri', size: fontSize || 11 };
              })()
            : part.font
            ? deepClone(part.font)
            : undefined;
          return {
            text: String(part.text ?? '').toUpperCase(),
            font: nextFont,
          };
        }),
      };
    }
  }
  return val;
}

export async function buildSplitWorkbookBytes(
  analysis: SheetAnalysis,
  chunk: SplitFileChunk,
  transformOptions: RowTransformOptions = DEFAULT_ROW_TRANSFORM_OPTIONS
): Promise<Uint8Array> {
  const outWb = new ExcelJS.Workbook();
  if (analysis.themes) {
    (outWb as unknown as { _themes?: unknown })._themes = deepClone(analysis.themes);
  }

  const safeSheetName =
    (analysis.sheetName || 'Rekod').replace(/[:\\/?*\[\]]/g, '_').slice(0, 31) || 'Rekod';

  const outWs = outWb.addWorksheet(safeSheetName, {
    properties: deepClone(analysis.worksheetProperties),
    pageSetup: deepClone(analysis.pageSetup),
    views: deepClone(analysis.views),
    headerFooter: deepClone(analysis.headerFooter),
  });

  const stdFontName = transformOptions.mpFontName || 'Calibri';
  const stdFontSize = transformOptions.mpFontSize || 11;

  for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
    const colIdx = c - 1;
    const colSnap = analysis.columns[colIdx];
    const outCol = outWs.getColumn(c);
    if (colSnap) {
      if (colSnap.width) outCol.width = colSnap.width;
      if (colSnap.hidden) outCol.hidden = colSnap.hidden;
      if (colSnap.outlineLevel) outCol.outlineLevel = colSnap.outlineLevel;
      if (colSnap.style && Object.keys(colSnap.style).length > 0) {
        let clonedColStyle = deepClone(colSnap.style);
        if (
          colIdx === COL_INDEX_M &&
          transformOptions.stripLeadingZerosColM &&
          isZeroPaddedNumFmt(clonedColStyle.numFmt)
        ) {
          clonedColStyle.numFmt = 'General';
        }
        if (
          transformOptions.standardizeMPColumns &&
          colIdx >= COL_INDEX_M &&
          colIdx <= COL_INDEX_P
        ) {
          clonedColStyle = applyStandardFontToStyle(clonedColStyle, stdFontName, stdFontSize);
        }
        outCol.style = clonedColStyle;
      }
    }
    if (
      (chunk.writePicToColumnIndex !== undefined &&
        colIdx === chunk.writePicToColumnIndex) ||
      (chunk.writeSourcePicToColumnIndex !== undefined &&
        colIdx === chunk.writeSourcePicToColumnIndex)
    ) {
      outCol.width = Math.max(outCol.width || 14, 16);
    }
  }

  const headerCount = analysis.headerRows.length;
  const allRows = [...analysis.headerRows, ...chunk.rows];

  for (let idx = 0; idx < allRows.length; idx++) {
    const srcRow = allRows[idx];
    const isHeaderRow = idx < headerCount;
    const targetRowNum = idx + 1;
    const outRow = outWs.getRow(targetRowNum);

    if (srcRow.height) outRow.height = srcRow.height;
    if (srcRow.hidden) outRow.hidden = srcRow.hidden;
    if (srcRow.outlineLevel) outRow.outlineLevel = srcRow.outlineLevel;

    const seksyenResult =
      !isHeaderRow && transformOptions.extractSeksyenColNToO
        ? transformColumnsNAndO(
            srcRow.displayValues[COL_INDEX_N] || '',
            srcRow.displayValues[COL_INDEX_O] || ''
          )
        : null;

    for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
      const colIdx = c - 1;
      const snap = srcRow.cells[colIdx];
      const isAssignedPicCol =
        !isHeaderRow &&
        chunk.writePicToColumnIndex !== undefined &&
        colIdx === chunk.writePicToColumnIndex;
      const isAssignedSourcePicCol =
        !isHeaderRow &&
        !isAssignedPicCol &&
        chunk.writeSourcePicToColumnIndex !== undefined &&
        colIdx === chunk.writeSourcePicToColumnIndex;

      const isMPDataCol =
        !isHeaderRow && colIdx >= COL_INDEX_M && colIdx <= COL_INDEX_P;

      const isCleanedColN =
        !isHeaderRow && colIdx === COL_INDEX_N && Boolean(seksyenResult?.cleanedN);
      const isFilledColO =
        !isHeaderRow && colIdx === COL_INDEX_O && Boolean(seksyenResult?.filledO);
      const isStrippedColM =
        !isHeaderRow && colIdx === COL_INDEX_M && transformOptions.stripLeadingZerosColM;

      const applyStdMP = isMPDataCol && transformOptions.standardizeMPColumns;

      if (!snap && !isAssignedPicCol && !isAssignedSourcePicCol && !isFilledColO) continue;

      const outCell = outRow.getCell(c);
      let overrideStyle: Partial<ExcelJS.Style> | undefined;
      let nextValue: ExcelJS.CellValue = snap ? cloneCellValueForExport(snap.value) : null;

      if (isAssignedPicCol) {
        nextValue = chunk.assignedPendaftarName || chunk.picDisplayName;
        if (!snap) {
          const fallbackStyle =
            srcRow.cells[COL_INDEX_S]?.style ||
            srcRow.cells[colIdx - 1]?.style ||
            srcRow.cells[0]?.style;
          if (fallbackStyle) {
            overrideStyle = deepClone(fallbackStyle);
          }
        }
      } else if (isAssignedSourcePicCol) {
        nextValue = chunk.sourcePicLabel || chunk.picDisplayName;
        if (!snap) {
          const fallbackStyle =
            srcRow.cells[COL_INDEX_S]?.style ||
            srcRow.cells[colIdx - 1]?.style ||
            srcRow.cells[0]?.style;
          if (fallbackStyle) {
            overrideStyle = deepClone(fallbackStyle);
          }
        }
      } else if (isCleanedColN && seksyenResult) {
        nextValue = seksyenResult.newN === '' ? null : seksyenResult.newN;
      } else if (isFilledColO && seksyenResult) {
        nextValue = seksyenResult.newO === '' ? null : seksyenResult.newO.toUpperCase();
        if (!snap && srcRow.cells[COL_INDEX_N]?.style) {
          overrideStyle = deepClone(srcRow.cells[COL_INDEX_N]!.style);
        }
      } else if (isStrippedColM && snap) {
        const colMTransformed = transformColumnMCellValue(
          srcRow.displayValues[COL_INDEX_M] || '',
          snap
        );
        nextValue = colMTransformed.value;
        if (colMTransformed.clearZeroPadFmt && snap.style) {
          overrideStyle = deepClone(snap.style);
          if (overrideStyle.numFmt === '@' || isZeroPaddedNumFmt(overrideStyle.numFmt)) {
            overrideStyle.numFmt = 'General';
          }
        }
      }

      if (applyStdMP && !isAssignedPicCol && !isAssignedSourcePicCol) {
        nextValue = uppercaseExportCellValue(nextValue, true, stdFontName, stdFontSize);
        overrideStyle = applyStandardFontToStyle(
          overrideStyle || snap?.style,
          stdFontName,
          stdFontSize
        );
      }

      outCell.value = nextValue;

      if (overrideStyle && Object.keys(overrideStyle).length > 0) {
        outCell.style = overrideStyle;
      } else if (snap && snap.style && Object.keys(snap.style).length > 0) {
        outCell.style = deepClone(snap.style);
      }
    }

    for (const m of srcRow.horizontalMerges) {
      try {
        outWs.mergeCells(targetRowNum, m.left, targetRowNum, m.right);
      } catch {
        // Ignore overlapping merge edge cases
      }
    }
  }

  for (const hm of analysis.headerMerges) {
    try {
      outWs.mergeCells(hm.top, hm.left, hm.bottom, hm.right);
    } catch {
      // Ignore overlapping merge edge cases
    }
  }

  if (analysis.autoFilter) {
    outWs.autoFilter = deepClone(analysis.autoFilter);
  }

  const buffer = await outWb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

function styleReportSectionTitleRow(row: ExcelJS.Row, colCount: number, fillArgb: string): void {
  row.height = 24;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  }
}

function styleReportHeaderRow(row: ExcelJS.Row, fillArgb: string): void {
  row.height = 24;
  row.eachCell((cell, colNum) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: colNum === 1 ? 'center' : colNum === 4 || colNum === 5 ? 'right' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });
}

function styleReportDataRow(row: ExcelJS.Row, rightCols: number[], centerCols: number[] = [1]): void {
  row.eachCell((cell, colNum) => {
    cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: centerCols.includes(colNum)
        ? 'center'
        : rightCols.includes(colNum)
        ? 'right'
        : 'left',
      wrapText: true,
    };
  });
}

function styleReportTotalRow(row: ExcelJS.Row, rightCols: number[]): void {
  row.height = 22;
  row.eachCell((cell, colNum) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    cell.border = {
      top: { style: 'medium', color: { argb: 'FF0F172A' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: rightCols.includes(colNum) ? 'right' : 'left',
      wrapText: true,
    };
  });
}

export async function buildAllocationReportBytes(
  analysis: SheetAnalysis,
  summary: SplitSummary
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const breakdown = buildPicAndPendaftarBreakdown(summary);

  const orderedChunks = summary.groups
    .flatMap((group) => group.chunks.map((chunk) => ({ group, chunk })))
    .sort((a, b) => {
      const ao = a.chunk.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      const bo = b.chunk.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      return ao - bo;
    });
  const overallFileRange = formatChunksFileRange(orderedChunks.map((item) => item.chunk));
  const overallBilRange = summary.totalRecords > 0 ? `1–${summary.totalRecords}` : '-';

  // Sheet 1: Detailed Summary for Pendaftar, PIC Asal, and PIC -> Pendaftar breakdown
  const wsSummaryAll = wb.addWorksheet('Ringkasan_Pendaftar_PIC', {
    views: [{ state: 'frozen', ySplit: 2 }],
  });

  wsSummaryAll.columns = [
    { width: 8 },
    { width: 24 },
    { width: 42 },
    { width: 16 },
    { width: 18 },
    { width: 32 },
    { width: 32 },
  ];

  // Section A: Pendaftar
  const secATitle = wsSummaryAll.addRow([
    'A. RINGKASAN JUMLAH FAIL & DATA MENGIKUT PENDAFTAR',
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  styleReportSectionTitleRow(secATitle, 7, 'FFE2E8F0');
  wsSummaryAll.mergeCells(secATitle.number, 1, secATitle.number, 7);

  const secAHeader = wsSummaryAll.addRow([
    'No.',
    'Nama Pendaftar',
    'Pecahan PIC Terlibat',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(secAHeader, 'FF0F766E');

  breakdown.pendaftarRows.forEach((item, idx) => {
    const row = wsSummaryAll.addRow([
      idx + 1,
      item.pendaftarName,
      item.memberPicsSummary,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(row, [4, 5]);
  });

  const secATotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PENDAFTAR',
    `${breakdown.pendaftarRows.length} pendaftar`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secATotal, [4, 5]);

  wsSummaryAll.addRow([]);

  // Section B: PIC Asal
  const secBTitle = wsSummaryAll.addRow([
    'B. RINGKASAN JUMLAH FAIL & DATA MENGIKUT PIC ASAL',
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  styleReportSectionTitleRow(secBTitle, 7, 'FFE2E8F0');
  wsSummaryAll.mergeCells(secBTitle.number, 1, secBTitle.number, 7);

  const secBHeader = wsSummaryAll.addRow([
    'No.',
    'Nama PIC Asal',
    'Nama Pendaftar',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(secBHeader, 'FF0F766E');

  breakdown.picRows.forEach((item, idx) => {
    const row = wsSummaryAll.addRow([
      idx + 1,
      item.sourcePicName,
      item.assignedPendaftarSummary,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(row, [4, 5]);
  });

  const secBTotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PIC',
    `${breakdown.picRows.length} PIC`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secBTotal, [4, 5]);

  wsSummaryAll.addRow([]);

  // Section C: PIC -> Pendaftar Breakdown
  const secCTitle = wsSummaryAll.addRow([
    'C. PECAHAN TERPERINCI PIC KEPADA PENDAFTAR',
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  styleReportSectionTitleRow(secCTitle, 7, 'FFE2E8F0');
  wsSummaryAll.mergeCells(secCTitle.number, 1, secCTitle.number, 7);

  const secCHeader = wsSummaryAll.addRow([
    'No.',
    'Nama PIC Asal',
    'Nama Pendaftar',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(secCHeader, 'FF1E293B');

  breakdown.picToPendaftarRows.forEach((item, idx) => {
    const row = wsSummaryAll.addRow([
      idx + 1,
      item.sourcePicName,
      item.pendaftarName,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(row, [4, 5]);
  });

  const secCTotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PECAHAN',
    `${breakdown.picToPendaftarRows.length} pecahan agihan`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secCTotal, [4, 5]);

  // Sheet 2: Per-file ordered KPPU summary
  const wsFiles = wb.addWorksheet('Senarai_Fail_KPPU', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  wsFiles.columns = [
    { width: 8 },
    { width: 20 },
    { width: 20 },
    { width: 18 },
    { width: 18 },
    { width: 28 },
    { width: 26 },
    { width: 38 },
  ];

  const fileHeader = wsFiles.addRow([
    'No.',
    'Nama Fail Excel',
    'Nama Pendaftar',
    'PIC Asal',
    'Jumlah Data Fail',
    'Julat Bil Data Asal',
    'Baris Excel Asal',
    'Senarai Penuh No. Bil Asal',
  ]);
  fileHeader.height = 24;
  fileHeader.eachCell((cell, colNum) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: colNum === 1 ? 'center' : colNum === 5 ? 'right' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  orderedChunks.forEach(({ group, chunk }, idx) => {
    const bilListText =
      chunk.bilList.length > 500
        ? `${chunk.bilSummary} (${chunk.bilList.length} rekod)`
        : chunk.bilList.join(', ');
    const pendaftarLabel =
      chunk.assignedPendaftarName || group.assignedPendaftarName || group.picDisplayName;
    const sourcePicLabel = chunk.sourcePicLabel || group.picDisplayName;
    const row = wsFiles.addRow([
      idx + 1,
      chunk.fileName,
      pendaftarLabel,
      sourcePicLabel,
      chunk.recordCount,
      chunk.bilSummary,
      chunk.excelRowSummary,
      bilListText,
    ]);
    row.eachCell((cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
      cell.alignment = {
        vertical: 'top',
        horizontal: colNum === 1 ? 'center' : colNum === 5 ? 'right' : 'left',
        wrapText: true,
      };
    });
  });

  const fileTotalRow = wsFiles.addRow([
    '',
    `JUMLAH (${summary.totalFiles} fail)`,
    `${breakdown.pendaftarRows.length} pendaftar`,
    `${breakdown.picRows.length} PIC`,
    summary.totalRecords,
    overallBilRange,
    '-',
    '-',
  ]);
  styleReportTotalRow(fileTotalRow, [5]);

  // Sheet 3: Per-record detailed log
  const wsLog = wb.addWorksheet('Log_Terperinci_Bil', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  wsLog.columns = [
    { width: 14 },
    { width: 16 },
    { width: 24 },
    { width: 18 },
    { width: 20 },
    { width: 24 },
    { width: 18 },
  ];

  const colAHeader = analysis.columnHeaders[0] || 'Kolum A';
  const logHeader = wsLog.addRow([
    'Bil Data Asal',
    'Baris Excel Asal',
    `Kolum A (${colAHeader})`,
    'PIC Asal',
    'Nama Pendaftar',
    'Fail Excel Diterima',
    'Susunan Dalam Fail',
  ]);
  logHeader.height = 24;
  logHeader.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  for (const entry of summary.allocationLog) {
    const row = wsLog.addRow([
      entry.bilNumber,
      entry.excelRowNumber,
      entry.colAValue || '-',
      entry.sourcePicLabel || entry.picDisplayName,
      entry.pendaftarName || entry.picDisplayName,
      entry.fileName,
      entry.recordInFile,
    ]);
    row.eachCell((cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: colNum === 1 || colNum === 2 || colNum === 7 ? 'center' : 'left',
      };
    });
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

export async function buildPendaftarReportBytes(
  analysis: SheetAnalysis,
  summary: SplitSummary,
  pendaftarName: string
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const safeSheetTag = sanitizeFileNamePart(pendaftarName).slice(0, 18) || 'Pendaftar';

  const matchingChunks = summary.groups
    .flatMap((group) => group.chunks.map((chunk) => ({ group, chunk })))
    .filter(({ group, chunk }) => {
      const target = (
        chunk.assignedPendaftarName ||
        group.assignedPendaftarName ||
        group.picDisplayName
      ).trim();
      return target.toLowerCase() === pendaftarName.trim().toLowerCase();
    })
    .sort((a, b) => {
      const ao = a.chunk.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      const bo = b.chunk.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      return ao - bo;
    });

  const allFileNames = new Set(matchingChunks.map((m) => m.chunk.fileName));
  const totalRecords = matchingChunks.reduce((s, m) => s + m.chunk.recordCount, 0);
  const allBils = matchingChunks.flatMap((m) => m.chunk.bilList);
  const overallFileRange = formatChunksFileRange(matchingChunks.map((m) => m.chunk));
  const overallBilRange = formatNumberRanges(allBils);

  const picMap = new Map<string, SplitFileChunk[]>();
  for (const { group, chunk } of matchingChunks) {
    const pic = (chunk.sourcePicLabel || group.picDisplayName).trim();
    const list = picMap.get(pic) || [];
    list.push(chunk);
    picMap.set(pic, list);
  }

  // Sheet 1: Pendaftar summary by PIC
  const wsSummary = wb.addWorksheet(`Ringkasan_${safeSheetTag}`, {
    views: [{ state: 'frozen', ySplit: 2 }],
  });
  wsSummary.columns = [
    { width: 8 },
    { width: 22 },
    { width: 22 },
    { width: 16 },
    { width: 18 },
    { width: 32 },
    { width: 32 },
  ];

  const titleRow = wsSummary.addRow([
    `LAPORAN AGIHAN DATA PENDAFTAR: ${pendaftarName.toUpperCase()}`,
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  styleReportSectionTitleRow(titleRow, 7, 'FFE2E8F0');
  wsSummary.mergeCells(titleRow.number, 1, titleRow.number, 7);

  const headerRow = wsSummary.addRow([
    'No.',
    'Nama Pendaftar',
    'Nama PIC Asal',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(headerRow, 'FF0F766E');

  let picIdx = 1;
  for (const [picName, chunks] of picMap.entries()) {
    const picRecords = chunks.reduce((s, c) => s + c.recordCount, 0);
    const picBils = chunks.flatMap((c) => c.bilList);
    const row = wsSummary.addRow([
      picIdx++,
      pendaftarName,
      picName,
      chunks.length,
      picRecords,
      formatChunksFileRange(chunks),
      formatNumberRanges(picBils),
    ]);
    styleReportDataRow(row, [4, 5]);
  }

  const totalRow = wsSummary.addRow([
    '',
    `JUMLAH (${pendaftarName})`,
    `${picMap.size} PIC`,
    matchingChunks.length,
    totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(totalRow, [4, 5]);

  // Sheet 2: KPPU files for this Pendaftar
  const wsFiles = wb.addWorksheet(`Senarai_Fail_${safeSheetTag}`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsFiles.columns = [
    { width: 8 },
    { width: 20 },
    { width: 20 },
    { width: 18 },
    { width: 18 },
    { width: 28 },
    { width: 26 },
    { width: 38 },
  ];

  const fileHeader = wsFiles.addRow([
    'No.',
    'Nama Fail Excel',
    'Nama Pendaftar',
    'PIC Asal',
    'Jumlah Data Fail',
    'Julat Bil Data Asal',
    'Baris Excel Asal',
    'Senarai Penuh No. Bil Asal',
  ]);
  fileHeader.height = 24;
  fileHeader.eachCell((cell, colNum) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: colNum === 1 ? 'center' : colNum === 5 ? 'right' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  matchingChunks.forEach(({ group, chunk }, idx) => {
    const bilListText =
      chunk.bilList.length > 500
        ? `${chunk.bilSummary} (${chunk.bilList.length} rekod)`
        : chunk.bilList.join(', ');
    const row = wsFiles.addRow([
      idx + 1,
      chunk.fileName,
      pendaftarName,
      chunk.sourcePicLabel || group.picDisplayName,
      chunk.recordCount,
      chunk.bilSummary,
      chunk.excelRowSummary,
      bilListText,
    ]);
    row.eachCell((cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
      cell.alignment = {
        vertical: 'top',
        horizontal: colNum === 1 ? 'center' : colNum === 5 ? 'right' : 'left',
        wrapText: true,
      };
    });
  });

  const fileTotalRow = wsFiles.addRow([
    '',
    `JUMLAH (${matchingChunks.length} fail)`,
    pendaftarName,
    `${picMap.size} PIC`,
    totalRecords,
    overallBilRange,
    '-',
    '-',
  ]);
  styleReportTotalRow(fileTotalRow, [5]);

  // Sheet 3: Bil log for this Pendaftar
  const wsLog = wb.addWorksheet(`Log_Bil_${safeSheetTag}`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsLog.columns = [
    { width: 14 },
    { width: 16 },
    { width: 24 },
    { width: 18 },
    { width: 20 },
    { width: 24 },
    { width: 18 },
  ];

  const colAHeader = analysis.columnHeaders[0] || 'Kolum A';
  const logHeader = wsLog.addRow([
    'Bil Data Asal',
    'Baris Excel Asal',
    `Kolum A (${colAHeader})`,
    'PIC Asal',
    'Nama Pendaftar',
    'Fail Excel Diterima',
    'Susunan Dalam Fail',
  ]);
  logHeader.height = 24;
  logHeader.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  for (const entry of summary.allocationLog) {
    if (!allFileNames.has(entry.fileName)) continue;
    const row = wsLog.addRow([
      entry.bilNumber,
      entry.excelRowNumber,
      entry.colAValue || '-',
      entry.sourcePicLabel || entry.picDisplayName,
      pendaftarName,
      entry.fileName,
      entry.recordInFile,
    ]);
    row.eachCell((cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: colNum === 1 || colNum === 2 || colNum === 7 ? 'center' : 'left',
      };
    });
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

export async function generatePendaftarZipBlob(
  analysis: SheetAnalysis,
  summary: SplitSummary,
  pendaftarName: string,
  transformOptions: RowTransformOptions = DEFAULT_ROW_TRANSFORM_OPTIONS
): Promise<Blob> {
  const zip = new JSZip();
  const safePendaftar = sanitizeFileNamePart(pendaftarName);
  const reportBytes = await buildPendaftarReportBytes(analysis, summary, pendaftarName);
  zip.file(`00_Laporan_${safePendaftar}.xlsx`, reportBytes);

  const matchingChunks = summary.groups
    .flatMap((group) => group.chunks)
    .filter(
      (chunk) =>
        (chunk.assignedPendaftarName || '').trim().toLowerCase() ===
        pendaftarName.trim().toLowerCase()
    )
    .sort((a, b) => {
      const ao = a.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      const bo = b.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
      return ao - bo;
    });

  for (let i = 0; i < matchingChunks.length; i++) {
    const chunk = matchingChunks[i];
    const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
    zip.file(`${chunk.safePicName}/${chunk.fileName}`, bytes);
    if ((i + 1) % 6 === 0) {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  }

  return zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

export async function generatePicZipBlob(
  analysis: SheetAnalysis,
  group: PicGroup,
  transformOptions: RowTransformOptions = DEFAULT_ROW_TRANSFORM_OPTIONS
): Promise<Blob> {
  const zip = new JSZip();
  for (let i = 0; i < group.chunks.length; i++) {
    const chunk = group.chunks[i];
    const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
    zip.file(chunk.fileName, bytes);
    if ((i + 1) % 6 === 0) {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  }
  return zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

export async function generateAllZipBlob(
  analysis: SheetAnalysis,
  summary: SplitSummary,
  zipStructureMode: ZipStructureMode,
  includeAllocationReport: boolean,
  onProgress?: (completed: number, total: number, currentFile: string) => void,
  transformOptions: RowTransformOptions = DEFAULT_ROW_TRANSFORM_OPTIONS
): Promise<Blob> {
  const masterZip = new JSZip();

  const pendaftarBuckets = new Map<
    string,
    { pendaftarName: string; minOrder: number; chunks: SplitFileChunk[] }
  >();
  const unmappedGroups: PicGroup[] = [];

  for (const group of summary.groups) {
    const hasPendaftar = group.chunks.some((c) => Boolean(c.assignedPendaftarName));
    if (!hasPendaftar) {
      unmappedGroups.push(group);
      continue;
    }
    for (const chunk of group.chunks) {
      const pName = (chunk.assignedPendaftarName || '').trim();
      if (!pName) continue;
      let entry = pendaftarBuckets.get(pName);
      const orderVal = chunk.pendaftarOrder ?? Number.MAX_SAFE_INTEGER;
      if (!entry) {
        entry = { pendaftarName: pName, minOrder: orderVal, chunks: [] };
        pendaftarBuckets.set(pName, entry);
      } else if (orderVal < entry.minOrder) {
        entry.minOrder = orderVal;
      }
      entry.chunks.push(chunk);
    }
  }

  const orderedPendaftarList = Array.from(pendaftarBuckets.values()).sort(
    (a, b) => a.minOrder - b.minOrder
  );

  const reportTasks = includeAllocationReport
    ? 1 + orderedPendaftarList.length
    : 0;
  const total = summary.totalFiles + reportTasks;
  let completed = 0;

  if (includeAllocationReport) {
    const reportBytes = await buildAllocationReportBytes(analysis, summary);
    const reportFileName = '00_Laporan_Terperinci_PIC_Pendaftar.xlsx';
    masterZip.file(reportFileName, reportBytes);
    completed += 1;
    if (onProgress) {
      onProgress(completed, total, reportFileName);
    }
  }

  const isSingleAllDataGroup =
    summary.groups.length === 1 && summary.groups[0].key === '__ALL_DATA__';

  if (orderedPendaftarList.length > 0) {
    for (const pEntry of orderedPendaftarList) {
      const safePendaftar = sanitizeFileNamePart(pEntry.pendaftarName);
      const sortedChunks = [...pEntry.chunks].sort((a, b) => {
        const ao = a.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
        const bo = b.sequenceOrder ?? Number.MAX_SAFE_INTEGER;
        return ao - bo;
      });

      let pendaftarReportBytes: Uint8Array | null = null;
      if (includeAllocationReport) {
        pendaftarReportBytes = await buildPendaftarReportBytes(
          analysis,
          summary,
          pEntry.pendaftarName
        );
        const rootReportName = `00_Laporan_Pendaftar_${safePendaftar}.xlsx`;
        masterZip.file(rootReportName, pendaftarReportBytes);
        completed += 1;
        if (onProgress) {
          onProgress(completed, total, rootReportName);
        }
      }

      if (zipStructureMode === 'pic-zips') {
        const pendaftarZip = new JSZip();
        if (pendaftarReportBytes) {
          pendaftarZip.file(`00_Laporan_${safePendaftar}.xlsx`, pendaftarReportBytes);
        }
        for (const chunk of sortedChunks) {
          const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
          pendaftarZip.file(`${chunk.safePicName}/${chunk.fileName}`, bytes);
          completed += 1;
          if (onProgress) {
            onProgress(
              completed,
              total,
              `${safePendaftar}.zip → ${chunk.safePicName}/${chunk.fileName}`
            );
          }
          if (completed % 5 === 0) {
            await new Promise((resolve) => setTimeout(resolve, 0));
          }
        }
        const pendaftarZipBytes = await pendaftarZip.generateAsync({
          type: 'uint8array',
          compression: 'DEFLATE',
          compressionOptions: { level: 6 },
        });
        masterZip.file(`${safePendaftar}.zip`, pendaftarZipBytes);
      } else if (zipStructureMode === 'pic-folders') {
        if (pendaftarReportBytes) {
          masterZip.file(
            `${safePendaftar}/00_Laporan_${safePendaftar}.xlsx`,
            pendaftarReportBytes
          );
        }
        for (const chunk of sortedChunks) {
          const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
          masterZip.file(`${safePendaftar}/${chunk.safePicName}/${chunk.fileName}`, bytes);
          completed += 1;
          if (onProgress) {
            onProgress(
              completed,
              total,
              `${safePendaftar}/${chunk.safePicName}/${chunk.fileName}`
            );
          }
          if (completed % 5 === 0) {
            await new Promise((resolve) => setTimeout(resolve, 0));
          }
        }
      } else {
        for (const chunk of sortedChunks) {
          const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
          masterZip.file(chunk.fileName, bytes);
          completed += 1;
          if (onProgress) {
            onProgress(completed, total, chunk.fileName);
          }
          if (completed % 5 === 0) {
            await new Promise((resolve) => setTimeout(resolve, 0));
          }
        }
      }
    }
  }

  // Also package any unmapped / non-pendaftar groups
  if (unmappedGroups.length > 0) {
    if (zipStructureMode === 'pic-zips' && !isSingleAllDataGroup) {
      for (const group of unmappedGroups) {
        const picZip = new JSZip();
        for (const chunk of group.chunks) {
          const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
          picZip.file(chunk.fileName, bytes);
          completed += 1;
          if (onProgress) {
            onProgress(completed, total, `${group.safePicName}.zip → ${chunk.fileName}`);
          }
          if (completed % 5 === 0) {
            await new Promise((resolve) => setTimeout(resolve, 0));
          }
        }
        const picZipBytes = await picZip.generateAsync({
          type: 'uint8array',
          compression: 'DEFLATE',
          compressionOptions: { level: 6 },
        });
        masterZip.file(`${group.safePicName}.zip`, picZipBytes);
      }
    } else {
      const allChunks = unmappedGroups.flatMap((g) => g.chunks);
      for (let i = 0; i < allChunks.length; i++) {
        const chunk = allChunks[i];
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        const zipPath =
          zipStructureMode === 'pic-folders' && !isSingleAllDataGroup
            ? `${chunk.safePicName}/${chunk.fileName}`
            : chunk.fileName;
        masterZip.file(zipPath, bytes);
        completed += 1;

        if (onProgress) {
          onProgress(completed, total, chunk.fileName);
        }

        if ((i + 1) % 5 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }
    }
  }

  return masterZip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

export function triggerDownloadBlob(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}
