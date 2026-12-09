import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';

export const COLUMN_COUNT_A_TO_V = 22; // Columns A (1) through V (22)
export const COL_INDEX_M = 12; // 0-based Column M
export const COL_INDEX_N = 13; // 0-based Column N
export const COL_INDEX_O = 14; // 0-based Column O
export const COL_INDEX_P = 15; // 0-based Column P
export const COL_INDEX_S = 18; // 0-based Column S (PIC)
export const COL_INDEX_V = 21; // 0-based Column V (Pendaftar)

export const DEFAULT_MAX_RECORDS_PER_FILE = 50;
export const DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT = 48;
export const DEFAULT_PENDAFTAR_SPLIT_NAMES = 'Liza';

export const COLUMN_LETTERS_A_TO_V = Array.from({ length: COLUMN_COUNT_A_TO_V }, (_, i) =>
  String.fromCharCode(65 + i)
);

export type DataSourceMode = 'auto-distribute' | 'from-column';
export type EqualDistributionMethod = 'equal-records' | 'blocks-of-50';
export type FileNamingMode = 'sequential-prefix' | 'prefix-with-pic' | 'pic-default';
export type ZipStructureMode = 'pendaftar-zips' | 'pendaftar-folders' | 'flat';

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

export interface SplitConfig {
  headerRowNumber: number; // 1-based, default 1
  picColumnIndex: number; // 0-based, default 18 (Kolum S)
  pendaftarTargetColumnIndex: number; // 0-based, default 21 (Kolum V)
  maxRecordsPerFile: number; // default 50
  dataSourceMode: DataSourceMode;
  equalDistributionMethod: EqualDistributionMethod;
  customTeamNamesText: string; // Optional override; if blank, follows rules + split pool
  writePicToSourceColumn: boolean; // Write PIC into Kolum S when auto-distributing
  writePendaftarToTargetColumn: boolean; // Write Pendaftar (Don/Nawal/Zarif) into Kolum V
  caseInsensitivePic: boolean;
  pendaftarRules: PendaftarRule[];
  pendaftarSplitNamesText: string;
  pendaftarSplitFileCount: number; // default 48
  fileNamingMode: FileNamingMode;
  fileLabelPrefix: string; // default KPPU
  zipStructureMode: ZipStructureMode;
  includeAllocationReport: boolean;
  transformOptions: RowTransformOptions;
}

export interface CellSnapshot {
  value: ExcelJS.CellValue;
  style: Partial<ExcelJS.Style>;
}

export interface RowHorizontalMerge {
  left: number; // 1-based column (1..22)
  right: number;
}

export interface ParsedRow {
  sourceRowNumber: number; // 1-based Excel row number
  sourceRecordNumber: number; // 1-based Bil (1, 2, 3...)
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
  cells: (CellSnapshot | null)[];
  displayValues: string[];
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
  sourcePicLabel: string;
  assignedPendaftarName?: string;
  pendaftarOrder: number;
  sequenceOrder: number;
  partNumber: number;
  totalParts: number;
  fileName: string;
  folderPath: string;
  recordCount: number;
  startRecordIndex: number;
  endRecordIndex: number;
  bilList: number[];
  bilSummary: string;
  excelRowSummary: string;
  rows: ParsedRow[];
  writeSourcePicColIndex?: number;
  writePendaftarColIndex?: number;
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
  sourcePicLabel: string;
  pendaftarName: string;
  isBlankPic: boolean;
  fileName: string;
  partNumber: number;
  totalParts: number;
  recordInFile: number;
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

export interface SplitSummary {
  totalRecords: number;
  totalPics: number;
  totalFiles: number;
  picsOverLimit: number;
  blankPicRecords: number;
  groups: PicGroup[];
  allocationLog: BilAllocationEntry[];
  pendaftarRows: PendaftarBreakdownRow[];
  picRows: PicBreakdownSummaryRow[];
  picToPendaftarRows: PicToPendaftarRow[];
}

// ============================================================================
// Parsing & Name Helpers
// ============================================================================

export function parseNameList(text: string): string[] {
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

export function getOrderedTeamNames(
  rules: PendaftarRule[],
  splitNamesText: string,
  customTeamNamesText?: string
): string[] {
  if (customTeamNamesText && customTeamNamesText.trim() !== '') {
    return parseNameList(customTeamNamesText);
  }
  const names: string[] = [];
  const seen = new Set<string>();
  for (const rule of rules) {
    if (!rule.pendaftarName.trim()) continue;
    for (const member of parseNameList(rule.memberNamesText)) {
      const key = member.toLowerCase();
      if (!seen.has(key)) {
        seen.add(key);
        names.push(member);
      }
    }
  }
  for (const splitName of parseNameList(splitNamesText)) {
    const key = splitName.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      names.push(splitName);
    }
  }
  return names;
}

function expandNameWithAliases(name: string): string[] {
  const clean = name.trim();
  if (!clean) return [];
  const lower = clean.toLowerCase();
  if (lower === 'ashawina') return ['Ashawina', 'Ashwina'];
  if (lower === 'ashwina') return ['Ashwina', 'Ashawina'];
  return [clean];
}

export function matchPicNameList(rawPic: string, candidateNames: string[]): boolean {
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

export function sanitizeFileNamePart(name: string): string {
  const cleaned = name
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');

  return cleaned ? cleaned.slice(0, 80) : 'Tiada_PIC';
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

export function formatChunksFileRange(chunks: SplitFileChunk[]): string {
  if (chunks.length === 0) return '-';
  if (chunks.length === 1) return chunks[0].fileName;

  const parsed = chunks.map((c) => {
    const m = /^(.*?)(\d+)(\.[^.]+)$/.exec(c.fileName);
    return m ? { prefix: m[1], num: parseInt(m[2], 10), ext: m[3] } : null;
  });

  if (parsed.every((p) => p !== null)) {
    const items = parsed as Array<{ prefix: string; num: number; ext: string }>;
    const segments: string[] = [];
    let segStart = items[0];
    let segEnd = items[0];

    for (let i = 1; i < items.length; i++) {
      const curr = items[i];
      if (
        curr.prefix === segEnd.prefix &&
        curr.ext === segEnd.ext &&
        curr.num === segEnd.num + 1
      ) {
        segEnd = curr;
      } else {
        segments.push(
          segStart.num === segEnd.num
            ? `${segStart.prefix}${segStart.num}`
            : `${segStart.prefix}${segStart.num}–${segEnd.prefix}${segEnd.num}`
        );
        segStart = curr;
        segEnd = curr;
      }
    }
    segments.push(
      segStart.num === segEnd.num
        ? `${segStart.prefix}${segStart.num}`
        : `${segStart.prefix}${segStart.num}–${segEnd.prefix}${segEnd.num}`
    );

    if (segments.length === 1 && chunks.length > 2) {
      return `${chunks[0].fileName} – ${chunks[chunks.length - 1].fileName}`;
    }
    return segments.join(', ');
  }

  return chunks.length <= 3
    ? chunks.map((c) => c.fileName).join(', ')
    : `${chunks[0].fileName} – ${chunks[chunks.length - 1].fileName}`;
}

export function formatGroupFileRange(group: PicGroup): string {
  return formatChunksFileRange(group.chunks);
}

// ============================================================================
// Column M–P Transformations
// ============================================================================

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
  sourcePicColIndex?: number,
  sourcePicName?: string,
  pendaftarColIndex?: number,
  pendaftarName?: string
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
    pendaftarColIndex !== undefined &&
    pendaftarName !== undefined &&
    pendaftarColIndex >= 0 &&
    pendaftarColIndex < COLUMN_COUNT_A_TO_V
  ) {
    values[pendaftarColIndex] = pendaftarName;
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

// ============================================================================
// Excel Reading & Analysis
// ============================================================================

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
      cellStyles: true,
    });
    await workbook.xlsx.load(convertedBuffer);
  }

  const sheetNames = workbook.worksheets.map((ws) => ws.name);
  if (sheetNames.length === 0) {
    throw new Error('Fail tidak mengandungi sebarang helaian (sheet) yang sah.');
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
  headerRowNumber = 1
): SheetAnalysis {
  const ws = workbook.getWorksheet(sheetName);
  if (!ws) {
    throw new Error(`Helaian "${sheetName}" tidak ditemui.`);
  }

  const safeHeaderRow = Math.max(1, Math.floor(headerRowNumber));
  const rowCount = ws.rowCount;

  const columns: ColumnSnapshot[] = [];
  for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
    const col = ws.getColumn(c);
    columns.push({
      width: col.width,
      hidden: col.hidden,
      outlineLevel: col.outlineLevel,
      style: col.style ? deepClone(col.style) : undefined,
    });
  }

  const headerMerges: CellRangeRect[] = [];
  const rowHorizontalMergesMap = new Map<number, RowHorizontalMerge[]>();
  const rawMergeModel = (ws.model as { merges?: string[] } | undefined)?.merges || [];

  for (const rangeStr of rawMergeModel) {
    const rect = parseA1Range(rangeStr);
    if (!rect) continue;
    if (rect.left > COLUMN_COUNT_A_TO_V) continue;

    const clampedRight = Math.min(COLUMN_COUNT_A_TO_V, rect.right);
    if (rect.bottom <= safeHeaderRow) {
      headerMerges.push({
        top: rect.top,
        left: rect.left,
        bottom: rect.bottom,
        right: clampedRight,
      });
    } else if (rect.top > safeHeaderRow && rect.top === rect.bottom && clampedRight > rect.left) {
      const existing = rowHorizontalMergesMap.get(rect.top) || [];
      existing.push({ left: rect.left, right: clampedRight });
      rowHorizontalMergesMap.set(rect.top, existing);
    }
  }

  const captureRow = (rowNum: number, recordNum: number): ParsedRow | null => {
    const row = ws.getRow(rowNum);
    const cells: (CellSnapshot | null)[] = [];
    const displayValues: string[] = [];
    let hasContent = false;

    for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
      const cell = row.getCell(c);
      const val = cell.value;
      const disp = extractDisplayText(cell);
      const hasVal = val !== null && val !== undefined && disp.trim() !== '';
      const hasStyle =
        cell.style &&
        (Boolean(cell.style.fill && (cell.style.fill as ExcelJS.FillPattern).pattern) ||
          Boolean(cell.style.border) ||
          Boolean(cell.style.font));

      if (hasVal) {
        hasContent = true;
      }

      if (val !== null && val !== undefined) {
        cells.push({
          value: deepClone(val),
          style: cell.style ? deepClone(cell.style) : {},
        });
      } else if (hasStyle) {
        cells.push({
          value: null,
          style: deepClone(cell.style),
        });
      } else {
        cells.push(null);
      }

      displayValues.push(disp);
    }

    if (!hasContent && rowNum > safeHeaderRow) {
      return null;
    }

    return {
      sourceRowNumber: rowNum,
      sourceRecordNumber: recordNum,
      height: row.height,
      hidden: row.hidden,
      outlineLevel: row.outlineLevel,
      cells,
      displayValues,
      horizontalMerges: rowHorizontalMergesMap.get(rowNum) || [],
    };
  };

  const headerRows: ParsedRow[] = [];
  for (let r = 1; r <= Math.min(safeHeaderRow, rowCount); r++) {
    const captured = captureRow(r, 0);
    if (captured) {
      headerRows.push(captured);
    } else {
      headerRows.push({
        sourceRowNumber: r,
        sourceRecordNumber: 0,
        cells: Array(COLUMN_COUNT_A_TO_V).fill(null),
        displayValues: Array(COLUMN_COUNT_A_TO_V).fill(''),
        horizontalMerges: [],
      });
    }
  }

  const activeHeaderRow = headerRows[headerRows.length - 1];
  const columnHeaders = COLUMN_LETTERS_A_TO_V.map((letter, idx) => {
    const text = activeHeaderRow?.displayValues[idx]?.trim() || '';
    return text || `Kolum ${letter}`;
  });

  const dataRows: ParsedRow[] = [];
  let recordSeq = 1;
  for (let r = safeHeaderRow + 1; r <= rowCount; r++) {
    const captured = captureRow(r, recordSeq);
    if (captured) {
      dataRows.push(captured);
      recordSeq += 1;
    }
  }

  let clonedAutoFilter: ExcelJS.AutoFilter | undefined;
  if (ws.autoFilter) {
    clonedAutoFilter = deepClone(ws.autoFilter);
  }

  const workbookThemes = (workbook as unknown as { _themes?: unknown })._themes;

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
    autoFilter: clonedAutoFilter,
    themes: workbookThemes ? deepClone(workbookThemes) : undefined,
  };
}

export function detectPicColumn(
  analysis: SheetAnalysis,
  preferredColIndex: number,
  rules: PendaftarRule[],
  splitNamesText: string
): { columnIndex: number; foundTeamNames: boolean; hasAnyPicValues: boolean } {
  const allTeamNames = getOrderedTeamNames(rules, splitNamesText);

  const countTeamMatches = (colIdx: number): number => {
    let matches = 0;
    for (const row of analysis.dataRows) {
      const val = row.displayValues[colIdx] || '';
      if (val && matchPicNameList(val, allTeamNames)) {
        matches += 1;
      }
    }
    return matches;
  };

  if (allTeamNames.length > 0) {
    if (countTeamMatches(preferredColIndex) > 0) {
      return {
        columnIndex: preferredColIndex,
        foundTeamNames: true,
        hasAnyPicValues: true,
      };
    }

    let bestCol = preferredColIndex;
    let bestCount = 0;
    for (let colIdx = 0; colIdx < COLUMN_COUNT_A_TO_V; colIdx++) {
      if (colIdx === preferredColIndex) continue;
      const count = countTeamMatches(colIdx);
      if (count > bestCount) {
        bestCount = count;
        bestCol = colIdx;
      }
    }
    if (bestCount > 0) {
      return {
        columnIndex: bestCol,
        foundTeamNames: true,
        hasAnyPicValues: true,
      };
    }
  }

  const preferredHasValues = analysis.dataRows.some(
    (r) => (r.displayValues[preferredColIndex] || '').trim() !== ''
  );

  return {
    columnIndex: preferredColIndex,
    foundTeamNames: false,
    hasAnyPicValues: preferredHasValues,
  };
}

// ============================================================================
// Grouping & Splitting Engine
// ============================================================================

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

interface ChunkDraft {
  sourcePicLabel: string;
  assignedPendaftarName?: string;
  pendaftarOrder: number;
  sequenceOrder: number;
  rows: ParsedRow[];
}

function buildGroupFromDrafts(
  key: string,
  picDisplayName: string,
  uniqueSafeName: string,
  isBlankPic: boolean,
  drafts: ChunkDraft[],
  config: SplitConfig,
  allocationLog: BilAllocationEntry[],
  writeSourcePicColIndex?: number,
  writePendaftarColIndex?: number,
  assignedPendaftarSummary?: string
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
        sourcePicLabel,
        pendaftarName: pendaftarLabel,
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
        ? config.zipStructureMode === 'pendaftar-zips'
          ? `${safePendaftar}.zip/${uniqueSafeName}/${fileName}`
          : config.zipStructureMode === 'pendaftar-folders'
          ? `${safePendaftar}/${uniqueSafeName}/${fileName}`
          : fileName
        : config.zipStructureMode === 'pendaftar-zips'
        ? `${uniqueSafeName}.zip/${fileName}`
        : config.zipStructureMode === 'pendaftar-folders'
        ? `${uniqueSafeName}/${fileName}`
        : fileName,
      recordCount: sliceRows.length,
      startRecordIndex,
      endRecordIndex,
      bilList,
      bilSummary: formatNumberRanges(bilList),
      excelRowSummary: formatNumberRanges(excelRowList),
      rows: sliceRows,
      writeSourcePicColIndex,
      writePendaftarColIndex: draft.assignedPendaftarName ? writePendaftarColIndex : undefined,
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

  const orderedEntries: Array<{ group: PicGroup; chunk: SplitFileChunk }> = [];
  for (const group of groups) {
    for (const chunk of group.chunks) {
      orderedEntries.push({ group, chunk });
    }
  }
  orderedEntries.sort((a, b) => a.chunk.sequenceOrder - b.chunk.sequenceOrder);

  const bilToFileName = new Map<number, string>();
  let globalSeq = 1;

  for (const { chunk } of orderedEntries) {
    const nextName =
      mode === 'prefix-with-pic'
        ? `${cleanPrefix}${globalSeq}_${chunk.safePicName}.xlsx`
        : `${cleanPrefix}${globalSeq}.xlsx`;

    chunk.fileName = nextName;
    const safePendaftar = chunk.assignedPendaftarName
      ? sanitizeFileNamePart(chunk.assignedPendaftarName)
      : undefined;

    chunk.folderPath = safePendaftar
      ? config.zipStructureMode === 'pendaftar-zips'
        ? `${safePendaftar}.zip/${chunk.safePicName}/${nextName}`
        : config.zipStructureMode === 'pendaftar-folders'
        ? `${safePendaftar}/${chunk.safePicName}/${nextName}`
        : nextName
      : config.zipStructureMode === 'pendaftar-zips'
      ? `${chunk.safePicName}.zip/${nextName}`
      : config.zipStructureMode === 'pendaftar-folders'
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

function buildBreakdownTables(groups: PicGroup[]): {
  pendaftarRows: PendaftarBreakdownRow[];
  picRows: PicBreakdownSummaryRow[];
  picToPendaftarRows: PicToPendaftarRow[];
} {
  const orderedEntries: Array<{
    pendaftarName: string;
    pendaftarOrder: number;
    sourcePicName: string;
    chunk: SplitFileChunk;
  }> = [];

  for (const group of groups) {
    for (const chunk of group.chunks) {
      const pendaftarName = (
        chunk.assignedPendaftarName ||
        group.assignedPendaftarName ||
        group.picDisplayName
      ).trim();
      const sourcePicName = (chunk.sourcePicLabel || group.picDisplayName).trim();
      orderedEntries.push({
        pendaftarName,
        pendaftarOrder: chunk.pendaftarOrder,
        sourcePicName,
        chunk,
      });
    }
  }
  orderedEntries.sort((a, b) => a.chunk.sequenceOrder - b.chunk.sequenceOrder);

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

  return { pendaftarRows, picRows, picToPendaftarRows };
}

export function groupAndSplitRecords(
  analysis: SheetAnalysis,
  config: SplitConfig
): SplitSummary {
  const maxPerFile = Math.max(1, Math.floor(config.maxRecordsPerFile || DEFAULT_MAX_RECORDS_PER_FILE));
  const picCol = Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.picColumnIndex));
  const targetPendaftarCol = config.writePendaftarToTargetColumn
    ? Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.pendaftarTargetColumnIndex))
    : undefined;

  const activeRules = (config.pendaftarRules || []).filter(
    (r) => r.pendaftarName.trim() !== ''
  );
  const parsedBuckets = activeRules.map((rule, ruleIdx) => ({
    id: rule.id,
    pendaftarOrder: ruleIdx,
    pendaftarName: rule.pendaftarName.trim(),
    memberNames: parseNameList(rule.memberNamesText),
  }));
  const splitPoolNames = parseNameList(config.pendaftarSplitNamesText || '');
  const targetSplitFiles =
    typeof config.pendaftarSplitFileCount === 'number'
      ? config.pendaftarSplitFileCount
      : DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT;

  const allocationLog: BilAllocationEntry[] = [];
  const usedSafeNames = new Map<string, number>();
  const getUniqueSafeName = (rawName: string): string => {
    const base = sanitizeFileNamePart(rawName);
    const count = usedSafeNames.get(base.toLowerCase()) || 0;
    usedSafeNames.set(base.toLowerCase(), count + 1);
    return count === 0 ? base : `${base}_${count + 1}`;
  };

  const groups: PicGroup[] = [];
  let blankPicRecords = 0;
  let seqOrder = 0;

  if (config.dataSourceMode === 'auto-distribute') {
    const teamNames = getOrderedTeamNames(
      activeRules,
      config.pendaftarSplitNamesText,
      config.customTeamNamesText
    );
    const totalRecords = analysis.dataRows.length;

    if (teamNames.length === 0 || totalRecords === 0) {
      return {
        totalRecords,
        totalPics: 0,
        totalFiles: 0,
        picsOverLimit: 0,
        blankPicRecords: 0,
        groups: [],
        allocationLog: [],
        pendaftarRows: [],
        picRows: [],
        picToPendaftarRows: [],
      };
    }

    const writeSourceCol = config.writePicToSourceColumn ? picCol : undefined;
    const count = teamNames.length;
    const slicesPerPerson: ParsedRow[][][] = Array.from({ length: count }, () => []);

    if (config.equalDistributionMethod === 'blocks-of-50') {
      const allBlocks: ParsedRow[][] = [];
      for (let i = 0; i < totalRecords; i += maxPerFile) {
        allBlocks.push(analysis.dataRows.slice(i, i + maxPerFile));
      }
      const totalBlocks = allBlocks.length;
      const baseBlocks = Math.floor(totalBlocks / count);
      const extraBlocks = totalBlocks % count;
      let cursor = 0;
      for (let p = 0; p < count; p++) {
        const take = baseBlocks + (p < extraBlocks ? 1 : 0);
        if (take > 0) {
          slicesPerPerson[p] = allBlocks.slice(cursor, cursor + take);
          cursor += take;
        }
      }
    } else {
      const baseRecords = Math.floor(totalRecords / count);
      const extraRecords = totalRecords % count;
      let cursor = 0;
      for (let p = 0; p < count; p++) {
        const take = baseRecords + (p < extraRecords ? 1 : 0);
        if (take > 0) {
          const personRows = analysis.dataRows.slice(cursor, cursor + take);
          cursor += take;
          const personSlices: ParsedRow[][] = [];
          for (let i = 0; i < personRows.length; i += maxPerFile) {
            personSlices.push(personRows.slice(i, i + maxPerFile));
          }
          slicesPerPerson[p] = personSlices;
        }
      }
    }

    for (let p = 0; p < count; p++) {
      const personSlices = slicesPerPerson[p];
      if (personSlices.length === 0) continue;

      const name = teamNames[p];
      const uniqueSafeName = getUniqueSafeName(name);
      const isSplitPerson =
        parsedBuckets.length > 0 && matchPicNameList(name, splitPoolNames);
      const matchedBucket = !isSplitPerson
        ? parsedBuckets.find((b) => matchPicNameList(name, b.memberNames))
        : undefined;

      if (isSplitPerson) {
        const allPersonRows = personSlices.flat();
        const finalSlices =
          targetSplitFiles > 0 && personSlices.length !== targetSplitFiles
            ? sliceRowsToExactFileCount(allPersonRows, targetSplitFiles, maxPerFile)
            : personSlices;

        const drafts: ChunkDraft[] = [];
        const noteParts: string[] = [];
        const bucketCount = parsedBuckets.length;
        const baseFiles = Math.floor(finalSlices.length / bucketCount);
        const extraFiles = finalSlices.length % bucketCount;
        let fileCursor = 0;

        for (let rIdx = 0; rIdx < bucketCount; rIdx++) {
          const bucket = parsedBuckets[rIdx];
          const takeFiles = baseFiles + (rIdx < extraFiles ? 1 : 0);
          let dataCount = 0;
          for (let k = 0; k < takeFiles; k++) {
            const slice = finalSlices[fileCursor++];
            dataCount += slice.length;
            drafts.push({
              sourcePicLabel: name,
              assignedPendaftarName: bucket.pendaftarName,
              pendaftarOrder: bucket.pendaftarOrder,
              sequenceOrder: seqOrder++,
              rows: slice,
            });
          }
          if (takeFiles > 0) {
            noteParts.push(`${bucket.pendaftarName}: ${takeFiles} fail (${dataCount} data)`);
          }
        }

        const grp = buildGroupFromDrafts(
          `auto_${p}_${name}`,
          name,
          uniqueSafeName,
          false,
          drafts,
          config,
          allocationLog,
          writeSourceCol,
          targetPendaftarCol,
          parsedBuckets.map((b) => b.pendaftarName).join(', ')
        );
        if (noteParts.length > 0) {
          grp.breakdownNote = `Pendaftar: ${noteParts.join(' · ')}`;
        }
        groups.push(grp);
      } else if (matchedBucket) {
        const drafts: ChunkDraft[] = personSlices.map((slice) => ({
          sourcePicLabel: name,
          assignedPendaftarName: matchedBucket.pendaftarName,
          pendaftarOrder: matchedBucket.pendaftarOrder,
          sequenceOrder: seqOrder++,
          rows: slice,
        }));
        const grp = buildGroupFromDrafts(
          `auto_${p}_${name}`,
          name,
          uniqueSafeName,
          false,
          drafts,
          config,
          allocationLog,
          writeSourceCol,
          targetPendaftarCol,
          matchedBucket.pendaftarName
        );
        grp.breakdownNote = `Pendaftar: ${matchedBucket.pendaftarName}`;
        groups.push(grp);
      } else {
        const drafts: ChunkDraft[] = personSlices.map((slice) => ({
          sourcePicLabel: name,
          pendaftarOrder: 1000 + p,
          sequenceOrder: seqOrder++,
          rows: slice,
        }));
        groups.push(
          buildGroupFromDrafts(
            `auto_${p}_${name}`,
            name,
            uniqueSafeName,
            false,
            drafts,
            config,
            allocationLog,
            writeSourceCol,
            undefined
          )
        );
      }
    }
  } else {
    // 'from-column': group rows by existing values in PIC column, strictly ordered by team sequence
    const bucketRowsMap = new Map<
      string,
      {
        label: string;
        pendaftarName: string;
        pendaftarOrder: number;
        rows: ParsedRow[];
      }
    >();
    for (const bucket of parsedBuckets) {
      for (const mName of bucket.memberNames) {
        const key = `${bucket.id}__${mName.toLowerCase()}`;
        if (!bucketRowsMap.has(key)) {
          bucketRowsMap.set(key, {
            label: mName,
            pendaftarName: bucket.pendaftarName,
            pendaftarOrder: bucket.pendaftarOrder,
            rows: [],
          });
        }
      }
    }

    const splitPoolRows: ParsedRow[] = [];
    const unmappedMap = new Map<
      string,
      { key: string; picDisplayName: string; isBlankPic: boolean; rows: ParsedRow[] }
    >();

    for (const row of analysis.dataRows) {
      const rawValue = (row.displayValues[picCol] || '').trim();
      if (rawValue && parsedBuckets.length > 0 && matchPicNameList(rawValue, splitPoolNames)) {
        splitPoolRows.push(row);
        continue;
      }

      let matchedKey: string | null = null;
      if (rawValue) {
        for (const bucket of parsedBuckets) {
          for (const mName of bucket.memberNames) {
            if (matchPicNameList(rawValue, [mName])) {
              matchedKey = `${bucket.id}__${mName.toLowerCase()}`;
              break;
            }
          }
          if (matchedKey) break;
        }
      }

      if (matchedKey) {
        bucketRowsMap.get(matchedKey)!.rows.push(row);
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

    // Build ordered team PIC groups (Ashawina -> Rafidah -> Zihan -> Nasir -> Atiqah -> Haslyn)
    for (const [slotKey, slot] of bucketRowsMap.entries()) {
      if (slot.rows.length === 0) continue;
      const uniqueSafeName = getUniqueSafeName(slot.label);
      const drafts: ChunkDraft[] = [];
      for (let i = 0; i < slot.rows.length; i += maxPerFile) {
        drafts.push({
          sourcePicLabel: slot.label,
          assignedPendaftarName: slot.pendaftarName,
          pendaftarOrder: slot.pendaftarOrder,
          sequenceOrder: seqOrder++,
          rows: slot.rows.slice(i, i + maxPerFile),
        });
      }
      const grp = buildGroupFromDrafts(
        `col_${slotKey}`,
        slot.label,
        uniqueSafeName,
        false,
        drafts,
        config,
        allocationLog,
        undefined,
        targetPendaftarCol,
        slot.pendaftarName
      );
      grp.breakdownNote = `Pendaftar: ${slot.pendaftarName}`;
      groups.push(grp);
    }

    // Split pool (e.g. Liza -> 48 files split equally across Don, Nawal, Zarif)
    if (splitPoolRows.length > 0) {
      const splitLabel = splitPoolNames.length > 0 ? splitPoolNames.join('/') : 'Liza';
      const uniqueSafeName = getUniqueSafeName(splitLabel);
      const slices = sliceRowsToExactFileCount(splitPoolRows, targetSplitFiles, maxPerFile);
      const drafts: ChunkDraft[] = [];
      const noteParts: string[] = [];
      const bucketCount = parsedBuckets.length;

      if (bucketCount > 0) {
        const baseFiles = Math.floor(slices.length / bucketCount);
        const extraFiles = slices.length % bucketCount;
        let fileCursor = 0;

        for (let rIdx = 0; rIdx < bucketCount; rIdx++) {
          const bucket = parsedBuckets[rIdx];
          const takeFiles = baseFiles + (rIdx < extraFiles ? 1 : 0);
          let dataCount = 0;
          for (let k = 0; k < takeFiles; k++) {
            const slice = slices[fileCursor++];
            dataCount += slice.length;
            drafts.push({
              sourcePicLabel: splitLabel,
              assignedPendaftarName: bucket.pendaftarName,
              pendaftarOrder: bucket.pendaftarOrder,
              sequenceOrder: seqOrder++,
              rows: slice,
            });
          }
          if (takeFiles > 0) {
            noteParts.push(`${bucket.pendaftarName}: ${takeFiles} fail (${dataCount} data)`);
          }
        }
      } else {
        for (const slice of slices) {
          drafts.push({
            sourcePicLabel: splitLabel,
            pendaftarOrder: 900,
            sequenceOrder: seqOrder++,
            rows: slice,
          });
        }
      }

      const grp = buildGroupFromDrafts(
        `col_split_${splitLabel}`,
        splitLabel,
        uniqueSafeName,
        false,
        drafts,
        config,
        allocationLog,
        undefined,
        targetPendaftarCol,
        parsedBuckets.map((b) => b.pendaftarName).join(', ')
      );
      if (noteParts.length > 0) {
        grp.breakdownNote = `Pendaftar: ${noteParts.join(' · ')}`;
      }
      groups.push(grp);
    }

    // Any remaining PICs outside Pendaftar mapping
    const unmappedList = Array.from(unmappedMap.values()).sort((a, b) => {
      if (a.isBlankPic !== b.isBlankPic) return a.isBlankPic ? 1 : -1;
      return a.picDisplayName.localeCompare(b.picDisplayName, 'ms', { sensitivity: 'base' });
    });

    unmappedList.forEach((ugrp, idx) => {
      const uniqueSafeName = getUniqueSafeName(ugrp.isBlankPic ? 'Tiada_PIC' : ugrp.picDisplayName);
      const drafts: ChunkDraft[] = [];
      for (let i = 0; i < ugrp.rows.length; i += maxPerFile) {
        drafts.push({
          sourcePicLabel: ugrp.picDisplayName,
          pendaftarOrder: 1000 + idx,
          sequenceOrder: seqOrder++,
          rows: ugrp.rows.slice(i, i + maxPerFile),
        });
      }
      const grp = buildGroupFromDrafts(
        ugrp.key,
        ugrp.picDisplayName,
        uniqueSafeName,
        ugrp.isBlankPic,
        drafts,
        config,
        allocationLog
      );
      if (parsedBuckets.length > 0) {
        grp.breakdownNote = 'PIC di luar senarai Pendaftar';
      }
      groups.push(grp);
    });
  }

  applyGlobalFileNaming(groups, allocationLog, config);
  allocationLog.sort((a, b) => a.bilNumber - b.bilNumber);

  const totalFiles = groups.reduce((sum, g) => sum + g.chunks.length, 0);
  const picsOverLimit = groups.filter((g) => g.totalRecords > maxPerFile).length;
  const breakdown = buildBreakdownTables(groups);

  return {
    totalRecords: analysis.dataRows.length,
    totalPics: groups.length,
    totalFiles,
    picsOverLimit,
    blankPicRecords,
    groups,
    allocationLog,
    ...breakdown,
  };
}

// ============================================================================
// Excel Output Writers (Data Files + Reports + ZIPs)
// ============================================================================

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
      (chunk.writePendaftarColIndex !== undefined && colIdx === chunk.writePendaftarColIndex) ||
      (chunk.writeSourcePicColIndex !== undefined && colIdx === chunk.writeSourcePicColIndex)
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
      const isPendaftarCol =
        !isHeaderRow &&
        chunk.writePendaftarColIndex !== undefined &&
        colIdx === chunk.writePendaftarColIndex &&
        Boolean(chunk.assignedPendaftarName);
      const isSourcePicCol =
        !isHeaderRow &&
        !isPendaftarCol &&
        chunk.writeSourcePicColIndex !== undefined &&
        colIdx === chunk.writeSourcePicColIndex;

      const isMPDataCol =
        !isHeaderRow && colIdx >= COL_INDEX_M && colIdx <= COL_INDEX_P;

      const isCleanedColN =
        !isHeaderRow && colIdx === COL_INDEX_N && Boolean(seksyenResult?.cleanedN);
      const isFilledColO =
        !isHeaderRow && colIdx === COL_INDEX_O && Boolean(seksyenResult?.filledO);
      const isStrippedColM =
        !isHeaderRow && colIdx === COL_INDEX_M && transformOptions.stripLeadingZerosColM;

      const applyStdMP = isMPDataCol && transformOptions.standardizeMPColumns;

      if (!snap && !isPendaftarCol && !isSourcePicCol && !isFilledColO) continue;

      const outCell = outRow.getCell(c);
      let overrideStyle: Partial<ExcelJS.Style> | undefined;
      let nextValue: ExcelJS.CellValue = snap ? cloneCellValueForExport(snap.value) : null;

      if (isPendaftarCol) {
        nextValue = chunk.assignedPendaftarName || chunk.picDisplayName;
        if (!snap) {
          const fallbackStyle =
            srcRow.cells[COL_INDEX_S]?.style ||
            srcRow.cells[colIdx - 1]?.style ||
            srcRow.cells[0]?.style;
          if (fallbackStyle) overrideStyle = deepClone(fallbackStyle);
        }
      } else if (isSourcePicCol) {
        nextValue = chunk.sourcePicLabel || chunk.picDisplayName;
        if (!snap) {
          const fallbackStyle =
            srcRow.cells[COL_INDEX_S]?.style ||
            srcRow.cells[colIdx - 1]?.style ||
            srcRow.cells[0]?.style;
          if (fallbackStyle) overrideStyle = deepClone(fallbackStyle);
        }
      } else if (isCleanedColN && seksyenResult) {
        nextValue = seksyenResult.newN === '' ? null : seksyenResult.newN;
      } else if (isFilledColO && seksyenResult) {
        nextValue = seksyenResult.newO === '' ? null : seksyenResult.newO.toUpperCase();
        if (!snap && srcRow.cells[COL_INDEX_N]?.style) {
          overrideStyle = deepClone(srcRow.cells[COL_INDEX_N]!.style);
        }
      } else if (isStrippedColM && snap) {
        const colMVal = snap.value;
        const stripped = transformColumnMDisplay(srcRow.displayValues[COL_INDEX_M] || '');
        if (stripped === (srcRow.displayValues[COL_INDEX_M] || '').trim() && typeof colMVal === 'number') {
          nextValue = colMVal;
        } else if (/^\d{1,15}$/.test(stripped)) {
          nextValue = Number(stripped);
        } else {
          nextValue = stripped === '' ? null : stripped;
        }
        if (snap.style && (snap.style.numFmt === '@' || isZeroPaddedNumFmt(snap.style.numFmt))) {
          overrideStyle = deepClone(snap.style);
          overrideStyle.numFmt = 'General';
        }
      }

      if (applyStdMP && !isPendaftarCol && !isSourcePicCol) {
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
        // Ignore merge edge case
      }
    }
  }

  for (const hm of analysis.headerMerges) {
    try {
      outWs.mergeCells(hm.top, hm.left, hm.bottom, hm.right);
    } catch {
      // Ignore merge edge case
    }
  }

  if (analysis.autoFilter) {
    outWs.autoFilter = deepClone(analysis.autoFilter);
  }

  const buffer = await outWb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

// Report Styling Helpers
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
  _analysis: SheetAnalysis,
  summary: SplitSummary
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();

  const orderedChunks = summary.groups
    .flatMap((group) => group.chunks.map((chunk) => ({ group, chunk })))
    .sort((a, b) => a.chunk.sequenceOrder - b.chunk.sequenceOrder);
  const overallFileRange = formatChunksFileRange(orderedChunks.map((item) => item.chunk));
  const overallBilRange = summary.totalRecords > 0 ? `1–${summary.totalRecords}` : '-';

  // Sheet 1: Ringkasan Pendaftar & PIC
  const wsSummaryAll = wb.addWorksheet('Ringkasan_Pendaftar_PIC', {
    views: [{ state: 'frozen', ySplit: 2 }],
  });

  wsSummaryAll.columns = [
    { width: 8 },
    { width: 22 },
    { width: 44 },
    { width: 16 },
    { width: 18 },
    { width: 32 },
    { width: 32 },
  ];

  // Section A: Pendaftar
  const secATitle = wsSummaryAll.addRow(['A. RINGKASAN JUMLAH FAIL & DATA MENGIKUT PENDAFTAR']);
  wsSummaryAll.mergeCells(secATitle.number, 1, secATitle.number, 7);
  styleReportSectionTitleRow(secATitle, 7, 'FFE6F4F1');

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

  summary.pendaftarRows.forEach((item, idx) => {
    const r = wsSummaryAll.addRow([
      idx + 1,
      item.pendaftarName,
      item.memberPicsSummary,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(r, [4, 5]);
  });

  const secATotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PENDAFTAR',
    `${summary.pendaftarRows.length} pendaftar`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secATotal, [4, 5]);

  wsSummaryAll.addRow([]);

  // Section B: PIC
  const secBTitle = wsSummaryAll.addRow(['B. RINGKASAN JUMLAH FAIL & DATA MENGIKUT PIC']);
  wsSummaryAll.mergeCells(secBTitle.number, 1, secBTitle.number, 7);
  styleReportSectionTitleRow(secBTitle, 7, 'FFE2E8F0');

  const secBHeader = wsSummaryAll.addRow([
    'No.',
    'Nama PIC',
    'Nama Pendaftar',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(secBHeader, 'FF1E293B');

  summary.picRows.forEach((item, idx) => {
    const r = wsSummaryAll.addRow([
      idx + 1,
      item.sourcePicName,
      item.assignedPendaftarSummary,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(r, [4, 5]);
  });

  const secBTotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PIC',
    `${summary.picRows.length} PIC`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secBTotal, [4, 5]);

  wsSummaryAll.addRow([]);

  // Section C: PIC -> Pendaftar Breakdown
  const secCTitle = wsSummaryAll.addRow(['C. PECAHAN TERPERINCI PIC KEPADA PENDAFTAR']);
  wsSummaryAll.mergeCells(secCTitle.number, 1, secCTitle.number, 7);
  styleReportSectionTitleRow(secCTitle, 7, 'FFF1F5F9');

  const secCHeader = wsSummaryAll.addRow([
    'No.',
    'Nama PIC',
    'Nama Pendaftar',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(secCHeader, 'FF334155');

  summary.picToPendaftarRows.forEach((item, idx) => {
    const r = wsSummaryAll.addRow([
      idx + 1,
      item.sourcePicName,
      item.pendaftarName,
      item.fileCount,
      item.recordCount,
      item.fileRange,
      item.bilSummary,
    ]);
    styleReportDataRow(r, [4, 5]);
  });

  const secCTotal = wsSummaryAll.addRow([
    '',
    'JUMLAH KESELURUHAN PECAHAN',
    `${summary.picToPendaftarRows.length} pecahan agihan`,
    summary.totalFiles,
    summary.totalRecords,
    overallFileRange,
    overallBilRange,
  ]);
  styleReportTotalRow(secCTotal, [4, 5]);

  // Sheet 2: Senarai Fail KPPU
  const wsFiles = wb.addWorksheet('Senarai_Fail_KPPU', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsFiles.columns = [
    { width: 8 },
    { width: 22 },
    { width: 18 },
    { width: 18 },
    { width: 16 },
    { width: 22 },
    { width: 22 },
    { width: 46 },
  ];

  const filesHeader = wsFiles.addRow([
    'No.',
    'Nama Fail Excel',
    'Nama Pendaftar',
    'Nama PIC',
    'Jumlah Data Fail',
    'Julat Bil Data Asal',
    'Baris Excel Asal',
    'Senarai Penuh No. Bil Asal',
  ]);
  styleReportHeaderRow(filesHeader, 'FF0F766E');

  orderedChunks.forEach(({ group, chunk }, idx) => {
    const pendaftarLabel =
      chunk.assignedPendaftarName || group.assignedPendaftarName || group.picDisplayName;
    const sourcePicLabel = chunk.sourcePicLabel || group.picDisplayName;

    const r = wsFiles.addRow([
      idx + 1,
      chunk.fileName,
      pendaftarLabel,
      sourcePicLabel,
      chunk.recordCount,
      chunk.bilSummary,
      chunk.excelRowSummary,
      chunk.bilList.join(', '),
    ]);
    styleReportDataRow(r, [5]);
  });

  // Sheet 3: Log Terperinci Bil
  const wsLog = wb.addWorksheet('Log_Terperinci_Bil', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsLog.columns = [
    { width: 14 },
    { width: 16 },
    { width: 24 },
    { width: 20 },
    { width: 20 },
    { width: 24 },
    { width: 18 },
  ];

  const logHeader = wsLog.addRow([
    'Bil Data Asal',
    'Baris Excel Asal',
    'Kolum A',
    'Nama PIC',
    'Nama Pendaftar',
    'Fail Excel Diterima',
    'Susunan Dalam Fail',
  ]);
  styleReportHeaderRow(logHeader, 'FF1E293B');

  for (const entry of summary.allocationLog) {
    const r = wsLog.addRow([
      entry.bilNumber,
      entry.excelRowNumber,
      entry.colAValue || '-',
      entry.sourcePicLabel,
      entry.pendaftarName,
      entry.fileName,
      entry.recordInFile,
    ]);
    styleReportDataRow(r, [1, 2, 7], [1, 2, 7]);
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

export async function buildPendaftarReportBytes(
  _analysis: SheetAnalysis,
  summary: SplitSummary,
  pendaftarName: string
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const safeSheetTag = sanitizeFileNamePart(pendaftarName).slice(0, 18) || 'Pendaftar';
  const targetLower = pendaftarName.trim().toLowerCase();

  const matchingChunks = summary.groups
    .flatMap((group) =>
      group.chunks.map((chunk) => ({
        group,
        chunk,
        pendaftar: (
          chunk.assignedPendaftarName ||
          group.assignedPendaftarName ||
          group.picDisplayName
        ).trim(),
      }))
    )
    .filter((item) => item.pendaftar.toLowerCase() === targetLower)
    .sort((a, b) => a.chunk.sequenceOrder - b.chunk.sequenceOrder);

  const matchingLogs = summary.allocationLog.filter(
    (entry) => entry.pendaftarName.trim().toLowerCase() === targetLower
  );

  const picMap = new Map<string, { sourcePicName: string; chunks: SplitFileChunk[] }>();
  for (const { group, chunk } of matchingChunks) {
    const src = (chunk.sourcePicLabel || group.picDisplayName).trim();
    let e = picMap.get(src);
    if (!e) {
      e = { sourcePicName: src, chunks: [] };
      picMap.set(src, e);
    }
    e.chunks.push(chunk);
  }

  const totalFiles = matchingChunks.length;
  const totalData = matchingChunks.reduce((sum, item) => sum + item.chunk.recordCount, 0);
  const allBils = matchingChunks.flatMap((item) => item.chunk.bilList);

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
  ]);
  wsSummary.mergeCells(titleRow.number, 1, titleRow.number, 7);
  styleReportSectionTitleRow(titleRow, 7, 'FFE6F4F1');

  const hRow = wsSummary.addRow([
    'No.',
    'Nama Pendaftar',
    'Nama PIC',
    'Jumlah Fail',
    'Jumlah Data',
    'Julat Fail Output',
    'Julat Bil Data Asal',
  ]);
  styleReportHeaderRow(hRow, 'FF0F766E');

  let idx = 1;
  for (const entry of picMap.values()) {
    const bils = entry.chunks.flatMap((c) => c.bilList);
    const dataCount = entry.chunks.reduce((sum, c) => sum + c.recordCount, 0);
    const r = wsSummary.addRow([
      idx++,
      pendaftarName,
      entry.sourcePicName,
      entry.chunks.length,
      dataCount,
      formatChunksFileRange(entry.chunks),
      formatNumberRanges(bils),
    ]);
    styleReportDataRow(r, [4, 5]);
  }

  const totRow = wsSummary.addRow([
    '',
    `JUMLAH (${pendaftarName})`,
    `${picMap.size} PIC`,
    totalFiles,
    totalData,
    formatChunksFileRange(matchingChunks.map((m) => m.chunk)),
    formatNumberRanges(allBils),
  ]);
  styleReportTotalRow(totRow, [4, 5]);

  const wsFiles = wb.addWorksheet(`Senarai_Fail_${safeSheetTag}`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsFiles.columns = [
    { width: 8 },
    { width: 22 },
    { width: 18 },
    { width: 18 },
    { width: 16 },
    { width: 22 },
    { width: 22 },
    { width: 46 },
  ];

  const fHeader = wsFiles.addRow([
    'No.',
    'Nama Fail Excel',
    'Nama Pendaftar',
    'Nama PIC',
    'Jumlah Data Fail',
    'Julat Bil Data Asal',
    'Baris Excel Asal',
    'Senarai Penuh No. Bil Asal',
  ]);
  styleReportHeaderRow(fHeader, 'FF0F766E');

  matchingChunks.forEach(({ group, chunk }, fIdx) => {
    const r = wsFiles.addRow([
      fIdx + 1,
      chunk.fileName,
      pendaftarName,
      chunk.sourcePicLabel || group.picDisplayName,
      chunk.recordCount,
      chunk.bilSummary,
      chunk.excelRowSummary,
      chunk.bilList.join(', '),
    ]);
    styleReportDataRow(r, [5]);
  });

  const wsLog = wb.addWorksheet(`Log_Bil_${safeSheetTag}`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  wsLog.columns = [
    { width: 14 },
    { width: 16 },
    { width: 24 },
    { width: 20 },
    { width: 20 },
    { width: 24 },
    { width: 18 },
  ];

  const lHeader = wsLog.addRow([
    'Bil Data Asal',
    'Baris Excel Asal',
    'Kolum A',
    'Nama PIC',
    'Nama Pendaftar',
    'Fail Excel Diterima',
    'Susunan Dalam Fail',
  ]);
  styleReportHeaderRow(lHeader, 'FF1E293B');

  for (const entry of matchingLogs) {
    const r = wsLog.addRow([
      entry.bilNumber,
      entry.excelRowNumber,
      entry.colAValue || '-',
      entry.sourcePicLabel,
      pendaftarName,
      entry.fileName,
      entry.recordInFile,
    ]);
    styleReportDataRow(r, [1, 2, 7], [1, 2, 7]);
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
    .sort((a, b) => a.sequenceOrder - b.sequenceOrder);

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
      if (!entry) {
        entry = { pendaftarName: pName, minOrder: chunk.pendaftarOrder, chunks: [] };
        pendaftarBuckets.set(pName, entry);
      } else if (chunk.pendaftarOrder < entry.minOrder) {
        entry.minOrder = chunk.pendaftarOrder;
      }
      entry.chunks.push(chunk);
    }
  }

  const orderedBuckets = Array.from(pendaftarBuckets.values()).sort(
    (a, b) => a.minOrder - b.minOrder
  );

  const totalFiles =
    summary.totalFiles + (includeAllocationReport ? 1 + orderedBuckets.length : 0);
  let completed = 0;

  if (includeAllocationReport) {
    const reportBytes = await buildAllocationReportBytes(analysis, summary);
    masterZip.file('00_Laporan_Terperinci_PIC_Pendaftar.xlsx', reportBytes);
    completed += 1;
    onProgress?.(completed, totalFiles, '00_Laporan_Terperinci_PIC_Pendaftar.xlsx');
  }

  for (const bucket of orderedBuckets) {
    bucket.chunks.sort((a, b) => a.sequenceOrder - b.sequenceOrder);
    const safePendaftar = sanitizeFileNamePart(bucket.pendaftarName);
    const pendaftarReportBytes = await buildPendaftarReportBytes(
      analysis,
      summary,
      bucket.pendaftarName
    );
    masterZip.file(`00_Laporan_Pendaftar_${safePendaftar}.xlsx`, pendaftarReportBytes);
    completed += 1;
    onProgress?.(completed, totalFiles, `00_Laporan_Pendaftar_${safePendaftar}.xlsx`);

    if (zipStructureMode === 'pendaftar-zips') {
      const subZip = new JSZip();
      subZip.file(`00_Laporan_${safePendaftar}.xlsx`, pendaftarReportBytes);

      for (const chunk of bucket.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        subZip.file(`${chunk.safePicName}/${chunk.fileName}`, bytes);
        completed += 1;
        onProgress?.(
          completed,
          totalFiles,
          `${safePendaftar}.zip/${chunk.safePicName}/${chunk.fileName}`
        );
        if (completed % 6 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }

      const subZipBytes = await subZip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
      });
      masterZip.file(`${safePendaftar}.zip`, subZipBytes);
    } else if (zipStructureMode === 'pendaftar-folders') {
      const folder = masterZip.folder(safePendaftar);
      folder?.file(`00_Laporan_${safePendaftar}.xlsx`, pendaftarReportBytes);
      for (const chunk of bucket.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        folder?.file(`${chunk.safePicName}/${chunk.fileName}`, bytes);
        completed += 1;
        onProgress?.(
          completed,
          totalFiles,
          `${safePendaftar}/${chunk.safePicName}/${chunk.fileName}`
        );
        if (completed % 6 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }
    } else {
      for (const chunk of bucket.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        masterZip.file(chunk.fileName, bytes);
        completed += 1;
        onProgress?.(completed, totalFiles, chunk.fileName);
        if (completed % 6 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }
    }
  }

  for (const group of unmappedGroups) {
    if (zipStructureMode === 'pendaftar-zips') {
      const subZip = new JSZip();
      for (const chunk of group.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        subZip.file(chunk.fileName, bytes);
        completed += 1;
        onProgress?.(completed, totalFiles, `${group.safePicName}.zip/${chunk.fileName}`);
        if (completed % 6 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }
      const subZipBytes = await subZip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
      });
      masterZip.file(`${group.safePicName}.zip`, subZipBytes);
    } else if (zipStructureMode === 'pendaftar-folders') {
      const folder = masterZip.folder(group.safePicName);
      for (const chunk of group.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        folder?.file(chunk.fileName, bytes);
        completed += 1;
        onProgress?.(completed, totalFiles, `${group.safePicName}/${chunk.fileName}`);
        if (completed % 6 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }
      }
    } else {
      for (const chunk of group.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
        masterZip.file(chunk.fileName, bytes);
        completed += 1;
        onProgress?.(completed, totalFiles, chunk.fileName);
        if (completed % 6 === 0) {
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
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
