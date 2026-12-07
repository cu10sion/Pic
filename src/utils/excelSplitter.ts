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

export interface CellSnapshot {
  value: ExcelJS.CellValue;
  style: Partial<ExcelJS.Style>;
}

export interface RowHorizontalMerge {
  left: number; // 1-based column (1..22)
  right: number; // 1-based column (1..22)
}

export interface ParsedRow {
  sourceRowNumber: number; // 1-based Excel row number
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
  partNumber: number;
  totalParts: number;
  fileName: string;
  folderPath: string;
  recordCount: number;
  startRecordIndex: number; // 1-based within PIC
  endRecordIndex: number; // 1-based within PIC
  rows: ParsedRow[];
}

export interface PicGroup {
  key: string;
  picDisplayName: string;
  safePicName: string;
  isBlankPic: boolean;
  totalRecords: number;
  chunks: SplitFileChunk[];
}

export interface SplitSummary {
  totalRecords: number;
  totalPics: number;
  totalFiles: number;
  picsOverLimit: number;
  blankPicRecords: number;
  groups: PicGroup[];
}

export interface SplitConfig {
  headerRowNumber: number; // 1-based, default 1
  picColumnIndex: number; // 0-based, default 18 (Column S)
  maxRecordsPerFile: number; // default 50
  caseInsensitivePic: boolean;
  zipStructureMode: ZipStructureMode;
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
    // Formulas / shared formulas may reference shifted rows or missing master cells -> preserve evaluated result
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
    // Fallback for legacy .xls, .xlsb, or .csv: convert via SheetJS then load into ExcelJS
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

  // Collect merges inside Columns A..V (1..22)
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

  const readRow = (r: number): ParsedRow => {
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
    headerRows.push(readRow(r));
  }

  const primaryHeaderRow = headerRows[headerRows.length - 1];
  const columnHeaders = COLUMN_LETTERS_A_TO_V.map((col, idx) => {
    const val = primaryHeaderRow?.displayValues[idx]?.trim();
    return val ? val : `Kolum ${col}`;
  });

  const dataRows: ParsedRow[] = [];
  for (let r = clampedHeaderRow + 1; r <= totalSheetRows; r++) {
    const parsed = readRow(r);
    const hasContent = parsed.displayValues.some((v) => v.trim() !== '');
    if (hasContent) {
      dataRows.push(parsed);
    }
  }

  // Snapshot columns A..V (1..22) preserving original widths & column-level styles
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

export function groupAndSplitRecords(
  analysis: SheetAnalysis,
  config: SplitConfig
): SplitSummary {
  const maxPerFile = Math.max(1, Math.floor(config.maxRecordsPerFile || DEFAULT_MAX_RECORDS_PER_FILE));
  const picCol = Math.max(0, Math.min(COLUMN_COUNT_A_TO_V - 1, config.picColumnIndex));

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

  const usedSafeNames = new Map<string, number>();
  const rawGroups = Array.from(groupMap.values());

  const groups: PicGroup[] = rawGroups.map((grp) => {
    const baseSafe = grp.isBlankPic ? 'Tiada_PIC' : sanitizeFileNamePart(grp.picDisplayName);
    const count = usedSafeNames.get(baseSafe.toLowerCase()) || 0;
    usedSafeNames.set(baseSafe.toLowerCase(), count + 1);
    const uniqueSafeName = count === 0 ? baseSafe : `${baseSafe}_${count + 1}`;

    const totalRecords = grp.rows.length;
    const totalParts = Math.ceil(totalRecords / maxPerFile);
    const padWidth = totalParts >= 10 ? String(totalParts).length : 1;

    const chunks: SplitFileChunk[] = [];
    for (let partIdx = 0; partIdx < totalParts; partIdx++) {
      const start = partIdx * maxPerFile;
      const end = Math.min(start + maxPerFile, totalRecords);
      const partNumber = partIdx + 1;
      const partLabel = String(partNumber).padStart(padWidth, '0');
      const fileName =
        totalParts === 1
          ? `${uniqueSafeName}.xlsx`
          : `${uniqueSafeName}_Fail_${partLabel}.xlsx`;

      chunks.push({
        id: `${grp.key}__part_${partNumber}`,
        picDisplayName: grp.picDisplayName,
        safePicName: uniqueSafeName,
        partNumber,
        totalParts,
        fileName,
        folderPath:
          config.zipStructureMode === 'pic-zips'
            ? `${uniqueSafeName}.zip/${fileName}`
            : config.zipStructureMode === 'pic-folders'
            ? `${uniqueSafeName}/${fileName}`
            : fileName,
        recordCount: end - start,
        startRecordIndex: start + 1,
        endRecordIndex: end,
        rows: grp.rows.slice(start, end),
      });
    }

    return {
      key: grp.key,
      picDisplayName: grp.picDisplayName,
      safePicName: uniqueSafeName,
      isBlankPic: grp.isBlankPic,
      totalRecords,
      chunks,
    };
  });

  groups.sort((a, b) => {
    if (a.isBlankPic !== b.isBlankPic) return a.isBlankPic ? 1 : -1;
    return a.picDisplayName.localeCompare(b.picDisplayName, 'ms', { sensitivity: 'base' });
  });

  const totalFiles = groups.reduce((sum, g) => sum + g.chunks.length, 0);
  const picsOverLimit = groups.filter((g) => g.totalRecords > maxPerFile).length;

  return {
    totalRecords: analysis.dataRows.length,
    totalPics: groups.length,
    totalFiles,
    picsOverLimit,
    blankPicRecords,
    groups,
  };
}

export async function buildSplitWorkbookBytes(
  analysis: SheetAnalysis,
  chunk: SplitFileChunk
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

  // Apply original column widths & column styles for Columns A..V
  for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
    const colSnap = analysis.columns[c - 1];
    const outCol = outWs.getColumn(c);
    if (colSnap) {
      if (colSnap.width) outCol.width = colSnap.width;
      if (colSnap.hidden) outCol.hidden = colSnap.hidden;
      if (colSnap.outlineLevel) outCol.outlineLevel = colSnap.outlineLevel;
      if (colSnap.style && Object.keys(colSnap.style).length > 0) {
        outCol.style = deepClone(colSnap.style);
      }
    }
  }

  const allRows = [...analysis.headerRows, ...chunk.rows];

  for (let idx = 0; idx < allRows.length; idx++) {
    const srcRow = allRows[idx];
    const targetRowNum = idx + 1;
    const outRow = outWs.getRow(targetRowNum);

    if (srcRow.height) outRow.height = srcRow.height;
    if (srcRow.hidden) outRow.hidden = srcRow.hidden;
    if (srcRow.outlineLevel) outRow.outlineLevel = srcRow.outlineLevel;

    for (let c = 1; c <= COLUMN_COUNT_A_TO_V; c++) {
      const snap = srcRow.cells[c - 1];
      if (!snap) continue;
      const outCell = outRow.getCell(c);
      outCell.value = cloneCellValueForExport(snap.value);
      if (snap.style && Object.keys(snap.style).length > 0) {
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

export async function generatePicZipBlob(
  analysis: SheetAnalysis,
  group: PicGroup
): Promise<Blob> {
  const zip = new JSZip();
  for (const chunk of group.chunks) {
    const bytes = await buildSplitWorkbookBytes(analysis, chunk);
    zip.file(chunk.fileName, bytes);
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
  onProgress?: (completed: number, total: number, currentFile: string) => void
): Promise<Blob> {
  const masterZip = new JSZip();
  const total = summary.totalFiles;
  let completed = 0;

  if (zipStructureMode === 'pic-zips') {
    for (const group of summary.groups) {
      const picZip = new JSZip();
      for (const chunk of group.chunks) {
        const bytes = await buildSplitWorkbookBytes(analysis, chunk);
        picZip.file(chunk.fileName, bytes);
        completed += 1;
        if (onProgress) {
          onProgress(completed, total, `${group.safePicName}.zip → ${chunk.fileName}`);
        }
        if (completed % 6 === 0) {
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
    const allChunks = summary.groups.flatMap((g) => g.chunks);
    for (let i = 0; i < allChunks.length; i++) {
      const chunk = allChunks[i];
      const bytes = await buildSplitWorkbookBytes(analysis, chunk);
      const zipPath =
        zipStructureMode === 'pic-folders'
          ? `${chunk.safePicName}/${chunk.fileName}`
          : chunk.fileName;
      masterZip.file(zipPath, bytes);

      if (onProgress) {
        onProgress(i + 1, total, chunk.fileName);
      }

      if ((i + 1) % 6 === 0) {
        await new Promise((resolve) => setTimeout(resolve, 0));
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
