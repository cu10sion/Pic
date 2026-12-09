import React from 'react';
import { Download } from 'lucide-react';
import {
  COLUMN_LETTERS_A_TO_V,
  PicGroup,
  RowTransformOptions,
  SheetAnalysis,
  SplitFileChunk,
  buildSplitWorkbookBytes,
  getTransformedRowDisplayValues,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface DataPreviewTableProps {
  analysis: SheetAnalysis;
  groups: PicGroup[];
  selectedPicKey: string;
  selectedChunkId: string;
  picColumnIndex: number;
  transformOptions: RowTransformOptions;
  onSelectPic: (picKey: string) => void;
  onSelectChunk: (chunkId: string) => void;
}

export const DataPreviewTable: React.FC<DataPreviewTableProps> = ({
  analysis,
  groups,
  selectedPicKey,
  selectedChunkId,
  picColumnIndex,
  transformOptions,
  onSelectPic,
  onSelectChunk,
}) => {
  const activeGroup = groups.find((g) => g.key === selectedPicKey) || groups[0];
  const activeChunk: SplitFileChunk | undefined =
    activeGroup?.chunks.find((c) => c.id === selectedChunkId) || activeGroup?.chunks[0];

  if (!activeGroup || !activeChunk) {
    return (
      <div className="rounded-xl border border-slate-200 bg-white px-6 py-12 text-center text-sm text-slate-600">
        Tiada rekod tersedia untuk dipratonton.
      </div>
    );
  }

  const handleDownloadActiveChunk = async () => {
    const bytes = await buildSplitWorkbookBytes(analysis, activeChunk, transformOptions);
    const blob = new Blob([bytes.buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    triggerDownloadBlob(blob, activeChunk.fileName);
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-slate-200 bg-white px-4 py-3">
        <div className="flex flex-wrap items-center gap-3">
          <div className="flex items-center gap-2">
            <label htmlFor="preview-pic-select" className="text-xs font-medium text-slate-600">
              Nama PIC:
            </label>
            <select
              id="preview-pic-select"
              value={activeGroup.key}
              onChange={(e) => {
                const nextGroup = groups.find((g) => g.key === e.target.value);
                onSelectPic(e.target.value);
                if (nextGroup && nextGroup.chunks[0]) {
                  onSelectChunk(nextGroup.chunks[0].id);
                }
              }}
              className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
            >
              {groups.map((g) => (
                <option key={g.key} value={g.key}>
                  {g.picDisplayName} ({g.totalRecords} rekod · {g.chunks.length} fail)
                </option>
              ))}
            </select>
          </div>

          <div className="flex items-center gap-2">
            <label htmlFor="preview-chunk-select" className="text-xs font-medium text-slate-600">
              Fail Excel:
            </label>
            <select
              id="preview-chunk-select"
              value={activeChunk.id}
              onChange={(e) => onSelectChunk(e.target.value)}
              className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
            >
              {activeGroup.chunks.map((chunk) => (
                <option key={chunk.id} value={chunk.id}>
                  {chunk.fileName} (
                  {chunk.assignedPendaftarName ? `Pendaftar: ${chunk.assignedPendaftarName} · ` : ''}
                  {chunk.recordCount} rekod · Bil {chunk.bilSummary})
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="flex items-center gap-3">
          <span className="font-mono text-xs tabular-nums text-slate-600">
            {activeChunk.recordCount} rekod · Bil {activeChunk.bilSummary}
          </span>
          <button
            type="button"
            onClick={handleDownloadActiveChunk}
            className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Muat Turun Fail Ini</span>
          </button>
        </div>
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
        <div className="max-h-[560px] overflow-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="sticky top-0 z-10 bg-slate-100">
              <tr className="border-b border-slate-200 text-[11px] font-mono font-semibold text-slate-500">
                <th className="sticky left-0 z-20 w-12 border-r border-slate-200 bg-slate-100 px-2.5 py-1.5 text-center">
                  #
                </th>
                <th className="sticky left-12 z-20 w-20 border-r border-slate-300 bg-slate-100 px-2.5 py-1.5 text-center text-teal-800">
                  Bil Asal
                </th>
                {COLUMN_LETTERS_A_TO_V.map((letter, idx) => {
                  const isTargetWriteCol =
                    activeChunk.writePicToColumnIndex !== undefined &&
                    idx === activeChunk.writePicToColumnIndex;
                  const isSourceWriteCol =
                    activeChunk.writeSourcePicToColumnIndex !== undefined &&
                    idx === activeChunk.writeSourcePicToColumnIndex;
                  const isPicCol = idx === picColumnIndex || isSourceWriteCol;
                  return (
                    <th
                      key={letter}
                      className={`min-w-[130px] border-r border-slate-200 px-3 py-1.5 text-center ${
                        isTargetWriteCol
                          ? 'bg-emerald-100/80 text-emerald-900'
                          : isPicCol
                          ? 'bg-teal-100/80 text-teal-900'
                          : 'bg-slate-100 text-slate-500'
                      }`}
                    >
                      Kolum {letter}
                      {isTargetWriteCol
                        ? ' (Pendaftar)'
                        : isPicCol
                        ? ' (PIC)'
                        : ''}
                    </th>
                  );
                })}
              </tr>
              <tr className="border-b border-slate-300 bg-slate-50 text-xs font-semibold text-slate-900">
                <th className="sticky left-0 z-20 border-r border-slate-200 bg-slate-50 px-2.5 py-2.5 text-center font-mono text-[11px] text-slate-500">
                  Tajuk
                </th>
                <th className="sticky left-12 z-20 border-r border-slate-300 bg-slate-50 px-2.5 py-2.5 text-center font-mono text-[11px] text-teal-800">
                  No. Bil
                </th>
                {analysis.columnHeaders.map((headerText, idx) => {
                  const isTargetWriteCol =
                    activeChunk.writePicToColumnIndex !== undefined &&
                    idx === activeChunk.writePicToColumnIndex;
                  const isSourceWriteCol =
                    activeChunk.writeSourcePicToColumnIndex !== undefined &&
                    idx === activeChunk.writeSourcePicToColumnIndex;
                  const isPicCol = idx === picColumnIndex || isSourceWriteCol;
                  return (
                    <th
                      key={COLUMN_LETTERS_A_TO_V[idx]}
                      className={`border-r border-slate-200 px-3 py-2.5 whitespace-nowrap ${
                        isTargetWriteCol
                          ? 'bg-emerald-50/70 text-emerald-950'
                          : isPicCol
                          ? 'bg-teal-50/70 text-teal-950'
                          : ''
                      }`}
                      title={headerText}
                    >
                      <div className="max-w-[200px] truncate">{headerText}</div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 bg-white">
              {activeChunk.rows.map((row, idx) => {
                const displayVals = getTransformedRowDisplayValues(
                  row,
                  transformOptions,
                  activeChunk.writePicToColumnIndex,
                  activeChunk.assignedPendaftarName || activeChunk.picDisplayName,
                  activeChunk.writeSourcePicToColumnIndex,
                  activeChunk.sourcePicLabel || activeChunk.picDisplayName
                );
                return (
                  <tr key={`${row.sourceRowNumber}-${idx}`} className="hover:bg-slate-50/80">
                    <td className="sticky left-0 z-10 border-r border-slate-200 bg-white px-2.5 py-2 text-center font-mono text-[11px] tabular-nums text-slate-400">
                      {idx + 1}
                    </td>
                    <td
                      className="sticky left-12 z-10 border-r border-slate-300 bg-white px-2.5 py-2 text-center font-mono text-[11px] font-semibold tabular-nums text-teal-800"
                      title={`Baris Excel asal: ${row.sourceRowNumber}`}
                    >
                      {row.sourceRecordNumber}
                    </td>
                    {COLUMN_LETTERS_A_TO_V.map((letter, colIdx) => {
                      const isPicCol = colIdx === picColumnIndex;
                      const isTargetWriteCol =
                        activeChunk.writePicToColumnIndex !== undefined &&
                        colIdx === activeChunk.writePicToColumnIndex;
                      const val = displayVals[colIdx] || '';
                      return (
                        <td
                          key={letter}
                          className={`border-r border-slate-100 px-3 py-2 whitespace-nowrap ${
                            isTargetWriteCol
                              ? 'bg-emerald-50/30 font-semibold text-emerald-950'
                              : isPicCol
                              ? 'bg-teal-50/30 font-medium text-teal-950'
                              : 'text-slate-700'
                          }`}
                          title={val}
                        >
                          <div className="max-w-[220px] truncate">
                            {val !== '' ? val : <span className="text-slate-300">—</span>}
                          </div>
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
