import React, { useState } from 'react';
import { ChevronDown, ChevronRight, Download, Eye, Archive } from 'lucide-react';
import {
  PicGroup,
  SheetAnalysis,
  SplitFileChunk,
  buildSplitWorkbookBytes,
  generatePicZipBlob,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface PicBreakdownTableProps {
  groups: PicGroup[];
  analysis: SheetAnalysis;
  maxRecordsPerFile: number;
  onPreviewChunk: (picKey: string, chunkId: string) => void;
}

export const PicBreakdownTable: React.FC<PicBreakdownTableProps> = ({
  groups,
  analysis,
  maxRecordsPerFile,
  onPreviewChunk,
}) => {
  const [expandedKeys, setExpandedKeys] = useState<Record<string, boolean>>(() => {
    const initial: Record<string, boolean> = {};
    // Auto-expand the first multi-part PIC so the 50-record split breakdown is immediately visible
    const firstMulti = groups.find((g) => g.chunks.length > 1);
    if (firstMulti) {
      initial[firstMulti.key] = true;
    }
    return initial;
  });

  const toggleExpand = (key: string) => {
    setExpandedKeys((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const handleDownloadSingleChunk = async (chunk: SplitFileChunk) => {
    const bytes = await buildSplitWorkbookBytes(analysis, chunk);
    const blob = new Blob([bytes.buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    triggerDownloadBlob(blob, chunk.fileName);
  };

  const handleDownloadPicZip = async (group: PicGroup) => {
    const blob = await generatePicZipBlob(analysis, group);
    triggerDownloadBlob(blob, `${group.safePicName}.zip`);
  };

  if (groups.length === 0) {
    return (
      <div className="rounded-xl border border-slate-200 bg-white px-6 py-12 text-center">
        <p className="text-sm font-medium text-slate-900">Tiada PIC yang sepadan dengan carian anda.</p>
        <p className="mt-1 text-sm text-slate-500">
          Cuba kosongkan kata kunci carian atau ubah penapis untuk melihat semua rekod.
        </p>
      </div>
    );
  }

  return (
    <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-left text-sm">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
              <th className="w-10 py-3 pl-4 pr-2" aria-label="Kembangkan" />
              <th className="py-3 px-3">Nama PIC</th>
              <th className="py-3 px-3 text-right">Jumlah Rekod</th>
              <th className="py-3 px-3 text-right">Bilangan Fail</th>
              <th className="py-3 px-3">Pecahan Rekod Setiap Fail</th>
              <th className="py-3 pl-3 pr-4 text-right">Tindakan</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {groups.map((group) => {
              const isExpanded = Boolean(expandedKeys[group.key]);
              const isSplit = group.chunks.length > 1;
              const breakdownText = group.chunks
                .map((c) => `Fail ${c.partNumber}: ${c.recordCount}`)
                .join(' · ');

              return (
                <React.Fragment key={group.key}>
                  <tr
                    className={`transition-colors hover:bg-slate-50/80 ${
                      group.isBlankPic ? 'bg-amber-50/30' : ''
                    }`}
                  >
                    <td className="py-2.5 pl-4 pr-2 align-middle">
                      <button
                        type="button"
                        onClick={() => toggleExpand(group.key)}
                        aria-expanded={isExpanded}
                        aria-label={`Lihat senarai fail untuk ${group.picDisplayName}`}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
                      >
                        {isExpanded ? (
                          <ChevronDown className="h-4 w-4" aria-hidden="true" />
                        ) : (
                          <ChevronRight className="h-4 w-4" aria-hidden="true" />
                        )}
                      </button>
                    </td>

                    <td className="py-2.5 px-3 align-middle">
                      <div className="flex items-baseline gap-2">
                        <span
                          className={`font-medium ${
                            group.isBlankPic ? 'text-amber-800 italic' : 'text-slate-900'
                          }`}
                        >
                          {group.picDisplayName}
                        </span>
                        {isSplit && (
                          <span className="text-xs text-teal-700">
                            Melebihi {maxRecordsPerFile} rekod
                          </span>
                        )}
                      </div>
                    </td>

                    <td className="py-2.5 px-3 text-right align-middle font-mono tabular-nums font-medium text-slate-900">
                      {group.totalRecords.toLocaleString('ms-MY')}
                    </td>

                    <td className="py-2.5 px-3 text-right align-middle font-mono tabular-nums text-slate-700">
                      {group.chunks.length}
                    </td>

                    <td className="py-2.5 px-3 align-middle font-mono text-xs tabular-nums text-slate-600">
                      {breakdownText}
                    </td>

                    <td className="py-2.5 pl-3 pr-4 text-right align-middle">
                      <div className="inline-flex items-center justify-end gap-2">
                        <button
                          type="button"
                          onClick={() => onPreviewChunk(group.key, group.chunks[0].id)}
                          className="inline-flex min-h-[34px] items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>Pratonton</span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleDownloadPicZip(group)}
                          title={`Muat turun ${group.safePicName}.zip`}
                          className="inline-flex min-h-[34px] items-center gap-1.5 rounded-md border border-teal-200 bg-teal-50/60 px-2.5 py-1 text-xs font-medium text-teal-800 transition-colors hover:bg-teal-100/70 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Archive className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>{group.safePicName}.zip</span>
                        </button>
                      </div>
                    </td>
                  </tr>

                  {isExpanded && (
                    <tr className="bg-slate-50/70">
                      <td colSpan={6} className="px-4 py-3 pl-14">
                        <div className="divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white">
                          {group.chunks.map((chunk) => (
                            <div
                              key={chunk.id}
                              className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5 text-xs"
                            >
                              <div className="flex flex-wrap items-center gap-3">
                                <span className="font-mono font-medium text-slate-900">
                                  {chunk.fileName}
                                </span>
                                <span className="text-slate-400" aria-hidden="true">
                                  ·
                                </span>
                                <span className="font-mono tabular-nums text-slate-600">
                                  Fail {chunk.partNumber} daripada {chunk.totalParts}
                                </span>
                                <span className="text-slate-400" aria-hidden="true">
                                  ·
                                </span>
                                <span className="font-mono tabular-nums text-slate-700">
                                  {chunk.recordCount} rekod (Rekod {chunk.startRecordIndex}–{chunk.endRecordIndex})
                                </span>
                              </div>

                              <div className="flex items-center gap-2">
                                <button
                                  type="button"
                                  onClick={() => onPreviewChunk(group.key, chunk.id)}
                                  className="inline-flex min-h-[30px] items-center gap-1 rounded px-2.5 py-1 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
                                >
                                  <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                                  <span>Semak Baris</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDownloadSingleChunk(chunk)}
                                  className="inline-flex min-h-[30px] items-center gap-1 rounded border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-teal-800 transition-colors hover:bg-teal-50 whitespace-nowrap shrink-0 cursor-pointer"
                                >
                                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                                  <span>Muat Turun .xlsx</span>
                                </button>
                              </div>
                            </div>
                          ))}
                        </div>
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
};
