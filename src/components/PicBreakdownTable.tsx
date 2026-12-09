import React, { useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  Download,
  Eye,
  Archive,
  Copy,
  Check,
} from 'lucide-react';
import {
  PicGroup,
  RowTransformOptions,
  SheetAnalysis,
  SplitFileChunk,
  buildSplitWorkbookBytes,
  formatGroupFileRange,
  generatePicZipBlob,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface PicBreakdownTableProps {
  groups: PicGroup[];
  analysis: SheetAnalysis;
  maxRecordsPerFile: number;
  transformOptions: RowTransformOptions;
  onPreviewChunk: (picKey: string, chunkId: string) => void;
}

export const PicBreakdownTable: React.FC<PicBreakdownTableProps> = ({
  groups,
  analysis,
  maxRecordsPerFile,
  transformOptions,
  onPreviewChunk,
}) => {
  const [expandedKeys, setExpandedKeys] = useState<Record<string, boolean>>(() => {
    const initial: Record<string, boolean> = {};
    const firstMulti = groups.find((g) => g.chunks.length > 1);
    if (firstMulti) {
      initial[firstMulti.key] = true;
    }
    return initial;
  });

  const [copiedId, setCopiedId] = useState<string | null>(null);

  const toggleExpand = (key: string) => {
    setExpandedKeys((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const handleCopyBil = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      setTimeout(() => {
        setCopiedId((prev) => (prev === id ? null : prev));
      }, 1500);
    } catch {
      // Clipboard blocked in restricted context
    }
  };

  const handleDownloadSingleChunk = async (chunk: SplitFileChunk) => {
    const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
    const blob = new Blob([bytes.buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    triggerDownloadBlob(blob, chunk.fileName);
  };

  const handleDownloadPicZip = async (group: PicGroup) => {
    const blob = await generatePicZipBlob(analysis, group, transformOptions);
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

  const hasPendaftarCol = groups.some((g) => Boolean(g.assignedPendaftarName));

  return (
    <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-left text-sm">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
              <th className="w-10 py-3 pl-4 pr-2" aria-label="Kembangkan" />
              <th className="py-3 px-3">Nama PIC</th>
              {hasPendaftarCol && <th className="py-3 px-3">Nama Pendaftar</th>}
              <th className="py-3 px-3 text-right">Jumlah Rekod</th>
              <th className="py-3 px-3 text-right">Bilangan Fail</th>
              <th className="py-3 px-3">Bil Data Asal Diterima</th>
              <th className="py-3 px-3">Pecahan Fail</th>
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
                        aria-label={`Lihat senarai fail dan bil untuk ${group.picDisplayName}`}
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
                      <div className="flex flex-col">
                        <span
                          className={`font-medium ${
                            group.isBlankPic ? 'text-amber-800 italic' : 'text-slate-900'
                          }`}
                        >
                          {group.picDisplayName}
                        </span>
                        {group.breakdownNote && !hasPendaftarCol && (
                          <span className="text-[11px] text-slate-500">
                            {group.breakdownNote}
                          </span>
                        )}
                        {isSplit && (
                          <span className="text-xs text-teal-700">
                            Melebihi {maxRecordsPerFile} rekod
                          </span>
                        )}
                      </div>
                    </td>

                    {hasPendaftarCol && (
                      <td className="py-2.5 px-3 align-middle">
                        <div className="font-semibold text-teal-800">
                          {group.assignedPendaftarName || '—'}
                        </div>
                        {group.breakdownNote &&
                          group.assignedPendaftarName?.includes(',') && (
                            <div className="text-[11px] text-slate-500">
                              {group.breakdownNote}
                            </div>
                          )}
                      </td>
                    )}

                    <td className="py-2.5 px-3 text-right align-middle font-mono tabular-nums font-medium text-slate-900">
                      {group.totalRecords.toLocaleString('ms-MY')}
                    </td>

                    <td className="py-2.5 px-3 text-right align-middle font-mono tabular-nums text-slate-700">
                      {group.chunks.length}
                    </td>

                    <td className="py-2.5 px-3 align-middle">
                      <div className="max-w-[260px]">
                        <p
                          className="truncate font-mono text-xs tabular-nums text-slate-800"
                          title={`Bil: ${group.bilSummary}`}
                        >
                          Bil {group.bilSummary}
                        </p>
                      </div>
                    </td>

                    <td className="py-2.5 px-3 align-middle font-mono text-xs tabular-nums text-slate-600">
                      <div className="space-y-0.5">
                        <div className="font-medium text-slate-800">
                          {formatGroupFileRange(group)}
                        </div>
                        <div className="text-[11px] text-slate-500">
                          {group.chunks.length > 8
                            ? `${group.chunks.length} fail (maks ${maxRecordsPerFile} rekod/fail)`
                            : breakdownText}
                        </div>
                      </div>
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
                      <td colSpan={hasPendaftarCol ? 8 : 7} className="px-4 py-3 pl-14">
                        <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-4 py-2.5 text-xs">
                          <div className="min-w-0 flex-1">
                            <span className="font-semibold text-slate-800">
                              Semua Bil Data Asal ({group.totalRecords.toLocaleString('ms-MY')} rekod):{' '}
                            </span>
                            <span className="font-mono tabular-nums text-slate-700 break-words">
                              {group.bilList.length > 150
                                ? `Julat Bil ${group.bilSummary}`
                                : group.bilList.join(', ')}
                            </span>
                          </div>
                          <button
                            type="button"
                            onClick={() =>
                              handleCopyBil(
                                `grp-${group.key}`,
                                `${group.picDisplayName} (${group.totalRecords} rekod) - Bil: ${
                                  group.bilList.length > 500
                                    ? group.bilSummary
                                    : group.bilList.join(', ')
                                }`
                              )
                            }
                            className="inline-flex min-h-[30px] items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap shrink-0 cursor-pointer"
                          >
                            {copiedId === `grp-${group.key}` ? (
                              <>
                                <Check className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                                <span className="text-teal-800">Disalin</span>
                              </>
                            ) : (
                              <>
                                <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>Salin Senarai Bil</span>
                              </>
                            )}
                          </button>
                        </div>

                        <div className="max-h-[420px] overflow-y-auto divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white">
                          {group.chunks.map((chunk) => (
                            <div
                              key={chunk.id}
                              className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5 text-xs"
                            >
                              <div className="min-w-0 flex-1 space-y-1">
                                <div className="flex flex-wrap items-center gap-2.5">
                                  <span className="font-mono font-medium text-slate-900">
                                    {chunk.fileName}
                                  </span>
                                  {chunk.assignedPendaftarName && (
                                    <>
                                      <span className="text-slate-400" aria-hidden="true">
                                        ·
                                      </span>
                                      <span className="font-semibold text-teal-800">
                                        Pendaftar: {chunk.assignedPendaftarName}
                                      </span>
                                    </>
                                  )}
                                  {chunk.sourcePicLabel &&
                                    chunk.sourcePicLabel !== chunk.picDisplayName && (
                                      <>
                                        <span className="text-slate-400" aria-hidden="true">
                                          ·
                                        </span>
                                        <span className="font-medium text-slate-700">
                                          PIC Asal: {chunk.sourcePicLabel}
                                        </span>
                                      </>
                                    )}
                                  <span className="text-slate-400" aria-hidden="true">
                                    ·
                                  </span>
                                  <span className="font-mono tabular-nums text-slate-600">
                                    Fail {chunk.partNumber}/{chunk.totalParts}
                                  </span>
                                  <span className="text-slate-400" aria-hidden="true">
                                    ·
                                  </span>
                                  <span className="font-mono tabular-nums text-slate-700">
                                    {chunk.recordCount} rekod
                                  </span>
                                </div>
                                <p className="font-mono text-[11px] tabular-nums text-slate-600 break-words">
                                  Bil Data Asal:{' '}
                                  {chunk.bilList.length > 60
                                    ? chunk.bilSummary
                                    : chunk.bilList.join(', ')}
                                </p>
                              </div>

                              <div className="flex items-center gap-2 shrink-0">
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
          <tfoot className="border-t-2 border-slate-200 bg-slate-50 text-xs font-semibold text-slate-900">
            <tr>
              <td className="py-3 pl-4 pr-2" />
              <td className="py-3 px-3">
                Jumlah ({groups.length} orang / PIC)
              </td>
              {hasPendaftarCol && (
                <td className="py-3 px-3 text-teal-800">Don · Nawal · Zarif</td>
              )}
              <td className="py-3 px-3 text-right font-mono tabular-nums">
                {groups.reduce((acc, g) => acc + g.totalRecords, 0).toLocaleString('ms-MY')}
              </td>
              <td className="py-3 px-3 text-right font-mono tabular-nums text-teal-800">
                {groups.reduce((acc, g) => acc + g.chunks.length, 0).toLocaleString('ms-MY')}
              </td>
              <td className="py-3 px-3 text-slate-500 font-normal" colSpan={3}>
                Ringkasan jumlah fail &amp; jumlah data diterima setiap individu
              </td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
};
