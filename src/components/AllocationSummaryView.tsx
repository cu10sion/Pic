import React, { useState } from 'react';
import {
  Archive,
  ChevronDown,
  ChevronRight,
  Download,
  Eye,
  FileSpreadsheet,
} from 'lucide-react';
import {
  PicGroup,
  RowTransformOptions,
  SheetAnalysis,
  SplitFileChunk,
  SplitSummary,
  buildPendaftarReportBytes,
  buildSplitWorkbookBytes,
  formatGroupFileRange,
  generatePendaftarZipBlob,
  generatePicZipBlob,
  sanitizeFileNamePart,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface AllocationSummaryViewProps {
  analysis: SheetAnalysis;
  summary: SplitSummary;
  filteredGroups: PicGroup[];
  transformOptions: RowTransformOptions;
  onPreviewChunk: (picKey: string, chunkId: string) => void;
}

export const AllocationSummaryView: React.FC<AllocationSummaryViewProps> = ({
  analysis,
  summary,
  filteredGroups,
  transformOptions,
  onPreviewChunk,
}) => {
  const [expandedKeys, setExpandedKeys] = useState<Record<string, boolean>>({});
  const [busyId, setBusyId] = useState<string | null>(null);

  const toggleExpand = (key: string) => {
    setExpandedKeys((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const handleDownloadChunk = async (chunk: SplitFileChunk) => {
    setBusyId(chunk.id);
    try {
      const bytes = await buildSplitWorkbookBytes(analysis, chunk, transformOptions);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      triggerDownloadBlob(blob, chunk.fileName);
    } finally {
      setBusyId(null);
    }
  };

  const handleDownloadPicZip = async (group: PicGroup) => {
    setBusyId(`zip_${group.key}`);
    try {
      const blob = await generatePicZipBlob(analysis, group, transformOptions);
      triggerDownloadBlob(blob, `${group.safePicName}.zip`);
    } finally {
      setBusyId(null);
    }
  };

  const handleDownloadPendaftarReport = async (pendaftarName: string) => {
    setBusyId(`rep_${pendaftarName}`);
    try {
      const bytes = await buildPendaftarReportBytes(analysis, summary, pendaftarName);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      triggerDownloadBlob(blob, `Laporan_${sanitizeFileNamePart(pendaftarName)}.xlsx`);
    } finally {
      setBusyId(null);
    }
  };

  const handleDownloadPendaftarZip = async (pendaftarName: string) => {
    setBusyId(`pzip_${pendaftarName}`);
    try {
      const blob = await generatePendaftarZipBlob(
        analysis,
        summary,
        pendaftarName,
        transformOptions
      );
      triggerDownloadBlob(blob, `${sanitizeFileNamePart(pendaftarName)}.zip`);
    } finally {
      setBusyId(null);
    }
  };

  return (
    <div className="space-y-6">
      {/* Section A: Pendaftar Summary */}
      {summary.pendaftarRows.length > 0 && (
        <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 px-5 py-3.5">
            <div>
              <h2 className="font-display text-sm font-semibold text-slate-900">
                Ringkasan Agihan Mengikut Pendaftar
              </h2>
              <p className="mt-0.5 text-xs text-slate-500">
                Jumlah fail, jumlah data dan pecahan PIC di bawah setiap Pendaftar (Don, Nawal dan Zarif)
              </p>
            </div>
            <span className="font-mono text-xs font-medium tabular-nums text-slate-600">
              {summary.pendaftarRows.length} pendaftar · {summary.totalFiles} fail ·{' '}
              {summary.totalRecords.toLocaleString('ms-MY')} data
            </span>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-sm">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50/70 text-xs font-semibold text-slate-600">
                  <th className="py-3 pl-5 pr-3">Nama Pendaftar</th>
                  <th className="px-3 py-3">Pasangan PIC &amp; Pecahan</th>
                  <th className="px-3 py-3 text-right">Fail</th>
                  <th className="px-3 py-3 text-right">Data</th>
                  <th className="px-3 py-3">Julat Fail</th>
                  <th className="px-3 py-3">Julat Bil</th>
                  <th className="py-3 pl-3 pr-5 text-right">Muat Turun</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {summary.pendaftarRows.map((row) => (
                  <tr key={row.pendaftarName} className="hover:bg-slate-50/60">
                    <td className="py-3 pl-5 pr-3 font-semibold text-slate-900 whitespace-nowrap">
                      {row.pendaftarName}
                    </td>
                    <td className="px-3 py-3 text-xs text-slate-700">{row.memberPicsSummary}</td>
                    <td className="px-3 py-3 text-right font-mono tabular-nums font-semibold text-teal-700 whitespace-nowrap">
                      {row.fileCount}
                    </td>
                    <td className="px-3 py-3 text-right font-mono tabular-nums font-medium text-slate-900 whitespace-nowrap">
                      {row.recordCount.toLocaleString('ms-MY')}
                    </td>
                    <td className="px-3 py-3 font-mono text-xs text-slate-700 whitespace-nowrap">
                      {row.fileRange}
                    </td>
                    <td className="px-3 py-3 font-mono text-xs tabular-nums text-slate-600">
                      {row.bilSummary}
                    </td>
                    <td className="py-3 pl-3 pr-5 text-right whitespace-nowrap">
                      <div className="inline-flex items-center gap-2">
                        <button
                          type="button"
                          disabled={busyId === `rep_${row.pendaftarName}`}
                          onClick={() => handleDownloadPendaftarReport(row.pendaftarName)}
                          className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <FileSpreadsheet className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                          <span>
                            {busyId === `rep_${row.pendaftarName}` ? 'Menjana...' : 'Laporan'}
                          </span>
                        </button>
                        <button
                          type="button"
                          disabled={busyId === `pzip_${row.pendaftarName}`}
                          onClick={() => handleDownloadPendaftarZip(row.pendaftarName)}
                          className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg bg-slate-900 px-3 py-1 text-xs font-semibold text-white transition-colors hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Archive className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>
                            {busyId === `pzip_${row.pendaftarName}` ? 'Menjana...' : 'ZIP'}
                          </span>
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Section B: Per-PIC Breakdown */}
      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 px-5 py-3.5">
          <div>
            <h2 className="font-display text-sm font-semibold text-slate-900">
              Senarai Pecahan Fail Mengikut PIC
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Klik mana-mana baris PIC untuk melihat senarai fail KPPU, julat no. Bil, atau pratonton data Kolum A–V
            </p>
          </div>
          <span className="font-mono text-xs tabular-nums text-slate-600">
            {filteredGroups.length} PIC dipaparkan
          </span>
        </div>

        {filteredGroups.length === 0 ? (
          <div className="px-6 py-12 text-center text-sm text-slate-600">
            Tiada rekod PIC sepadan dengan carian atau penapis semasa.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-sm">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50/70 text-xs font-semibold text-slate-600">
                  <th className="w-10 py-3 pl-4 pr-2" aria-label="Kembang"></th>
                  <th className="px-3 py-3">Nama PIC</th>
                  <th className="px-3 py-3">Nama Pendaftar</th>
                  <th className="px-3 py-3 text-right">Data</th>
                  <th className="px-3 py-3 text-right">Fail</th>
                  <th className="px-3 py-3">Julat Fail Output</th>
                  <th className="px-3 py-3">Julat Bil Asal</th>
                  <th className="py-3 pl-3 pr-5 text-right">Tindakan</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredGroups.map((group) => {
                  const isExpanded = Boolean(expandedKeys[group.key]);
                  return (
                    <React.Fragment key={group.key}>
                      <tr className="transition-colors hover:bg-slate-50/70">
                        <td className="py-3 pl-4 pr-2">
                          <button
                            type="button"
                            onClick={() => toggleExpand(group.key)}
                            aria-expanded={isExpanded}
                            aria-label={`Papar fail bagi ${group.picDisplayName}`}
                            className="flex h-7 w-7 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 cursor-pointer"
                          >
                            {isExpanded ? (
                              <ChevronDown className="h-4 w-4" aria-hidden="true" />
                            ) : (
                              <ChevronRight className="h-4 w-4" aria-hidden="true" />
                            )}
                          </button>
                        </td>
                        <td
                          onClick={() => toggleExpand(group.key)}
                          className="cursor-pointer px-3 py-3 font-medium text-slate-900"
                        >
                          <span>{group.picDisplayName}</span>
                          {group.breakdownNote && (
                            <span className="mt-0.5 block text-xs font-normal text-slate-500">
                              {group.breakdownNote}
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-3 text-xs font-semibold text-teal-800">
                          {group.assignedPendaftarName || '—'}
                        </td>
                        <td className="px-3 py-3 text-right font-mono tabular-nums font-semibold text-slate-900">
                          {group.totalRecords.toLocaleString('ms-MY')}
                        </td>
                        <td className="px-3 py-3 text-right font-mono tabular-nums font-medium text-teal-700">
                          {group.chunks.length}
                        </td>
                        <td className="px-3 py-3 font-mono text-xs text-slate-700 whitespace-nowrap">
                          {formatGroupFileRange(group)}
                        </td>
                        <td className="max-w-[200px] truncate px-3 py-3 font-mono text-xs tabular-nums text-slate-600">
                          {group.bilSummary}
                        </td>
                        <td className="py-3 pl-3 pr-5 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() => onPreviewChunk(group.key, group.chunks[0]?.id || '')}
                              className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                              <span>Pratonton</span>
                            </button>
                            <button
                              type="button"
                              disabled={busyId === `zip_${group.key}`}
                              onClick={() => handleDownloadPicZip(group)}
                              className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              <Archive className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                              <span>
                                {busyId === `zip_${group.key}` ? 'Menjana...' : 'ZIP PIC'}
                              </span>
                            </button>
                          </div>
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr className="bg-slate-50/60">
                          <td colSpan={8} className="px-6 py-4">
                            <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
                              <table className="w-full border-collapse text-left text-xs">
                                <thead>
                                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                                    <th className="px-3 py-2 font-semibold">Fail Output</th>
                                    <th className="px-3 py-2 font-semibold">Pendaftar</th>
                                    <th className="px-3 py-2 text-right font-semibold">Rekod</th>
                                    <th className="px-3 py-2 font-semibold">Julat Bil Asal</th>
                                    <th className="px-3 py-2 font-semibold">Baris Excel</th>
                                    <th className="px-3 py-2 text-right font-semibold">Tindakan</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {group.chunks.map((chunk) => (
                                    <tr key={chunk.id} className="hover:bg-slate-50/70">
                                      <td className="px-3 py-2 font-mono font-semibold text-slate-900 whitespace-nowrap">
                                        {chunk.fileName}
                                      </td>
                                      <td className="px-3 py-2 font-medium text-teal-800 whitespace-nowrap">
                                        {chunk.assignedPendaftarName || '—'}
                                      </td>
                                      <td className="px-3 py-2 text-right font-mono tabular-nums text-slate-800">
                                        {chunk.recordCount}
                                      </td>
                                      <td className="px-3 py-2 font-mono tabular-nums text-slate-700">
                                        {chunk.bilSummary}
                                      </td>
                                      <td className="px-3 py-2 font-mono tabular-nums text-slate-500">
                                        {chunk.excelRowSummary}
                                      </td>
                                      <td className="px-3 py-2 text-right whitespace-nowrap">
                                        <div className="inline-flex items-center gap-2">
                                          <button
                                            type="button"
                                            onClick={() => onPreviewChunk(group.key, chunk.id)}
                                            className="rounded border border-slate-200 bg-white px-2 py-1 font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                                          >
                                            Pratonton
                                          </button>
                                          <button
                                            type="button"
                                            disabled={busyId === chunk.id}
                                            onClick={() => handleDownloadChunk(chunk)}
                                            className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2 py-1 font-semibold text-slate-800 hover:bg-slate-50 disabled:opacity-50 cursor-pointer"
                                          >
                                            <Download className="h-3 w-3" aria-hidden="true" />
                                            <span>{busyId === chunk.id ? '...' : '.xlsx'}</span>
                                          </button>
                                        </div>
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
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
        )}
      </div>
    </div>
  );
};
