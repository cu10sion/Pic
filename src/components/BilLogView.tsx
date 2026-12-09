import React, { useMemo, useState } from 'react';
import { Archive, Check, Copy, Download, FileSpreadsheet, Search } from 'lucide-react';
import {
  RowTransformOptions,
  SheetAnalysis,
  SplitSummary,
  buildAllocationReportBytes,
  buildPendaftarReportBytes,
  buildPicAndPendaftarBreakdown,
  formatChunksFileRange,
  generatePendaftarZipBlob,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface BilLogViewProps {
  analysis: SheetAnalysis;
  summary: SplitSummary;
  sourceFileName: string;
  transformOptions: RowTransformOptions;
  onPreviewChunk: (picKey: string, chunkId: string) => void;
}

type LogSubMode = 'by-pic' | 'by-bil';
const PAGE_SIZE = 100;

export const BilLogView: React.FC<BilLogViewProps> = ({
  analysis,
  summary,
  sourceFileName,
  transformOptions,
  onPreviewChunk,
}) => {
  const [subMode, setSubMode] = useState<LogSubMode>('by-pic');
  const [query, setQuery] = useState('');
  const [page, setPage] = useState(1);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const [exportingPendaftar, setExportingPendaftar] = useState<string | null>(null);

  const colAHeader = analysis.columnHeaders[0] || 'Kolum A';

  const breakdown = useMemo(() => buildPicAndPendaftarBreakdown(summary), [summary]);

  const filteredPendaftarRows = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return breakdown.pendaftarRows;
    return breakdown.pendaftarRows.filter(
      (r) =>
        r.pendaftarName.toLowerCase().includes(q) ||
        r.memberPicsSummary.toLowerCase().includes(q) ||
        r.fileRange.toLowerCase().includes(q)
    );
  }, [breakdown.pendaftarRows, query]);

  const filteredGroups = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return summary.groups;
    return summary.groups.filter((g) => {
      if (g.picDisplayName.toLowerCase().includes(q)) return true;
      if ((g.assignedPendaftarName || '').toLowerCase().includes(q)) return true;
      if (
        g.chunks.some(
          (c) =>
            (c.sourcePicLabel || '').toLowerCase().includes(q) ||
            (c.assignedPendaftarName || '').toLowerCase().includes(q)
        )
      ) {
        return true;
      }
      return g.bilList.some((b) => String(b) === q);
    });
  }, [summary.groups, query]);

  const filteredPicRows = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return breakdown.picRows;
    return breakdown.picRows.filter(
      (r) =>
        r.sourcePicName.toLowerCase().includes(q) ||
        r.assignedPendaftarSummary.toLowerCase().includes(q) ||
        r.fileRange.toLowerCase().includes(q)
    );
  }, [breakdown.picRows, query]);

  const filteredPicToPendaftarRows = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return breakdown.picToPendaftarRows;
    return breakdown.picToPendaftarRows.filter(
      (r) =>
        r.sourcePicName.toLowerCase().includes(q) ||
        r.pendaftarName.toLowerCase().includes(q) ||
        r.fileRange.toLowerCase().includes(q)
    );
  }, [breakdown.picToPendaftarRows, query]);

  const filteredLog = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return summary.allocationLog;
    return summary.allocationLog.filter(
      (entry) =>
        String(entry.bilNumber).includes(q) ||
        String(entry.excelRowNumber).includes(q) ||
        entry.picDisplayName.toLowerCase().includes(q) ||
        (entry.pendaftarName || '').toLowerCase().includes(q) ||
        (entry.sourcePicLabel || '').toLowerCase().includes(q) ||
        entry.colAValue.toLowerCase().includes(q) ||
        entry.fileName.toLowerCase().includes(q)
    );
  }, [summary.allocationLog, query]);

  const totalPages = Math.max(1, Math.ceil(filteredLog.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pagedLog = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredLog.slice(start, start + PAGE_SIZE);
  }, [filteredLog, safePage]);

  const handleCopy = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedKey(id);
      setTimeout(() => {
        setCopiedKey((prev) => (prev === id ? null : prev));
      }, 1500);
    } catch {
      // Clipboard blocked in restricted iframe
    }
  };

  const handleDownloadReport = async () => {
    setIsExporting(true);
    try {
      const bytes = await buildAllocationReportBytes(analysis, summary);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const baseName = sourceFileName.replace(/\.[^/.]+$/, '');
      triggerDownloadBlob(blob, `${baseName}_Laporan_Terperinci_PIC_Pendaftar.xlsx`);
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-slate-200 bg-white px-4 py-3">
        <div className="flex flex-wrap items-center gap-3">
          <div className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => {
                setSubMode('by-pic');
                setPage(1);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                subMode === 'by-pic'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Senarai Bil Setiap PIC
            </button>
            <button
              type="button"
              onClick={() => {
                setSubMode('by-bil');
                setPage(1);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                subMode === 'by-bil'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Semak Mengikut No. Bil ({summary.totalRecords})
            </button>
          </div>

          <div className="relative">
            <Search
              className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={query}
              onChange={(e) => {
                setQuery(e.target.value);
                setPage(1);
              }}
              placeholder={
                subMode === 'by-pic'
                  ? 'Cari nama PIC atau no. bil...'
                  : 'Cari no. bil, PIC, atau fail...'
              }
              aria-label="Cari rekod bil PIC"
              className="min-h-[38px] w-64 rounded-lg border border-slate-300 bg-white pl-9 pr-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
            />
          </div>
        </div>

        <button
          type="button"
          disabled={isExporting}
          onClick={handleDownloadReport}
          className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-teal-200 bg-teal-50/70 px-3.5 py-1.5 text-xs font-semibold text-teal-800 transition-colors hover:bg-teal-100/70 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Download className="h-3.5 w-3.5" aria-hidden="true" />
          <span>
            {isExporting ? 'Menjana Laporan...' : 'Muat Turun Laporan Terperinci (.xlsx)'}
          </span>
        </button>
      </div>

      {subMode === 'by-pic' ? (
        <div className="space-y-4">
          {filteredPendaftarRows.length > 0 && (
            <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50 px-5 py-3">
                <div>
                  <h2 className="font-display text-sm font-semibold text-slate-900">
                    {breakdown.hasDistinctSourcePics
                      ? 'Ringkasan & Laporan Mengikut Pendaftar'
                      : 'Ringkasan Jumlah Fail & Data Diterima Setiap Orang'}
                  </h2>
                  <p className="text-xs text-slate-500">
                    Jumlah fail, jumlah data, serta muat turun laporan khas dan arkib ZIP atas nama setiap {breakdown.hasDistinctSourcePics ? 'Pendaftar' : 'PIC atau individu'}
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    const header = 'No.\tNama Pendaftar / PIC\tPecahan PIC\tJumlah Fail\tJumlah Data Diterima\tFail Output Diterima\tJulat Bil Asal';
                    const lines = filteredPendaftarRows.map((r, i) =>
                      [
                        i + 1,
                        r.pendaftarName,
                        r.memberPicsSummary,
                        r.fileCount,
                        r.recordCount,
                        r.fileRange,
                        r.bilSummary,
                      ].join('\t')
                    );
                    const totalLine = [
                      '',
                      'JUMLAH KESELURUHAN',
                      `${filteredPendaftarRows.length} ${breakdown.hasDistinctSourcePics ? 'pendaftar' : 'orang'}`,
                      filteredPendaftarRows.reduce((s, r) => s + r.fileCount, 0),
                      filteredPendaftarRows.reduce((s, r) => s + r.recordCount, 0),
                      formatChunksFileRange(summary.groups.flatMap((g) => g.chunks)),
                      summary.totalRecords > 0 ? `1–${summary.totalRecords}` : '-',
                    ].join('\t');
                    handleCopy('summary-table', [header, ...lines, totalLine].join('\n'));
                  }}
                  className="inline-flex min-h-[32px] items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  {copiedKey === 'summary-table' ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                      <span className="text-teal-800">Disalin</span>
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Salin Ringkasan</span>
                    </>
                  )}
                </button>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50/60 font-semibold text-slate-600">
                      <th className="w-12 py-2.5 pl-5 pr-2 text-center">No.</th>
                      <th className="py-2.5 px-3">
                        {breakdown.hasDistinctSourcePics ? 'Nama Pendaftar' : 'Nama PIC / Individu'}
                      </th>
                      <th className="py-2.5 px-3 text-right">Jumlah Fail</th>
                      <th className="py-2.5 px-3 text-right">Jumlah Data Diterima</th>
                      <th className="py-2.5 px-3">Fail Output Diterima</th>
                      <th className="py-2.5 px-3">Julat Bil Data Asal</th>
                      <th className="py-2.5 pl-3 pr-5 text-right">Laporan &amp; ZIP Pendaftar</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {filteredPendaftarRows.map((row, idx) => (
                      <tr key={`sum-${row.pendaftarName}`} className="hover:bg-slate-50/80">
                        <td className="py-2.5 pl-5 pr-2 text-center font-mono tabular-nums text-slate-400">
                          {idx + 1}
                        </td>
                        <td className="py-2.5 px-3 font-medium text-slate-900">
                          <div>{row.pendaftarName}</div>
                          {row.memberPicsSummary &&
                            row.memberPicsSummary !== row.pendaftarName && (
                              <div className="text-[11px] font-normal text-slate-500">
                                {row.memberPicsSummary}
                              </div>
                            )}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-teal-800">
                          {row.fileCount.toLocaleString('ms-MY')}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-slate-900">
                          {row.recordCount.toLocaleString('ms-MY')}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700">
                          {row.fileRange}
                        </td>
                        <td className="py-2.5 px-3 font-mono tabular-nums text-slate-600">
                          <div className="max-w-[200px] truncate" title={row.bilSummary}>
                            {row.bilSummary}
                          </div>
                        </td>
                        <td className="py-2.5 pl-3 pr-5 text-right">
                          <div className="inline-flex items-center justify-end gap-1.5">
                            <button
                              type="button"
                              disabled={exportingPendaftar === `rpt:${row.pendaftarName}`}
                              onClick={async () => {
                                setExportingPendaftar(`rpt:${row.pendaftarName}`);
                                try {
                                  const bytes = await buildPendaftarReportBytes(
                                    analysis,
                                    summary,
                                    row.pendaftarName
                                  );
                                  const blob = new Blob([bytes.buffer as ArrayBuffer], {
                                    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                  });
                                  const safeName = row.pendaftarName.replace(/[^a-zA-Z0-9_-]+/g, '_');
                                  triggerDownloadBlob(blob, `00_Laporan_${safeName}.xlsx`);
                                } finally {
                                  setExportingPendaftar(null);
                                }
                              }}
                              className="inline-flex min-h-[30px] items-center gap-1 rounded border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              <FileSpreadsheet className="h-3 w-3 text-teal-700" aria-hidden="true" />
                              <span>Laporan_{row.pendaftarName}.xlsx</span>
                            </button>
                            <button
                              type="button"
                              disabled={exportingPendaftar === `zip:${row.pendaftarName}`}
                              onClick={async () => {
                                setExportingPendaftar(`zip:${row.pendaftarName}`);
                                try {
                                  const blob = await generatePendaftarZipBlob(
                                    analysis,
                                    summary,
                                    row.pendaftarName,
                                    transformOptions
                                  );
                                  const safeName = row.pendaftarName.replace(/[^a-zA-Z0-9_-]+/g, '_');
                                  triggerDownloadBlob(blob, `${safeName}.zip`);
                                } finally {
                                  setExportingPendaftar(null);
                                }
                              }}
                              className="inline-flex min-h-[30px] items-center gap-1 rounded border border-teal-200 bg-teal-50/70 px-2 py-1 text-[11px] font-semibold text-teal-800 transition-colors hover:bg-teal-100/70 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              <Archive className="h-3 w-3" aria-hidden="true" />
                              <span>{row.pendaftarName}.zip</span>
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t-2 border-slate-200 bg-slate-50 font-semibold text-slate-900">
                    <tr>
                      <td className="py-2.5 pl-5 pr-2" />
                      <td className="py-2.5 px-3">JUMLAH KESELURUHAN</td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums text-teal-800">
                        {filteredPendaftarRows
                          .reduce((s, r) => s + r.fileCount, 0)
                          .toLocaleString('ms-MY')}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums">
                        {filteredPendaftarRows
                          .reduce((s, r) => s + r.recordCount, 0)
                          .toLocaleString('ms-MY')}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600" colSpan={3}>
                        {filteredPendaftarRows.length}{' '}
                        {breakdown.hasDistinctSourcePics ? 'pendaftar' : 'individu / PIC'}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          )}

          {breakdown.hasDistinctSourcePics && filteredPicRows.length > 0 && (
            <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50 px-5 py-3">
                <div>
                  <h2 className="font-display text-sm font-semibold text-slate-900">
                    Ringkasan Jumlah Fail &amp; Data Mengikut PIC Asal
                  </h2>
                  <p className="text-xs text-slate-500">
                    Bilangan fail dan jumlah data bagi setiap PIC serta pendaftar yang menerimanya
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    const header = 'No.\tNama PIC\tPendaftar Ditetapkan\tJumlah Fail\tJumlah Data\tJulat Fail Output\tJulat Bil Asal';
                    const lines = filteredPicRows.map((r, i) =>
                      [
                        i + 1,
                        r.sourcePicName,
                        r.assignedPendaftarSummary,
                        r.fileCount,
                        r.recordCount,
                        r.fileRange,
                        r.bilSummary,
                      ].join('\t')
                    );
                    const totalLine = [
                      '',
                      'JUMLAH KESELURUHAN',
                      `${filteredPicRows.length} PIC`,
                      filteredPicRows.reduce((s, r) => s + r.fileCount, 0),
                      filteredPicRows.reduce((s, r) => s + r.recordCount, 0),
                      formatChunksFileRange(summary.groups.flatMap((g) => g.chunks)),
                      summary.totalRecords > 0 ? `1–${summary.totalRecords}` : '-',
                    ].join('\t');
                    handleCopy('summary-pic-table', [header, ...lines, totalLine].join('\n'));
                  }}
                  className="inline-flex min-h-[32px] items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  {copiedKey === 'summary-pic-table' ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                      <span className="text-teal-800">Disalin</span>
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Salin Ringkasan PIC</span>
                    </>
                  )}
                </button>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50/60 font-semibold text-slate-600">
                      <th className="w-12 py-2.5 pl-5 pr-2 text-center">No.</th>
                      <th className="py-2.5 px-3">Nama PIC Asal</th>
                      <th className="py-2.5 px-3">Agihan Kepada Pendaftar</th>
                      <th className="py-2.5 px-3 text-right">Jumlah Fail</th>
                      <th className="py-2.5 px-3 text-right">Jumlah Data</th>
                      <th className="py-2.5 px-3">Julat Fail Output</th>
                      <th className="py-2.5 pl-3 pr-5">Julat Bil Data Asal</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {filteredPicRows.map((row, idx) => (
                      <tr key={`pic-sum-${row.sourcePicName}`} className="hover:bg-slate-50/80">
                        <td className="py-2.5 pl-5 pr-2 text-center font-mono tabular-nums text-slate-400">
                          {idx + 1}
                        </td>
                        <td className="py-2.5 px-3 font-medium text-slate-900">
                          {row.sourcePicName}
                        </td>
                        <td className="py-2.5 px-3 text-slate-700">
                          {row.assignedPendaftarSummary}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-teal-800">
                          {row.fileCount.toLocaleString('ms-MY')}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-slate-900">
                          {row.recordCount.toLocaleString('ms-MY')}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700">
                          {row.fileRange}
                        </td>
                        <td className="py-2.5 pl-3 pr-5 font-mono tabular-nums text-slate-600">
                          <div className="max-w-[220px] truncate" title={row.bilSummary}>
                            {row.bilSummary}
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="border-t-2 border-slate-200 bg-slate-50 font-semibold text-slate-900">
                    <tr>
                      <td className="py-2.5 pl-5 pr-2" />
                      <td className="py-2.5 px-3">JUMLAH KESELURUHAN</td>
                      <td className="py-2.5 px-3 font-mono text-slate-600">
                        {filteredPicRows.length} PIC
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums text-teal-800">
                        {filteredPicRows
                          .reduce((s, r) => s + r.fileCount, 0)
                          .toLocaleString('ms-MY')}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums">
                        {filteredPicRows
                          .reduce((s, r) => s + r.recordCount, 0)
                          .toLocaleString('ms-MY')}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600" colSpan={2}>
                        Pecahan terperinci turut dimasukkan ke dalam ZIP
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          )}

          {breakdown.hasDistinctSourcePics &&
            filteredPicToPendaftarRows.length > filteredPicRows.length && (
              <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
                <div className="border-b border-slate-200 bg-slate-50 px-5 py-3">
                  <h2 className="font-display text-sm font-semibold text-slate-900">
                    Pecahan Terperinci PIC kepada Pendaftar
                  </h2>
                  <p className="text-xs text-slate-500">
                    Jumlah fail dan data bagi setiap pasangan PIC dan Pendaftar mengikut susunan KPPU
                  </p>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50/60 font-semibold text-slate-600">
                        <th className="w-12 py-2.5 pl-5 pr-2 text-center">No.</th>
                        <th className="py-2.5 px-3">PIC Asal</th>
                        <th className="py-2.5 px-3">Pendaftar</th>
                        <th className="py-2.5 px-3 text-right">Jumlah Fail</th>
                        <th className="py-2.5 px-3 text-right">Jumlah Data</th>
                        <th className="py-2.5 px-3">Julat Fail Output</th>
                        <th className="py-2.5 pl-3 pr-5">Julat Bil Data Asal</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {filteredPicToPendaftarRows.map((pair, idx) => (
                        <tr
                          key={`pair-${pair.sourcePicName}-${pair.pendaftarName}`}
                          className="hover:bg-slate-50/80"
                        >
                          <td className="py-2.5 pl-5 pr-2 text-center font-mono tabular-nums text-slate-400">
                            {idx + 1}
                          </td>
                          <td className="py-2.5 px-3 font-medium text-slate-900">
                            {pair.sourcePicName}
                          </td>
                          <td className="py-2.5 px-3 text-slate-700">{pair.pendaftarName}</td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-teal-800">
                            {pair.fileCount.toLocaleString('ms-MY')}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold tabular-nums text-slate-900">
                            {pair.recordCount.toLocaleString('ms-MY')}
                          </td>
                          <td className="py-2.5 px-3 font-mono text-slate-700">{pair.fileRange}</td>
                          <td className="py-2.5 pl-3 pr-5 font-mono tabular-nums text-slate-600">
                            <div className="max-w-[220px] truncate" title={pair.bilSummary}>
                              {pair.bilSummary}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

          <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
            {filteredGroups.length === 0 ? (
              <div className="px-6 py-12 text-center text-sm text-slate-500">
                Tiada PIC atau nombor bil yang sepadan dengan carian anda.
              </div>
            ) : (
            <div className="divide-y divide-slate-200">
              {filteredGroups.map((group) => (
                <div key={group.key} className="px-5 py-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="flex flex-wrap items-baseline gap-2.5">
                      <h3
                        className={`font-display text-base font-semibold ${
                          group.isBlankPic ? 'text-amber-800 italic' : 'text-slate-900'
                        }`}
                      >
                        {group.picDisplayName}
                      </h3>
                      <span className="font-mono text-xs tabular-nums text-slate-500">
                        {group.assignedPendaftarName ? `Pendaftar: ${group.assignedPendaftarName} · ` : ''}
                        {group.totalRecords} rekod · {group.chunks.length} fail · Baris Excel {group.excelRowSummary}
                      </span>
                    </div>

                    <button
                      type="button"
                      onClick={() =>
                        handleCopy(
                          group.key,
                          `${group.picDisplayName} (${group.totalRecords} rekod) - Bil: ${group.bilList.join(', ')}`
                        )
                      }
                      className="inline-flex min-h-[32px] items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-1 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      {copiedKey === group.key ? (
                        <>
                          <Check className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
                          <span className="text-teal-800">Disalin</span>
                        </>
                      ) : (
                        <>
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>Salin Semua Bil</span>
                        </>
                      )}
                    </button>
                  </div>

                  <p className="mt-2 font-mono text-xs tabular-nums text-slate-700 leading-relaxed break-words">
                    <span className="font-semibold text-slate-900">Ringkasan Julat Bil: </span>
                    {group.bilSummary}
                  </p>

                  <div className="mt-3 max-h-[380px] overflow-y-auto divide-y divide-slate-100 rounded-lg border border-slate-200 bg-slate-50/50">
                    {group.chunks.map((chunk) => (
                      <div
                        key={chunk.id}
                        className="flex flex-wrap items-start justify-between gap-3 px-4 py-2.5 text-xs"
                      >
                        <div className="min-w-0 flex-1 space-y-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <button
                              type="button"
                              onClick={() => onPreviewChunk(group.key, chunk.id)}
                              className="font-mono font-semibold text-teal-800 hover:underline cursor-pointer"
                            >
                              {chunk.fileName}
                            </button>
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
                              chunk.sourcePicLabel !== group.picDisplayName && (
                                <>
                                  <span className="text-slate-400" aria-hidden="true">
                                    ·
                                  </span>
                                  <span className="font-medium text-slate-800">
                                    {chunk.sourcePicLabel}
                                  </span>
                                </>
                              )}
                            <span className="text-slate-400" aria-hidden="true">
                              ·
                            </span>
                            <span className="font-mono tabular-nums text-slate-600">
                              {chunk.recordCount} rekod (Julat Bil: {chunk.bilSummary})
                            </span>
                          </div>
                          {chunk.bilList.length <= 60 && (
                            <p className="font-mono text-[11px] tabular-nums text-slate-600 break-words">
                              No. Bil: {chunk.bilList.join(', ')}
                            </p>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          )}
          </div>
        </div>
      ) : (
        <div className="space-y-3">
          <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 font-semibold text-slate-600">
                    <th className="py-3 pl-4 pr-3 text-center">Bil Data Asal</th>
                    <th className="py-3 px-3 text-center">Baris Excel Asal</th>
                    <th className="py-3 px-3">Kolum A ({colAHeader})</th>
                    <th className="py-3 px-3">PIC Asal</th>
                    <th className="py-3 px-3">Nama Pendaftar</th>
                    <th className="py-3 px-3">Fail Excel Diterima</th>
                    <th className="py-3 pl-3 pr-4 text-right">Susunan Dalam Fail</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {pagedLog.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="px-6 py-10 text-center text-sm text-slate-500">
                        Tiada rekod bil ditemui untuk carian anda.
                      </td>
                    </tr>
                  ) : (
                    pagedLog.map((entry) => (
                      <tr
                        key={`${entry.bilNumber}-${entry.excelRowNumber}`}
                        className="hover:bg-slate-50/80"
                      >
                        <td className="py-2.5 pl-4 pr-3 text-center font-mono font-semibold tabular-nums text-teal-800">
                          {entry.bilNumber}
                        </td>
                        <td className="py-2.5 px-3 text-center font-mono tabular-nums text-slate-500">
                          Baris {entry.excelRowNumber}
                        </td>
                        <td className="py-2.5 px-3 text-slate-700">
                          <div className="max-w-[200px] truncate" title={entry.colAValue}>
                            {entry.colAValue || <span className="text-slate-300">—</span>}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-slate-700">
                          {entry.sourcePicLabel || entry.picDisplayName}
                        </td>
                        <td
                          className={`py-2.5 px-3 font-medium ${
                            entry.isBlankPic ? 'text-amber-800 italic' : 'text-slate-900'
                          }`}
                        >
                          {entry.pendaftarName || entry.picDisplayName}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700">
                          {entry.fileName}
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right font-mono tabular-nums text-slate-600">
                          Rekod {entry.recordInFile}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {totalPages > 1 && (
            <div className="flex items-center justify-between text-xs text-slate-600">
              <span className="font-mono tabular-nums">
                Halaman {safePage} daripada {totalPages} ({filteredLog.length} rekod)
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="rounded-md border border-slate-300 bg-white px-3 py-1.5 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                >
                  Sebelum
                </button>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="rounded-md border border-slate-300 bg-white px-3 py-1.5 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                >
                  Seterusnya
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
