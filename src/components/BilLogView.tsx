import React, { useMemo, useState } from 'react';
import { Download, Search } from 'lucide-react';
import {
  SheetAnalysis,
  SplitSummary,
  buildAllocationReportBytes,
  triggerDownloadBlob,
} from '../utils/excelSplitter';

interface BilLogViewProps {
  analysis: SheetAnalysis;
  summary: SplitSummary;
  sourceFileName: string;
}

const PAGE_SIZE = 100;

export const BilLogView: React.FC<BilLogViewProps> = ({
  analysis,
  summary,
  sourceFileName,
}) => {
  const [query, setQuery] = useState('');
  const [selectedPendaftar, setSelectedPendaftar] = useState<string>('ALL');
  const [page, setPage] = useState(1);
  const [downloading, setDownloading] = useState(false);

  const pendaftarOptions = useMemo(
    () => summary.pendaftarRows.map((r) => r.pendaftarName),
    [summary.pendaftarRows]
  );

  const filteredEntries = useMemo(() => {
    const q = query.trim().toLowerCase();
    return summary.allocationLog.filter((entry) => {
      if (selectedPendaftar !== 'ALL' && entry.pendaftarName !== selectedPendaftar) {
        return false;
      }
      if (!q) return true;
      return (
        String(entry.bilNumber).includes(q) ||
        entry.sourcePicLabel.toLowerCase().includes(q) ||
        entry.pendaftarName.toLowerCase().includes(q) ||
        entry.fileName.toLowerCase().includes(q) ||
        entry.colAValue.toLowerCase().includes(q)
      );
    });
  }, [summary.allocationLog, selectedPendaftar, query]);

  const totalPages = Math.max(1, Math.ceil(filteredEntries.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const visibleEntries = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredEntries.slice(start, start + PAGE_SIZE);
  }, [filteredEntries, safePage]);

  const handleDownloadReport = async () => {
    setDownloading(true);
    try {
      const bytes = await buildAllocationReportBytes(analysis, summary);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const baseName = sourceFileName.replace(/\.[^/.]+$/, '');
      triggerDownloadBlob(blob, `${baseName}_Laporan_Terperinci_PIC_Pendaftar.xlsx`);
    } finally {
      setDownloading(false);
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-slate-200 bg-white px-5 py-3.5">
        <div className="flex flex-wrap items-center gap-3">
          <div className="relative min-w-[240px]">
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
              placeholder="Cari Bil, PIC, Pendaftar, atau KPPU..."
              className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white pl-9 pr-3 py-1.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
            />
          </div>

          {pendaftarOptions.length > 0 && (
            <div className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
              <button
                type="button"
                onClick={() => {
                  setSelectedPendaftar('ALL');
                  setPage(1);
                }}
                className={`rounded-md px-3 py-1 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  selectedPendaftar === 'ALL'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Semua ({summary.totalRecords.toLocaleString('ms-MY')})
              </button>
              {pendaftarOptions.map((pName) => (
                <button
                  key={pName}
                  type="button"
                  onClick={() => {
                    setSelectedPendaftar(pName);
                    setPage(1);
                  }}
                  className={`rounded-md px-3 py-1 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    selectedPendaftar === pName
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {pName}
                </button>
              ))}
            </div>
          )}
        </div>

        <button
          type="button"
          disabled={downloading}
          onClick={handleDownloadReport}
          className="inline-flex min-h-[38px] items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-teal-800 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Download className="h-3.5 w-3.5" aria-hidden="true" />
          <span>{downloading ? 'Menjana Laporan...' : 'Muat Turun Laporan Terperinci (.xlsx)'}</span>
        </button>
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
        {visibleEntries.length === 0 ? (
          <div className="px-6 py-12 text-center text-sm text-slate-600">
            Tiada rekod Bil sepadan dengan carian semasa.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 font-semibold text-slate-600">
                  <th className="px-4 py-2.5">Bil Data</th>
                  <th className="px-3 py-2.5">Baris Excel</th>
                  <th className="px-3 py-2.5">Kolum A</th>
                  <th className="px-3 py-2.5">Nama PIC</th>
                  <th className="px-3 py-2.5">Nama Pendaftar</th>
                  <th className="px-3 py-2.5">Fail Output</th>
                  <th className="px-4 py-2.5 text-right">Susunan Fail</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {visibleEntries.map((entry) => (
                  <tr key={entry.bilNumber} className="hover:bg-slate-50/70">
                    <td className="px-4 py-2 font-mono font-semibold tabular-nums text-slate-900">
                      {entry.bilNumber}
                    </td>
                    <td className="px-3 py-2 font-mono tabular-nums text-slate-500">
                      {entry.excelRowNumber}
                    </td>
                    <td className="max-w-[200px] truncate px-3 py-2 text-slate-700">
                      {entry.colAValue || '—'}
                    </td>
                    <td className="px-3 py-2 font-medium text-slate-900">
                      {entry.sourcePicLabel}
                    </td>
                    <td className="px-3 py-2 font-semibold text-teal-800">
                      {entry.pendaftarName}
                    </td>
                    <td className="px-3 py-2 font-mono font-medium text-slate-800">
                      {entry.fileName}
                    </td>
                    <td className="px-4 py-2 text-right font-mono tabular-nums text-slate-600">
                      {entry.recordInFile}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        {totalPages > 1 && (
          <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-slate-50/60 px-5 py-3 text-xs text-slate-600">
            <span className="font-mono tabular-nums">
              Halaman {safePage} daripada {totalPages} ·{' '}
              {filteredEntries.length.toLocaleString('ms-MY')} rekod
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="min-h-[32px] rounded border border-slate-300 bg-white px-3 py-1 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              >
                Sebelumnya
              </button>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="min-h-[32px] rounded border border-slate-300 bg-white px-3 py-1 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              >
                Seterusnya
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
