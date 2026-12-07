import React, { useRef, useState } from 'react';
import { Upload, FileSpreadsheet, Download, ArrowRight } from 'lucide-react';

interface UploadStageProps {
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  onDownloadSample: () => void;
  isLoading: boolean;
  errorMessage: string | null;
}

export const UploadStage: React.FC<UploadStageProps> = ({
  onFileSelected,
  onLoadSample,
  onDownloadSample,
  isLoading,
  errorMessage,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleFiles = (files: FileList | null) => {
    if (!files || files.length === 0) return;
    onFileSelected(files[0]);
  };

  const handleDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    handleFiles(e.dataTransfer.files);
  };

  return (
    <div className="mx-auto max-w-5xl py-10">
      <div className="mb-8 max-w-3xl">
        <p className="mb-2 text-xs font-medium text-slate-500">
          Kolum PIC: S · Had setiap fail: 50 rekod · Susunan dikekalkan: Kolum A hingga V
        </p>
        <h1 className="font-display text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl [text-wrap:balance]">
          Asingkan Rekod Excel Mengikut Nama PIC dan Muat Turun dalam Satu ZIP
        </h1>
        <p className="mt-3 text-base leading-relaxed text-slate-600">
          Muat naik fail Excel anda untuk mengasingkan baris mengikut nama PIC dalam Kolum S secara automatik. Setiap PIC yang melebihi 50 rekod akan dipecahkan kepada Fail 1, Fail 2, dan seterusnya dengan tajuk serta susunan asal Kolum A hingga V dikekalkan sepenuhnya.
        </p>
      </div>

      {errorMessage && (
        <div
          role="alert"
          className="mb-6 flex items-start justify-between gap-4 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
        >
          <span>{errorMessage}</span>
        </div>
      )}

      <div
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        className={`relative rounded-xl border-2 border-dashed bg-white px-6 py-12 text-center transition-colors duration-150 sm:px-12 ${
          isDragging
            ? 'border-teal-600 bg-teal-50/40'
            : 'border-slate-300 hover:border-slate-400'
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
          className="sr-only"
          onChange={(e) => {
            handleFiles(e.target.files);
            e.target.value = '';
          }}
        />

        <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-lg border border-slate-200 bg-slate-50 text-slate-700">
          <FileSpreadsheet className="h-6 w-6" aria-hidden="true" />
        </div>

        <h2 className="mt-4 font-display text-lg font-semibold text-slate-900">
          {isLoading ? 'Sedang membaca fail Excel...' : 'Lepaskan fail Excel di sini atau pilih fail dari komputer'}
        </h2>
        <p className="mt-1.5 text-sm text-slate-500">
          Menyokong format .xlsx, .xls dan .csv · Semua pemprosesan dilakukan terus dalam pelayar anda
        </p>

        <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
          <button
            type="button"
            disabled={isLoading}
            onClick={() => inputRef.current?.click()}
            className="inline-flex min-h-[42px] items-center gap-2 rounded-lg bg-teal-700 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Upload className="h-4 w-4" aria-hidden="true" />
            <span>Pilih Fail Excel</span>
          </button>

          <button
            type="button"
            disabled={isLoading}
            onClick={onLoadSample}
            className="inline-flex min-h-[42px] items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-600 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <span>Cuba Dengan Data Contoh</span>
            <ArrowRight className="h-4 w-4" aria-hidden="true" />
          </button>

          <button
            type="button"
            disabled={isLoading}
            onClick={onDownloadSample}
            className="inline-flex min-h-[42px] items-center gap-1.5 rounded-lg px-3 py-2.5 text-sm font-medium text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-600 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-4 w-4" aria-hidden="true" />
            <span>Muat Turun Fail Contoh</span>
          </button>
        </div>
      </div>

      <div className="mt-10 grid grid-cols-1 divide-y divide-slate-200 border-t border-slate-200 pt-8 md:grid-cols-3 md:divide-x md:divide-y-0">
        <div className="pb-6 md:pb-0 md:pr-8">
          <p className="font-mono text-xs font-medium text-teal-700">01. Pengasingan Kolum S</p>
          <h3 className="mt-1.5 font-display text-base font-semibold text-slate-900">
            Satu PIC, Fail Tersendiri
          </h3>
          <p className="mt-1 text-sm leading-relaxed text-slate-600">
            Setiap nama PIC unik yang ditemui dalam Kolum S akan dikumpulkan bersama kesemua baris rekod miliknya.
          </p>
        </div>

        <div className="py-6 md:px-8 md:py-0">
          <p className="font-mono text-xs font-medium text-teal-700">02. Had 50 Rekod / Fail</p>
          <h3 className="mt-1.5 font-display text-base font-semibold text-slate-900">
            Pecahan Automatik Berperingkat
          </h3>
          <p className="mt-1 text-sm leading-relaxed text-slate-600">
            PIC dengan lebih 50 rekod dipecahkan mengikut urutan: Fail 1 (50 rekod), Fail 2 (50 rekod), dan Fail 3 untuk baki rekod.
          </p>
        </div>

        <div className="pt-6 md:pl-8 md:pt-0">
          <p className="font-mono text-xs font-medium text-teal-700">03. Kolum A–V &amp; Arkib ZIP</p>
          <h3 className="mt-1.5 font-display text-base font-semibold text-slate-900">
            Struktur Asal Dikekalkan
          </h3>
          <p className="mt-1 text-sm leading-relaxed text-slate-600">
            Tajuk asal dan susunan Kolum A hingga V dikekalkan dalam setiap fail .xlsx sebelum digabungkan ke dalam satu ZIP.
          </p>
        </div>
      </div>
    </div>
  );
};
