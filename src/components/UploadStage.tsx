import React, { useRef, useState } from 'react';
import { FileSpreadsheet, Upload, Download } from 'lucide-react';

interface UploadStageProps {
  onFileSelected: (file: File) => void;
  onLoadSample: (withPicColumn: boolean) => void;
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
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileSelected(file);
    }
  };

  return (
    <section aria-labelledby="upload-hero-heading" className="mx-auto max-w-[1040px] py-10">
      <div className="grid grid-cols-1 items-stretch gap-10 lg:grid-cols-12">
        <div className="flex flex-col justify-between lg:col-span-6">
          <div>
            <p className="text-xs font-medium tracking-wide text-slate-500">
              Pemprosesan 100% Tempatan · Kolum A–V · KPPU1–KPPU333
            </p>
            <h1
              id="upload-hero-heading"
              className="mt-3 font-display text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl [text-wrap:balance]"
            >
              Pecah fail Excel ikut had 50 rekod, pasangan PIC dan Pendaftar dalam satu klik.
            </h1>
            <p className="mt-4 text-base leading-relaxed text-slate-600">
              Muat naik fail Excel induk Kolum A hingga V. Sistem menyusun urutan PIC daripada{' '}
              <span className="font-medium text-slate-900">
                Ashawina, Rafidah, Zihan, Nasir, Atiqah, Haslyn dan Liza
              </span>
              , memecahkan data secara berperingkat, memadankan Pendaftar{' '}
              <span className="font-medium text-slate-900">Don, Nawal dan Zarif</span> ke Kolum V,
              serta membersihkan Kolum M–P sebelum dijana ke dalam arkib ZIP berserta laporan penuh.
            </p>
          </div>

          <dl className="mt-8 grid grid-cols-3 divide-x divide-slate-200 border-t border-slate-200 pt-6">
            <div className="pr-4">
              <dt className="text-xs text-slate-500">Had Setiap Fail</dt>
              <dd className="mt-1 font-mono text-lg font-semibold tabular-nums text-slate-900">
                50 rekod
              </dd>
            </div>
            <div className="px-4">
              <dt className="text-xs text-slate-500">Agihan Liza</dt>
              <dd className="mt-1 font-mono text-lg font-semibold tabular-nums text-slate-900">
                48 fail (16×3)
              </dd>
            </div>
            <div className="pl-4">
              <dt className="text-xs text-slate-500">Kolum Output</dt>
              <dd className="mt-1 font-mono text-lg font-semibold tabular-nums text-teal-700">
                A hingga V
              </dd>
            </div>
          </dl>
        </div>

        <div className="lg:col-span-6">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => !isLoading && fileInputRef.current?.click()}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if ((e.key === 'Enter' || e.key === ' ') && !isLoading) {
                e.preventDefault();
                fileInputRef.current?.click();
              }
            }}
            className={`flex h-full min-h-[280px] cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center transition-colors duration-150 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 ${
              isDragging
                ? 'border-teal-700 bg-teal-50/40'
                : 'border-slate-300 bg-white hover:border-slate-400 hover:bg-slate-50/50'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
              className="sr-only"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) onFileSelected(file);
                e.target.value = '';
              }}
            />

            <div className="flex h-12 w-12 items-center justify-center rounded-lg border border-slate-200 bg-slate-50 text-teal-700">
              {isLoading ? (
                <FileSpreadsheet className="h-6 w-6 animate-pulse" aria-hidden="true" />
              ) : (
                <Upload className="h-6 w-6" aria-hidden="true" />
              )}
            </div>

            <h2 className="mt-4 font-display text-lg font-semibold text-slate-900">
              {isLoading ? 'Sedang membaca fail Excel...' : 'Pilih atau seret fail Excel ke sini'}
            </h2>
            <p className="mt-1.5 text-sm text-slate-500">
              Menyokong .xlsx, .xls, .xlsm, .xlsb dan .csv · Semua data diproses di pelayar anda
            </p>

            <button
              type="button"
              disabled={isLoading}
              onClick={(e) => {
                e.stopPropagation();
                fileInputRef.current?.click();
              }}
              className="mt-6 inline-flex min-h-[42px] items-center gap-2 rounded-lg bg-teal-700 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Upload className="h-4 w-4" aria-hidden="true" />
              <span>{isLoading ? 'Memproses...' : 'Muat Naik Fail Excel'}</span>
            </button>
          </div>
        </div>
      </div>

      {errorMessage && (
        <div
          role="alert"
          className="mt-6 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
        >
          {errorMessage}
        </div>
      )}

      <div className="mt-8 flex flex-wrap items-center justify-between gap-4 border-t border-slate-200 pt-6">
        <div className="text-sm text-slate-600">
          Perlukan data ujian untuk melihat laporan Don, Nawal, Zarif dan pecahan Kolum M–P?
        </div>
        <div className="flex flex-wrap items-center gap-3">
          <button
            type="button"
            disabled={isLoading}
            onClick={() => onLoadSample(true)}
            className="inline-flex min-h-[40px] items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
            <span>Cuba Contoh (PIC Sedia Ada)</span>
          </button>
          <button
            type="button"
            disabled={isLoading}
            onClick={() => onLoadSample(false)}
            className="inline-flex min-h-[40px] items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-teal-700" aria-hidden="true" />
            <span>Cuba Contoh (Agih Automatik)</span>
          </button>
          <button
            type="button"
            disabled={isLoading}
            onClick={onDownloadSample}
            className="inline-flex min-h-[40px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Muat Turun Contoh (.xlsx)</span>
          </button>
        </div>
      </div>

      <div className="mt-10 grid grid-cols-1 gap-6 border-t border-slate-200 pt-8 md:grid-cols-3">
        <div>
          <p className="font-mono text-xs font-semibold text-teal-700">01</p>
          <h3 className="mt-1.5 font-display text-sm font-semibold text-slate-900">
            Susunan PIC &amp; Pecahan 50 Rekod
          </h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-600">
            Fail dilabel mengikut turutan bermula KPPU1 mengikut urutan Ashawina, Rafidah, Zihan,
            Nasir, Atiqah, Haslyn dan Liza (tepat 48 fail untuk agihan seimbang).
          </p>
        </div>
        <div>
          <p className="font-mono text-xs font-semibold text-teal-700">02</p>
          <h3 className="mt-1.5 font-display text-sm font-semibold text-slate-900">
            Pemetaan Pendaftar ke Kolum V
          </h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-600">
            Don menerima Ashawina &amp; Rafidah, Nawal menerima Zihan &amp; Nasir, Zarif menerima
            Atiqah &amp; Haslyn, dan 48 fail Liza dibahagi 16 fail setiap Pendaftar.
          </p>
        </div>
        <div>
          <p className="font-mono text-xs font-semibold text-teal-700">03</p>
          <h3 className="mt-1.5 font-display text-sm font-semibold text-slate-900">
            Kolum M–P &amp; Laporan Terperinci
          </h3>
          <p className="mt-1 text-xs leading-relaxed text-slate-600">
            Sifar awal Kolum M dipadam, Seksyen Kolum N dipindah ke Kolum O dalam huruf besar, dan
            laporan Excel lengkap Pendaftar &amp; PIC disertakan di dalam ZIP.
          </p>
        </div>
      </div>
    </section>
  );
};
