import React, { useMemo, useRef, useState } from 'react';
import {
  Archive,
  FileSpreadsheet,
  FolderOpen,
  RotateCcw,
  Search,
  AlertTriangle,
} from 'lucide-react';
import {
  COL_INDEX_V,
  COLUMN_LETTERS_A_TO_V,
  DEFAULT_MAX_RECORDS_PER_FILE,
  DEFAULT_PENDAFTAR_RULES,
  DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT,
  DEFAULT_PENDAFTAR_SPLIT_NAMES,
  DEFAULT_PIC_COLUMN_INDEX,
  EqualDistributionMethod,
  FileNamingMode,
  RowTransformOptions,
  SplitConfig,
  WorkbookData,
  ZipStructureMode,
  analyzeSheet,
  buildAllocationReportBytes,
  detectPendaftarPicColumnIndex,
  extractUniquePicsFromSheet,
  generateAllZipBlob,
  groupAndSplitRecords,
  parseIndividualNames,
  readExcelFile,
  triggerDownloadBlob,
} from './utils/excelSplitter';
import { createSampleWorkbookFile } from './utils/sampleExcel';
import { UploadStage } from './components/UploadStage';
import { PicBreakdownTable } from './components/PicBreakdownTable';
import { DataPreviewTable } from './components/DataPreviewTable';
import { BilLogView } from './components/BilLogView';

type WorkspaceTab = 'summary' | 'bil-log' | 'preview';
type PicFilterMode = 'all' | 'over' | 'within';

export default function App() {
  const hiddenFileInputRef = useRef<HTMLInputElement | null>(null);

  const [workbookData, setWorkbookData] = useState<WorkbookData | null>(null);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const [config, setConfig] = useState<SplitConfig>({
    headerRowNumber: 1,
    picColumnIndex: DEFAULT_PIC_COLUMN_INDEX, // Column S
    maxRecordsPerFile: DEFAULT_MAX_RECORDS_PER_FILE, // 50 rekod
    caseInsensitivePic: false,
    zipStructureMode: 'pic-zips',
    includeAllocationReport: true,
    splitStrategy: 'pendaftar-grouping',
    individualNamesText: '',
    equalDistributionMethod: 'blocks-of-50',
    writeAssignedNameToPicColumn: true,
    pendaftarRules: DEFAULT_PENDAFTAR_RULES,
    pendaftarSplitNamesText: DEFAULT_PENDAFTAR_SPLIT_NAMES,
    pendaftarSplitFileCount: DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT,
    pendaftarTargetColumnIndex: COL_INDEX_V, // Column V
    writePendaftarToTargetColumn: true,
    fileNamingMode: 'sequential-prefix',
    fileLabelPrefix: 'KPPU',
    stripLeadingZerosColM: true,
    extractSeksyenColNToO: true,
    standardizeMPColumns: true,
    mpFontName: 'Calibri',
    mpFontSize: 11,
  });

  const [activeTab, setActiveTab] = useState<WorkspaceTab>('summary');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<PicFilterMode>('all');
  const [selectedPicKey, setSelectedPicKey] = useState<string>('');
  const [selectedChunkId, setSelectedChunkId] = useState<string>('');

  const [isLoadingFile, setIsLoadingFile] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [zipProgress, setZipProgress] = useState<{
    active: boolean;
    completed: number;
    total: number;
    currentFile: string;
  } | null>(null);

  const handleLoadFile = async (file: File) => {
    setIsLoadingFile(true);
    setErrorMessage(null);
    try {
      const data = await readExcelFile(file);
      const firstSheet = data.sheetNames[0];
      const firstAnalysis = analyzeSheet(data.workbook, firstSheet, config.headerRowNumber);
      const detected = detectPendaftarPicColumnIndex(
        firstAnalysis,
        config.picColumnIndex,
        config.pendaftarRules,
        config.pendaftarSplitNamesText
      );
      setWorkbookData(data);
      setSelectedSheet(firstSheet);
      setConfig((prev) => ({
        ...prev,
        picColumnIndex: detected.columnIndex,
        splitStrategy: detected.found ? 'pendaftar-grouping' : 'by-pic-column',
      }));
      setActiveTab('summary');
      setSearchQuery('');
      setFilterMode('all');
      setSelectedPicKey('');
      setSelectedChunkId('');
    } catch (err) {
      const message =
        err instanceof Error
          ? err.message
          : 'Fail Excel tidak dapat dibaca. Sila pastikan format fail adalah sah (.xlsx, .xls, atau .csv).';
      setErrorMessage(message);
    } finally {
      setIsLoadingFile(false);
    }
  };

  const handleLoadSample = async () => {
    const sampleFile = await createSampleWorkbookFile();
    await handleLoadFile(sampleFile);
  };

  const handleDownloadSample = async () => {
    const sampleFile = await createSampleWorkbookFile();
    triggerDownloadBlob(sampleFile, sampleFile.name);
  };

  const handleReset = () => {
    setWorkbookData(null);
    setSelectedSheet('');
    setErrorMessage(null);
    setSearchQuery('');
    setFilterMode('all');
    setSelectedPicKey('');
    setSelectedChunkId('');
  };

  const analysis = useMemo(() => {
    if (!workbookData || !selectedSheet) return null;
    try {
      return analyzeSheet(workbookData.workbook, selectedSheet, config.headerRowNumber);
    } catch {
      return null;
    }
  }, [workbookData, selectedSheet, config.headerRowNumber]);

  const summary = useMemo(() => {
    if (!analysis) return null;
    return groupAndSplitRecords(analysis, config);
  }, [analysis, config]);

  const filteredGroups = useMemo(() => {
    if (!summary) return [];
    const query = searchQuery.trim().toLowerCase();
    return summary.groups.filter((group) => {
      if (
        query &&
        !group.picDisplayName.toLowerCase().includes(query) &&
        !(group.assignedPendaftarName || '').toLowerCase().includes(query)
      ) {
        return false;
      }
      if (filterMode === 'over' && group.totalRecords <= config.maxRecordsPerFile) {
        return false;
      }
      if (filterMode === 'within' && group.totalRecords > config.maxRecordsPerFile) {
        return false;
      }
      return true;
    });
  }, [summary, searchQuery, filterMode, config.maxRecordsPerFile]);

  const handlePreviewChunk = (picKey: string, chunkId: string) => {
    setSelectedPicKey(picKey);
    setSelectedChunkId(chunkId);
    setActiveTab('preview');
  };

  const handleDownloadAllZip = async () => {
    if (!analysis || !summary || summary.totalFiles === 0) return;

    setZipProgress({
      active: true,
      completed: 0,
      total: summary.totalFiles + (config.includeAllocationReport ? 1 : 0),
      currentFile: '',
    });

    const transformOptions: RowTransformOptions = {
      stripLeadingZerosColM: config.stripLeadingZerosColM,
      extractSeksyenColNToO: config.extractSeksyenColNToO,
      standardizeMPColumns: config.standardizeMPColumns,
      mpFontName: config.mpFontName,
      mpFontSize: config.mpFontSize,
    };

    try {
      const zipBlob = await generateAllZipBlob(
        analysis,
        summary,
        config.zipStructureMode,
        config.includeAllocationReport,
        (completed, total, currentFile) => {
          setZipProgress({
            active: true,
            completed,
            total,
            currentFile,
          });
        },
        transformOptions
      );

      const baseName = (workbookData?.fileName || 'Rekod_PIC').replace(/\.[^/.]+$/, '');
      triggerDownloadBlob(zipBlob, `${baseName}_Pecahan_PIC.zip`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Ralat berlaku semasa menjana arkib ZIP.'
      );
    } finally {
      setZipProgress(null);
    }
  };

  const activePicColumnLetter =
    COLUMN_LETTERS_A_TO_V[config.picColumnIndex] || 'S';

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <input
        ref={hiddenFileInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
        className="sr-only"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            handleLoadFile(e.target.files[0]);
          }
          e.target.value = '';
        }}
      />

      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white">
        <div className="mx-auto flex max-w-[1280px] items-center justify-between gap-8 px-6 py-3.5 lg:px-8">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              if (workbookData) setActiveTab('summary');
            }}
            className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            PecahExcel PIC
          </a>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600">
            <button
              type="button"
              onClick={handleReset}
              className={`transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                !workbookData
                  ? 'text-slate-900 underline decoration-teal-600 decoration-2 underline-offset-8'
                  : 'hover:text-slate-900'
              }`}
            >
              Muat Naik Fail
            </button>
            <button
              type="button"
              disabled={!workbookData}
              onClick={() => setActiveTab('summary')}
              className={`transition-colors whitespace-nowrap shrink-0 ${
                !workbookData
                  ? 'cursor-not-allowed text-slate-300'
                  : activeTab === 'summary'
                  ? 'text-slate-900 underline decoration-teal-600 decoration-2 underline-offset-8 cursor-pointer'
                  : 'hover:text-slate-900 cursor-pointer'
              }`}
            >
              Ringkasan PIC
            </button>
            <button
              type="button"
              disabled={!workbookData}
              onClick={() => setActiveTab('bil-log')}
              className={`transition-colors whitespace-nowrap shrink-0 ${
                !workbookData
                  ? 'cursor-not-allowed text-slate-300'
                  : activeTab === 'bil-log'
                  ? 'text-slate-900 underline decoration-teal-600 decoration-2 underline-offset-8 cursor-pointer'
                  : 'hover:text-slate-900 cursor-pointer'
              }`}
            >
              Rekod Bil PIC
            </button>
            <button
              type="button"
              disabled={!workbookData}
              onClick={() => setActiveTab('preview')}
              className={`transition-colors whitespace-nowrap shrink-0 ${
                !workbookData
                  ? 'cursor-not-allowed text-slate-300'
                  : activeTab === 'preview'
                  ? 'text-slate-900 underline decoration-teal-600 decoration-2 underline-offset-8 cursor-pointer'
                  : 'hover:text-slate-900 cursor-pointer'
              }`}
            >
              Pratonton Kolum A–V
            </button>
          </nav>

          <div className="flex items-center shrink-0">
            {workbookData && summary && summary.totalFiles > 0 ? (
              <button
                type="button"
                disabled={Boolean(zipProgress?.active)}
                onClick={handleDownloadAllZip}
                className="inline-flex min-h-[40px] items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Archive className="h-4 w-4" aria-hidden="true" />
                <span>
                  {zipProgress?.active
                    ? `Menjana (${zipProgress.completed}/${zipProgress.total})...`
                    : `Muat Turun ZIP (${summary.totalFiles} fail)`}
                </span>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => hiddenFileInputRef.current?.click()}
                className="inline-flex min-h-[40px] items-center gap-2 rounded-lg bg-slate-900 px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-slate-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <FolderOpen className="h-4 w-4" aria-hidden="true" />
                <span>Pilih Fail Excel</span>
              </button>
            )}
          </div>
        </div>
      </header>

      <main id="top" className="mx-auto max-w-[1280px] px-6 py-8 lg:px-8">
        {!workbookData || !analysis || !summary ? (
          <UploadStage
            onFileSelected={handleLoadFile}
            onLoadSample={handleLoadSample}
            onDownloadSample={handleDownloadSample}
            isLoading={isLoadingFile}
            errorMessage={errorMessage}
          />
        ) : (
          <div className="space-y-6">
            {/* File Context & Reset Bar */}
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-5">
              <div className="flex items-center gap-3 min-w-0">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-teal-700">
                  <FileSpreadsheet className="h-5 w-5" aria-hidden="true" />
                </div>
                <div className="min-w-0">
                  <h1 className="truncate font-display text-xl font-bold text-slate-900">
                    {workbookData.fileName}
                  </h1>
                  <p className="mt-0.5 text-xs text-slate-500">
                    Helaian aktif: {analysis.sheetName} · Tajuk: Baris {config.headerRowNumber} · Kolum PIC: Kolum {activePicColumnLetter} · Had: {config.maxRecordsPerFile} rekod/fail
                  </p>
                </div>
              </div>

              <div className="flex items-center gap-2.5 shrink-0">
                <button
                  type="button"
                  onClick={async () => {
                    const bytes = await buildAllocationReportBytes(analysis, summary);
                    const blob = new Blob([bytes.buffer as ArrayBuffer], {
                      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    });
                    const baseName = workbookData.fileName.replace(/\.[^/.]+$/, '');
                    triggerDownloadBlob(
                      blob,
                      `${baseName}_Laporan_Terperinci_PIC_Pendaftar.xlsx`
                    );
                  }}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-teal-200 bg-teal-50/70 px-3.5 py-2 text-xs font-semibold text-teal-800 transition-colors hover:bg-teal-100/70 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Laporan Terperinci (.xlsx)</span>
                </button>
                <button
                  type="button"
                  onClick={() => hiddenFileInputRef.current?.click()}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FolderOpen className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Tukar Fail</span>
                </button>
                <button
                  type="button"
                  onClick={handleReset}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Set Semula</span>
                </button>
              </div>
            </div>

            {errorMessage && (
              <div
                role="alert"
                className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
              >
                {errorMessage}
              </div>
            )}

            {summary.totalRecords === 0 && (
              <div
                role="alert"
                className="flex items-center gap-3 rounded-lg border border-amber-200 bg-amber-50 px-4 py-3 text-sm text-amber-900"
              >
                <AlertTriangle className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
                <span>
                  Tiada baris data ditemui selepas baris tajuk ({config.headerRowNumber}). Sila semak pilihan helaian atau nombor baris tajuk.
                </span>
              </div>
            )}

            {summary.blankPicRecords > 0 && (
              <div className="flex items-center gap-3 rounded-lg border border-amber-200 bg-amber-50/70 px-4 py-3 text-sm text-amber-900">
                <AlertTriangle className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
                <span>
                  Terdapat <strong className="font-mono tabular-nums">{summary.blankPicRecords}</strong> rekod dengan Kolum {activePicColumnLetter} kosong. Rekod tersebut dikumpulkan di bawah <span className="font-mono font-medium">Tiada_PIC</span>.
                </span>
              </div>
            )}

            {/* 4-Column Summary Metric Strip */}
            <div className="grid grid-cols-2 divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white sm:grid-cols-4 sm:divide-x sm:divide-y-0">
              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Jumlah Rekod Data</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.totalRecords.toLocaleString('ms-MY')}
                </p>
              </div>

              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Bilangan PIC Unik</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.totalPics.toLocaleString('ms-MY')}
                </p>
              </div>

              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Fail Excel Dijana (.xlsx)</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-teal-700">
                  {summary.totalFiles.toLocaleString('ms-MY')}
                </p>
              </div>

              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">
                  PIC Melebihi {config.maxRecordsPerFile} Rekod
                </p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.picsOverLimit.toLocaleString('ms-MY')}
                </p>
              </div>
            </div>

            {/* Configuration Toolbar */}
            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4 space-y-4">
              {/* Split Strategy Selector */}
              <div className="border-b border-slate-100 pb-4">
                <p className="mb-2 text-xs font-semibold text-slate-700">
                  Kaedah Pembahagian Data
                </p>
                <div className="inline-flex flex-wrap items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
                  <button
                    type="button"
                    onClick={() =>
                      setConfig((prev) => ({ ...prev, splitStrategy: 'pendaftar-grouping' }))
                    }
                    className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      config.splitStrategy === 'pendaftar-grouping'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Kumpulan Pendaftar (Don, Nawal, Zarif + Agih Liza)
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setConfig((prev) => ({ ...prev, splitStrategy: 'by-pic-column' }))
                    }
                    className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      config.splitStrategy === 'by-pic-column'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Ikut Nama PIC Sedia Ada (Kolum {activePicColumnLetter})
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setConfig((prev) => {
                        let nextText = prev.individualNamesText;
                        if (nextText.trim() === '') {
                          const fromSheet = analysis
                            ? extractUniquePicsFromSheet(
                                analysis,
                                prev.picColumnIndex,
                                prev.caseInsensitivePic
                              )
                            : [];
                          nextText =
                            fromSheet.length > 0
                              ? fromSheet.join('\n')
                              : [
                                  'Ashwina',
                                  'Rafidah',
                                  'Zihan',
                                  'Nasir',
                                  'Atiqah',
                                  'Haslyn',
                                  'Liza',
                                ].join('\n');
                        }
                        return {
                          ...prev,
                          splitStrategy: 'equal-individuals',
                          individualNamesText: nextText,
                        };
                      })
                    }
                    className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      config.splitStrategy === 'equal-individuals'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Agih Sama Banyak Kepada Senarai Individu (Had {config.maxRecordsPerFile}/fail)
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setConfig((prev) => ({ ...prev, splitStrategy: 'sequential-batches' }))
                    }
                    className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      config.splitStrategy === 'sequential-batches'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Pecah Terus Ikut Had {config.maxRecordsPerFile} (Tanpa Nama PIC)
                  </button>
                </div>
              </div>

              {(config.splitStrategy === 'pendaftar-grouping' ||
                config.splitStrategy === 'equal-individuals' ||
                config.splitStrategy === 'by-pic-column') && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <p className="text-xs font-semibold text-slate-900">
                        Pemetaan Kumpulan PIC kepada Pendaftar &amp; Agihan Sama Rata
                      </p>
                      <p className="text-xs text-slate-500">
                        Rekod dari Kolum {activePicColumnLetter} dikumpulkan ikut Pendaftar, manakala rekod di bahagian agihan dibahagi sama rata kepada semua Pendaftar.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setConfig((prev) => ({
                          ...prev,
                          pendaftarRules: DEFAULT_PENDAFTAR_RULES,
                          pendaftarSplitNamesText: DEFAULT_PENDAFTAR_SPLIT_NAMES,
                          pendaftarSplitFileCount: DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT,
                          pendaftarTargetColumnIndex: COL_INDEX_V,
                          writePendaftarToTargetColumn: true,
                        }))
                      }
                      className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      Tetapan Asal (Don, Nawal, Zarif)
                    </button>
                  </div>

                  <div className="grid grid-cols-1 gap-2.5 md:grid-cols-3">
                    {config.pendaftarRules.map((rule, ruleIdx) => (
                      <div
                        key={rule.id}
                        className="rounded-lg border border-slate-200 bg-white p-3 space-y-2"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <label
                            htmlFor={`pendaftar-name-${rule.id}`}
                            className="text-[11px] font-semibold text-slate-600"
                          >
                            Nama Pendaftar #{ruleIdx + 1}
                          </label>
                          {config.pendaftarRules.length > 1 && (
                            <button
                              type="button"
                              onClick={() =>
                                setConfig((prev) => ({
                                  ...prev,
                                  pendaftarRules: prev.pendaftarRules.filter(
                                    (r) => r.id !== rule.id
                                  ),
                                }))
                              }
                              className="text-[11px] text-slate-400 hover:text-red-600 cursor-pointer"
                            >
                              Buang
                            </button>
                          )}
                        </div>
                        <input
                          id={`pendaftar-name-${rule.id}`}
                          type="text"
                          value={rule.pendaftarName}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              pendaftarRules: prev.pendaftarRules.map((r) =>
                                r.id === rule.id
                                  ? { ...r, pendaftarName: e.target.value }
                                  : r
                              ),
                            }))
                          }
                          placeholder="Nama Pendaftar"
                          className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-sm font-semibold text-slate-900 focus:border-teal-600 focus:outline-none"
                        />
                        <div>
                          <label
                            htmlFor={`pendaftar-members-${rule.id}`}
                            className="block text-[11px] font-medium text-slate-500"
                          >
                            Nama PIC di bawah Pendaftar ini (pisah dengan koma):
                          </label>
                          <input
                            id={`pendaftar-members-${rule.id}`}
                            type="text"
                            value={rule.memberNamesText}
                            onChange={(e) =>
                              setConfig((prev) => ({
                                ...prev,
                                pendaftarRules: prev.pendaftarRules.map((r) =>
                                  r.id === rule.id
                                    ? { ...r, memberNamesText: e.target.value }
                                    : r
                                ),
                              }))
                            }
                            placeholder="Contoh: Ashwina, Rafidah"
                            className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
                          />
                        </div>
                      </div>
                    ))}
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-4 border-t border-slate-200 pt-3">
                    <div className="flex flex-wrap items-center gap-4">
                      <div className="flex items-center gap-2">
                        <label
                          htmlFor="pendaftar-split-names"
                          className="text-xs font-medium text-slate-700 whitespace-nowrap"
                        >
                          Bahagi sama rata kepada semua Pendaftar:
                        </label>
                        <input
                          id="pendaftar-split-names"
                          type="text"
                          value={config.pendaftarSplitNamesText}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              pendaftarSplitNamesText: e.target.value,
                            }))
                          }
                          placeholder="Liza"
                          className="min-h-[34px] w-28 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                        />
                      </div>

                      <div className="flex items-center gap-2">
                        <label
                          htmlFor="pendaftar-split-files"
                          className="text-xs font-medium text-slate-700 whitespace-nowrap"
                        >
                          Bilangan fail agihan (Liza):
                        </label>
                        <input
                          id="pendaftar-split-files"
                          type="number"
                          min={0}
                          max={500}
                          value={config.pendaftarSplitFileCount}
                          onChange={(e) => {
                            const val = parseInt(e.target.value, 10);
                            setConfig((prev) => ({
                              ...prev,
                              pendaftarSplitFileCount: Number.isNaN(val) || val < 0 ? 0 : val,
                            }));
                          }}
                          title="Tetapkan 48 fail supaya dibahagi tepat 16 fail seorang (0 = ikut had rekod/fail biasa)"
                          className="min-h-[34px] w-20 rounded-lg border border-slate-300 bg-white px-2.5 py-1 font-mono text-xs tabular-nums font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                        />
                      </div>

                      <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={config.writePendaftarToTargetColumn}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              writePendaftarToTargetColumn: e.target.checked,
                            }))
                          }
                          className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                        />
                        <span>Masukkan nama Pendaftar terus ke</span>
                      </label>

                      <select
                        aria-label="Kolum sasaran nama Pendaftar"
                        value={config.pendaftarTargetColumnIndex}
                        disabled={!config.writePendaftarToTargetColumn}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            pendaftarTargetColumnIndex: Number(e.target.value),
                          }))
                        }
                        className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none disabled:opacity-50"
                      >
                        {COLUMN_LETTERS_A_TO_V.map((letter, idx) => (
                          <option key={letter} value={idx}>
                            Kolum {letter} — {analysis.columnHeaders[idx]}
                          </option>
                        ))}
                      </select>
                    </div>

                    <button
                      type="button"
                      onClick={() =>
                        setConfig((prev) => ({
                          ...prev,
                          pendaftarRules: [
                            ...prev.pendaftarRules,
                            {
                              id: `p_${Date.now()}`,
                              pendaftarName: `Pendaftar ${prev.pendaftarRules.length + 1}`,
                              memberNamesText: '',
                            },
                          ],
                        }))
                      }
                      className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      + Tambah Pendaftar
                    </button>
                  </div>
                </div>
              )}

              {config.splitStrategy === 'equal-individuals' && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <label
                      htmlFor="individual-names-input"
                      className="text-xs font-semibold text-slate-800"
                    >
                      Senarai Nama Individu (satu nama setiap baris, atau pisahkan dengan koma)
                    </label>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          const names = extractUniquePicsFromSheet(
                            analysis,
                            config.picColumnIndex,
                            config.caseInsensitivePic
                          );
                          setConfig((prev) => ({
                            ...prev,
                            individualNamesText: names.join('\n'),
                          }));
                        }}
                        className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        Ambil Nama Dari Kolum {activePicColumnLetter}
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setConfig((prev) => ({
                            ...prev,
                            individualNamesText: [
                              'Ashwina',
                              'Rafidah',
                              'Zihan',
                              'Nasir',
                              'Atiqah',
                              'Haslyn',
                              'Liza',
                            ].join('\n'),
                          }))
                        }
                        className="rounded border border-teal-300 bg-teal-50 px-2.5 py-1 text-xs font-semibold text-teal-800 hover:bg-teal-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        Isi 7 PIC (Ashwina–Liza)
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setConfig((prev) => ({
                            ...prev,
                            individualNamesText: [
                              'Ahmad Faiz',
                              'Siti Nurhaliza',
                              'Muhammad Hafiz',
                              'Nurul Aisyah',
                              'Tan Wei Ming',
                              'Priya Nair',
                              'Hafizuddin',
                              'Farah Nadia',
                              'Daniel Lim',
                              'Ainul Mardhiah',
                            ].join('\n'),
                          }))
                        }
                        className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        Isi Contoh 10 Nama
                      </button>
                      {config.individualNamesText.trim() !== '' && (
                        <button
                          type="button"
                          onClick={() =>
                            setConfig((prev) => ({ ...prev, individualNamesText: '' }))
                          }
                          className="rounded border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-500 hover:text-slate-800 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          Kosongkan
                        </button>
                      )}
                    </div>
                  </div>

                  <textarea
                    id="individual-names-input"
                    rows={3}
                    value={config.individualNamesText}
                    onChange={(e) =>
                      setConfig((prev) => ({
                        ...prev,
                        individualNamesText: e.target.value,
                      }))
                    }
                    placeholder={'Contoh:\nAhmad Faiz\nSiti Nurhaliza\nMuhammad Hafiz'}
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                  />

                  <div className="flex flex-wrap items-center justify-between gap-4">
                    <div className="flex flex-wrap items-center gap-4">
                      <div className="flex items-center gap-2">
                        <label
                          htmlFor="equal-method-select"
                          className="text-xs font-medium text-slate-600 whitespace-nowrap"
                        >
                          Cara Agihan Sama Banyak:
                        </label>
                        <select
                          id="equal-method-select"
                          value={config.equalDistributionMethod}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              equalDistributionMethod: e.target.value as EqualDistributionMethod,
                            }))
                          }
                          className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                        >
                          <option value="blocks-of-50">
                            Pecah blok {config.maxRecordsPerFile} dahulu, agih fail sama banyak
                          </option>
                          <option value="equal-records">
                            Agih jumlah rekod sama rata dahulu, kemudian pecah {config.maxRecordsPerFile}
                          </option>
                        </select>
                      </div>

                      <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={config.writeAssignedNameToPicColumn}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              writeAssignedNameToPicColumn: e.target.checked,
                            }))
                          }
                          className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                        />
                        <span>Tulis nama individu ke dalam Kolum {activePicColumnLetter} setiap fail</span>
                      </label>
                    </div>

                    <span className="font-mono text-xs tabular-nums text-slate-600">
                      {(() => {
                        const names = parseIndividualNames(config.individualNamesText);
                        if (names.length === 0) {
                          return 'Masukkan sekurang-kurangnya 1 nama individu';
                        }
                        const avgFiles = (
                          Math.ceil(analysis.dataRows.length / Math.max(1, config.maxRecordsPerFile)) /
                          names.length
                        ).toFixed(1);
                        return `${names.length} individu · ~${avgFiles} fail seorang`;
                      })()}
                    </span>
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
                <div>
                  <label
                    htmlFor="sheet-select"
                    className="block text-xs font-medium text-slate-600"
                  >
                    Helaian (Sheet)
                  </label>
                  <select
                    id="sheet-select"
                    value={selectedSheet}
                    onChange={(e) => {
                      const nextSheet = e.target.value;
                      setSelectedSheet(nextSheet);
                      if (workbookData) {
                        try {
                          const nextAnalysis = analyzeSheet(
                            workbookData.workbook,
                            nextSheet,
                            config.headerRowNumber
                          );
                          const detected = detectPendaftarPicColumnIndex(
                            nextAnalysis,
                            config.picColumnIndex,
                            config.pendaftarRules,
                            config.pendaftarSplitNamesText
                          );
                          if (detected.found) {
                            setConfig((prev) => ({
                              ...prev,
                              picColumnIndex: detected.columnIndex,
                              splitStrategy: 'pendaftar-grouping',
                            }));
                          }
                        } catch {
                          // Ignore sheet parse fallback
                        }
                      }
                    }}
                    className="mt-1.5 w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                  >
                    {workbookData.sheetNames.map((name) => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label
                    htmlFor="pic-col-select"
                    className="block text-xs font-medium text-slate-600"
                  >
                    Kolum Nama PIC (Asal: Kolum S)
                  </label>
                  <select
                    id="pic-col-select"
                    value={config.picColumnIndex}
                    onChange={(e) =>
                      setConfig((prev) => ({
                        ...prev,
                        picColumnIndex: Number(e.target.value),
                      }))
                    }
                    className="mt-1.5 w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                  >
                    {COLUMN_LETTERS_A_TO_V.map((letter, idx) => (
                      <option key={letter} value={idx}>
                        Kolum {letter} — {analysis.columnHeaders[idx]}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label
                    htmlFor="max-records-input"
                    className="block text-xs font-medium text-slate-600"
                  >
                    Had Rekod Setiap Fail
                  </label>
                  <input
                    id="max-records-input"
                    type="number"
                    min={1}
                    max={50000}
                    value={config.maxRecordsPerFile}
                    onChange={(e) => {
                      const val = parseInt(e.target.value, 10);
                      setConfig((prev) => ({
                        ...prev,
                        maxRecordsPerFile: Number.isNaN(val) || val < 1 ? 1 : val,
                      }));
                    }}
                    className="mt-1.5 w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-teal-600 focus:outline-none"
                  />
                </div>

                <div>
                  <label
                    htmlFor="header-row-input"
                    className="block text-xs font-medium text-slate-600"
                  >
                    Baris Tajuk (Header)
                  </label>
                  <input
                    id="header-row-input"
                    type="number"
                    min={1}
                    max={20}
                    value={config.headerRowNumber}
                    onChange={(e) => {
                      const val = parseInt(e.target.value, 10);
                      const nextHeaderRow = Number.isNaN(val) || val < 1 ? 1 : val;
                      let detectedUpdate: {
                        picColumnIndex?: number;
                        splitStrategy?: 'pendaftar-grouping';
                      } = {};
                      if (workbookData && selectedSheet) {
                        try {
                          const nextAnalysis = analyzeSheet(
                            workbookData.workbook,
                            selectedSheet,
                            nextHeaderRow
                          );
                          const detected = detectPendaftarPicColumnIndex(
                            nextAnalysis,
                            config.picColumnIndex,
                            config.pendaftarRules,
                            config.pendaftarSplitNamesText
                          );
                          if (detected.found) {
                            detectedUpdate = {
                              picColumnIndex: detected.columnIndex,
                              splitStrategy: 'pendaftar-grouping',
                            };
                          }
                        } catch {
                          // Ignore sheet parse fallback
                        }
                      }
                      setConfig((prev) => ({
                        ...prev,
                        headerRowNumber: nextHeaderRow,
                        ...detectedUpdate,
                      }));
                    }}
                    className="mt-1.5 w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-teal-600 focus:outline-none"
                  />
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-4 border-t border-slate-100 pt-3.5">
                <div className="flex flex-wrap items-center gap-5">
                  <div className="flex items-center gap-2">
                    <label
                      htmlFor="file-naming-select"
                      className="text-xs font-medium text-slate-600 whitespace-nowrap"
                    >
                      Label Fail Output:
                    </label>
                    <select
                      id="file-naming-select"
                      value={config.fileNamingMode}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          fileNamingMode: e.target.value as FileNamingMode,
                        }))
                      }
                      className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    >
                      <option value="sequential-prefix">
                        {config.fileLabelPrefix || 'KPPU'}1 hingga {config.fileLabelPrefix || 'KPPU'}
                        {Math.max(1, summary.totalFiles)}
                      </option>
                      <option value="prefix-with-pic">
                        {config.fileLabelPrefix || 'KPPU'}1_NamaPIC.xlsx
                      </option>
                      <option value="pic-default">
                        NamaPIC_Fail_1.xlsx (Asal)
                      </option>
                    </select>
                  </div>

                  {config.fileNamingMode !== 'pic-default' && (
                    <div className="flex items-center gap-2">
                      <label
                        htmlFor="file-prefix-input"
                        className="text-xs font-medium text-slate-600 whitespace-nowrap"
                      >
                        Awalan:
                      </label>
                      <input
                        id="file-prefix-input"
                        type="text"
                        value={config.fileLabelPrefix}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            fileLabelPrefix: e.target.value,
                          }))
                        }
                        placeholder="KPPU"
                        className="min-h-[34px] w-24 rounded-lg border border-slate-300 bg-white px-2.5 py-1 font-mono text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                      />
                    </div>
                  )}

                  <div className="flex items-center gap-2">
                    <label
                      htmlFor="zip-structure-select"
                      className="text-xs font-medium text-slate-600 whitespace-nowrap"
                    >
                      Susunan dalam ZIP:
                    </label>
                    <select
                      id="zip-structure-select"
                      value={config.zipStructureMode}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          zipStructureMode: e.target.value as ZipStructureMode,
                        }))
                      }
                      className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    >
                      <option value="pic-zips">
                        {config.splitStrategy === 'pendaftar-grouping'
                          ? 'ZIP ikut Pendaftar + Folder PIC & Laporan (cth: Don.zip → Ashawina/KPPU1.xlsx)'
                          : 'ZIP berasingan ikut nama PIC (cth: Ahmad_Faiz.zip)'}
                      </option>
                      <option value="pic-folders">
                        {config.splitStrategy === 'pendaftar-grouping'
                          ? 'Folder ikut Pendaftar + PIC (cth: Don/Ashawina/KPPU1.xlsx)'
                          : 'Folder ikut nama PIC (cth: Ahmad_Faiz/*.xlsx)'}
                      </option>
                      <option value="flat">Semua fail .xlsx &amp; Laporan Pendaftar di root ZIP</option>
                    </select>
                  </div>

                  {config.splitStrategy === 'by-pic-column' && (
                    <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={config.caseInsensitivePic}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            caseInsensitivePic: e.target.checked,
                          }))
                        }
                        className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                      />
                      <span>Abaikan huruf besar/kecil pada nama PIC</span>
                    </label>
                  )}

                  <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.includeAllocationReport}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          includeAllocationReport: e.target.checked,
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Sertakan Laporan Terperinci (PIC &amp; Pendaftar) dalam ZIP</span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.stripLeadingZerosColM}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          stripLeadingZerosColM: e.target.checked,
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Buang &apos;0&apos; di hadapan Kolum M (cth: 0005441 → 5441)</span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.extractSeksyenColNToO}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          extractSeksyenColNToO: e.target.checked,
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Padam &apos;Seksyen ...&apos; di Kolum N &amp; isi ke Kolum O jika kosong (HURUF BESAR)</span>
                  </label>

                  <div className="flex flex-wrap items-center gap-2.5">
                    <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={config.standardizeMPColumns}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            standardizeMPColumns: e.target.checked,
                          }))
                        }
                        className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                      />
                      <span>Seragamkan Kolum M–P (HURUF BESAR, Font &amp; Saiz):</span>
                    </label>
                    {config.standardizeMPColumns && (
                      <>
                        <select
                          aria-label="Font Kolum M hingga P"
                          value={config.mpFontName}
                          onChange={(e) =>
                            setConfig((prev) => ({ ...prev, mpFontName: e.target.value }))
                          }
                          className="min-h-[32px] rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                        >
                          <option value="Calibri">Calibri</option>
                          <option value="Arial">Arial</option>
                          <option value="Times New Roman">Times New Roman</option>
                          <option value="Tahoma">Tahoma</option>
                          <option value="Verdana">Verdana</option>
                        </select>
                        <select
                          aria-label="Saiz Font Kolum M hingga P"
                          value={config.mpFontSize}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              mpFontSize: Number(e.target.value) || 11,
                            }))
                          }
                          className="min-h-[32px] rounded-lg border border-slate-300 bg-white px-2 py-1 font-mono text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                        >
                          <option value={9}>9 pt</option>
                          <option value={10}>10 pt</option>
                          <option value={11}>11 pt</option>
                          <option value={12}>12 pt</option>
                          <option value={14}>14 pt</option>
                        </select>
                      </>
                    )}
                  </div>
                </div>

                <span className="font-mono text-xs text-slate-500">
                  Julat: Kolum A–V · Format, warna, border &amp; lebar asal dikekalkan
                </span>
              </div>
            </div>

            {/* ZIP Progress Banner */}
            {zipProgress?.active && (
              <div className="rounded-xl border border-teal-200 bg-teal-50/70 px-5 py-4">
                <div className="flex items-center justify-between text-xs font-medium text-teal-900">
                  <span>
                    Menjana fail Excel ke dalam arkib ZIP: {zipProgress.currentFile}
                  </span>
                  <span className="font-mono tabular-nums">
                    {zipProgress.completed} / {zipProgress.total}
                  </span>
                </div>
                <progress
                  value={zipProgress.completed}
                  max={Math.max(1, zipProgress.total)}
                  className="mt-2 h-2 w-full overflow-hidden rounded-full [&::-webkit-progress-bar]:bg-teal-100 [&::-webkit-progress-value]:bg-teal-700 [&::-moz-progress-bar]:bg-teal-700"
                />
              </div>
            )}

            {/* Segmented Tab & Filter Controls */}
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
                <button
                  type="button"
                  onClick={() => setActiveTab('summary')}
                  className={`rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    activeTab === 'summary'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Ringkasan PIC &amp; Pecahan Fail ({summary.totalPics})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('bil-log')}
                  className={`rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    activeTab === 'bil-log'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Rekod Bil Setiap PIC
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('preview')}
                  className={`rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    activeTab === 'preview'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Pratonton Jadual A–V
                </button>
              </div>

              {activeTab === 'summary' && (
                <div className="flex flex-wrap items-center gap-3">
                  <div className="relative">
                    <Search
                      className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
                      aria-hidden="true"
                    />
                    <input
                      type="search"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Cari nama PIC..."
                      aria-label="Cari nama PIC"
                      className="min-h-[38px] w-56 rounded-lg border border-slate-300 bg-white pl-9 pr-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
                    <button
                      type="button"
                      onClick={() => setFilterMode('all')}
                      className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        filterMode === 'all'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Semua
                    </button>
                    <button
                      type="button"
                      onClick={() => setFilterMode('over')}
                      className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        filterMode === 'over'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      &gt; {config.maxRecordsPerFile} Rekod
                    </button>
                    <button
                      type="button"
                      onClick={() => setFilterMode('within')}
                      className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        filterMode === 'within'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      &le; {config.maxRecordsPerFile} Rekod
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Active View Content */}
            {activeTab === 'summary' ? (
              <PicBreakdownTable
                groups={filteredGroups}
                analysis={analysis}
                maxRecordsPerFile={config.maxRecordsPerFile}
                transformOptions={{
                  stripLeadingZerosColM: config.stripLeadingZerosColM,
                  extractSeksyenColNToO: config.extractSeksyenColNToO,
                  standardizeMPColumns: config.standardizeMPColumns,
                  mpFontName: config.mpFontName,
                  mpFontSize: config.mpFontSize,
                }}
                onPreviewChunk={handlePreviewChunk}
              />
            ) : activeTab === 'bil-log' ? (
              <BilLogView
                analysis={analysis}
                summary={summary}
                sourceFileName={workbookData.fileName}
                transformOptions={{
                  stripLeadingZerosColM: config.stripLeadingZerosColM,
                  extractSeksyenColNToO: config.extractSeksyenColNToO,
                  standardizeMPColumns: config.standardizeMPColumns,
                  mpFontName: config.mpFontName,
                  mpFontSize: config.mpFontSize,
                }}
                onPreviewChunk={handlePreviewChunk}
              />
            ) : (
              <DataPreviewTable
                analysis={analysis}
                groups={summary.groups}
                selectedPicKey={selectedPicKey}
                selectedChunkId={selectedChunkId}
                picColumnIndex={config.picColumnIndex}
                transformOptions={{
                  stripLeadingZerosColM: config.stripLeadingZerosColM,
                  extractSeksyenColNToO: config.extractSeksyenColNToO,
                  standardizeMPColumns: config.standardizeMPColumns,
                  mpFontName: config.mpFontName,
                  mpFontSize: config.mpFontSize,
                }}
                onSelectPic={setSelectedPicKey}
                onSelectChunk={setSelectedChunkId}
              />
            )}
          </div>
        )}
      </main>
    </div>
  );
}
