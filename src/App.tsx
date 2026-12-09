import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  FileSpreadsheet,
  FolderOpen,
  RotateCcw,
  Search,
} from 'lucide-react';
import {
  COL_INDEX_S,
  COL_INDEX_V,
  COLUMN_LETTERS_A_TO_V,
  DEFAULT_MAX_RECORDS_PER_FILE,
  DEFAULT_PENDAFTAR_RULES,
  DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT,
  DEFAULT_PENDAFTAR_SPLIT_NAMES,
  DEFAULT_ROW_TRANSFORM_OPTIONS,
  DataSourceMode,
  EqualDistributionMethod,
  FileNamingMode,
  SplitConfig,
  WorkbookData,
  ZipStructureMode,
  analyzeSheet,
  buildAllocationReportBytes,
  detectPicColumn,
  generateAllZipBlob,
  groupAndSplitRecords,
  readExcelFile,
  triggerDownloadBlob,
} from './utils/excelSplitter';
import { createSampleWorkbookFile } from './utils/sampleExcel';
import { UploadStage } from './components/UploadStage';
import { AllocationSummaryView } from './components/AllocationSummaryView';
import { BilLogView } from './components/BilLogView';
import { DataPreviewTable } from './components/DataPreviewTable';

type WorkspaceTab = 'summary' | 'bil-log' | 'preview';
type PicFilterMode = 'all' | 'over' | 'within';

const DEFAULT_CONFIG: SplitConfig = {
  headerRowNumber: 1,
  picColumnIndex: COL_INDEX_S,
  pendaftarTargetColumnIndex: COL_INDEX_V,
  maxRecordsPerFile: DEFAULT_MAX_RECORDS_PER_FILE,
  dataSourceMode: 'auto-distribute',
  equalDistributionMethod: 'equal-records',
  customTeamNamesText: '',
  writePicToSourceColumn: true,
  writePendaftarToTargetColumn: true,
  caseInsensitivePic: true,
  pendaftarRules: DEFAULT_PENDAFTAR_RULES,
  pendaftarSplitNamesText: DEFAULT_PENDAFTAR_SPLIT_NAMES,
  pendaftarSplitFileCount: DEFAULT_PENDAFTAR_SPLIT_FILE_COUNT,
  fileNamingMode: 'sequential-prefix',
  fileLabelPrefix: 'KPPU',
  zipStructureMode: 'pendaftar-zips',
  includeAllocationReport: true,
  transformOptions: DEFAULT_ROW_TRANSFORM_OPTIONS,
};

export default function App() {
  const hiddenFileInputRef = useRef<HTMLInputElement | null>(null);

  const [workbookData, setWorkbookData] = useState<WorkbookData | null>(null);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const [config, setConfig] = useState<SplitConfig>(DEFAULT_CONFIG);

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

  const applySheetAutoDetect = (
    nextWorkbook: WorkbookData['workbook'],
    sheetName: string,
    headerRow: number,
    prevConfig: SplitConfig
  ): Partial<SplitConfig> => {
    try {
      const sheetAnalysis = analyzeSheet(nextWorkbook, sheetName, headerRow);
      const detected = detectPicColumn(
        sheetAnalysis,
        prevConfig.picColumnIndex,
        prevConfig.pendaftarRules,
        prevConfig.pendaftarSplitNamesText
      );
      return {
        picColumnIndex: detected.columnIndex,
        dataSourceMode: detected.foundTeamNames ? 'from-column' : 'auto-distribute',
      };
    } catch {
      return {};
    }
  };

  const handleLoadFile = async (file: File) => {
    setIsLoadingFile(true);
    setErrorMessage(null);
    try {
      const data = await readExcelFile(file);
      const firstSheet = data.sheetNames[0];
      const detectedPatch = applySheetAutoDetect(
        data.workbook,
        firstSheet,
        config.headerRowNumber,
        { ...config, picColumnIndex: COL_INDEX_S }
      );
      setWorkbookData(data);
      setSelectedSheet(firstSheet);
      setConfig((prev) => ({
        ...prev,
        ...detectedPatch,
      }));
      setActiveTab('summary');
      setSearchQuery('');
      setFilterMode('all');
      setSelectedPicKey('');
      setSelectedChunkId('');
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Fail Excel tidak dapat dibaca. Sila pastikan format fail adalah sah (.xlsx, .xls, atau .csv).'
      );
    } finally {
      setIsLoadingFile(false);
    }
  };

  const handleLoadSample = async (withPicColumn: boolean) => {
    const sampleFile = await createSampleWorkbookFile(withPicColumn);
    await handleLoadFile(sampleFile);
  };

  const handleDownloadSample = async () => {
    const sampleFile = await createSampleWorkbookFile(true);
    triggerDownloadBlob(sampleFile, sampleFile.name);
  };

  const handleReset = () => {
    setWorkbookData(null);
    setSelectedSheet('');
    setConfig(DEFAULT_CONFIG);
    setActiveTab('summary');
    setSearchQuery('');
    setFilterMode('all');
    setSelectedPicKey('');
    setSelectedChunkId('');
    setErrorMessage(null);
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

  const handleDownloadReport = async () => {
    if (!analysis || !summary || !workbookData) return;
    const bytes = await buildAllocationReportBytes(analysis, summary);
    const blob = new Blob([bytes.buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const baseName = workbookData.fileName.replace(/\.[^/.]+$/, '');
    triggerDownloadBlob(blob, `${baseName}_Laporan_Terperinci_PIC_Pendaftar.xlsx`);
  };

  const handleDownloadAllZip = async () => {
    if (!analysis || !summary || summary.totalFiles === 0) return;

    setZipProgress({
      active: true,
      completed: 0,
      total:
        summary.totalFiles +
        (config.includeAllocationReport ? 1 + summary.pendaftarRows.length : 0),
      currentFile: '',
    });

    try {
      const zipBlob = await generateAllZipBlob(
        analysis,
        summary,
        config.zipStructureMode,
        config.includeAllocationReport,
        (completed, total, currentFile) => {
          setZipProgress({ active: true, completed, total, currentFile });
        },
        config.transformOptions
      );

      const baseName = (workbookData?.fileName || 'Rekod_PIC').replace(/\.[^/.]+$/, '');
      triggerDownloadBlob(zipBlob, `${baseName}_Pecahan_KPPU.zip`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Ralat berlaku semasa menjana arkib ZIP.'
      );
    } finally {
      setZipProgress(null);
    }
  };

  const activePicColumnLetter = COLUMN_LETTERS_A_TO_V[config.picColumnIndex] || 'S';

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <input
        ref={hiddenFileInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
        className="sr-only"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleLoadFile(file);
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
                  ? 'text-slate-900 underline decoration-teal-700 decoration-2 underline-offset-8'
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
                  ? 'text-slate-900 underline decoration-teal-700 decoration-2 underline-offset-8 cursor-pointer'
                  : 'hover:text-slate-900 cursor-pointer'
              }`}
            >
              Ringkasan Pendaftar
            </button>
            <button
              type="button"
              disabled={!workbookData}
              onClick={() => setActiveTab('bil-log')}
              className={`transition-colors whitespace-nowrap shrink-0 ${
                !workbookData
                  ? 'cursor-not-allowed text-slate-300'
                  : activeTab === 'bil-log'
                  ? 'text-slate-900 underline decoration-teal-700 decoration-2 underline-offset-8 cursor-pointer'
                  : 'hover:text-slate-900 cursor-pointer'
              }`}
            >
              Rekod Bil
            </button>
            <button
              type="button"
              disabled={!workbookData}
              onClick={() => setActiveTab('preview')}
              className={`transition-colors whitespace-nowrap shrink-0 ${
                !workbookData
                  ? 'cursor-not-allowed text-slate-300'
                  : activeTab === 'preview'
                  ? 'text-slate-900 underline decoration-teal-700 decoration-2 underline-offset-8 cursor-pointer'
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
            {/* Context Bar */}
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-5">
              <div className="flex min-w-0 items-center gap-3">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-teal-700">
                  <FileSpreadsheet className="h-5 w-5" aria-hidden="true" />
                </div>
                <div className="min-w-0">
                  <h1 className="truncate font-display text-xl font-bold text-slate-900">
                    {workbookData.fileName}
                  </h1>
                  <p className="mt-0.5 text-xs text-slate-500">
                    Helaian: {analysis.sheetName} · Baris Tajuk: {config.headerRowNumber} · Kolum
                    PIC: {activePicColumnLetter} · Had: {config.maxRecordsPerFile} rekod/fail
                  </p>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2.5 shrink-0">
                <button
                  type="button"
                  onClick={handleDownloadReport}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-teal-300 bg-teal-50/70 px-3.5 py-2 text-xs font-semibold text-teal-900 transition-colors hover:bg-teal-100/70 whitespace-nowrap shrink-0 cursor-pointer"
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
                  Tiada baris data ditemui selepas baris tajuk ({config.headerRowNumber}). Sila semak
                  helaian atau nombor baris tajuk.
                </span>
              </div>
            )}

            {config.dataSourceMode === 'from-column' && summary.blankPicRecords > 0 && (
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-200 bg-amber-50/70 px-4 py-3 text-sm text-amber-900">
                <div className="flex items-center gap-2.5">
                  <AlertTriangle className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
                  <span>
                    Terdapat{' '}
                    <strong className="font-mono tabular-nums">{summary.blankPicRecords}</strong>{' '}
                    rekod dengan Kolum {activePicColumnLetter} kosong. Jika fail belum diagih PIC,
                    gunakan mod Agih Automatik ke 7 PIC.
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    setConfig((prev) => ({ ...prev, dataSourceMode: 'auto-distribute' }))
                  }
                  className="rounded border border-amber-300 bg-white px-3 py-1 text-xs font-semibold text-amber-900 hover:bg-amber-100/60 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  Tukar ke Agih Automatik 7 PIC
                </button>
              </div>
            )}

            {/* 4-Column Metric Strip */}
            <div className="grid grid-cols-2 divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white sm:grid-cols-4 sm:divide-x sm:divide-y-0">
              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Jumlah Rekod Data</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.totalRecords.toLocaleString('ms-MY')}
                </p>
              </div>
              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Fail Output Dijana</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-teal-700">
                  {summary.totalFiles.toLocaleString('ms-MY')}
                </p>
              </div>
              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Jumlah Pendaftar</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.pendaftarRows.length.toLocaleString('ms-MY')}
                </p>
              </div>
              <div className="px-5 py-4">
                <p className="text-xs font-medium text-slate-500">Bilangan PIC Terlibat</p>
                <p className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
                  {summary.totalPics.toLocaleString('ms-MY')}
                </p>
              </div>
            </div>

            {/* Single-Elevation Configuration Panel with Hairline Dividers */}
            <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white">
              {/* Row 1: Data Source Mode */}
              <div className="px-5 py-4">
                <div className="flex flex-wrap items-center justify-between gap-4">
                  <div>
                    <h2 className="text-xs font-semibold text-slate-900">
                      1. Sumber Nama PIC Data
                    </h2>
                    <p className="mt-0.5 text-xs text-slate-500">
                      Pilih sama ada fail sudah mempunyai nama PIC atau perlu diagih automatik
                      kepada pasukan PIC.
                    </p>
                  </div>

                  <div className="inline-flex flex-wrap items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1">
                    <button
                      type="button"
                      onClick={() =>
                        setConfig((prev) => ({
                          ...prev,
                          dataSourceMode: 'from-column' as DataSourceMode,
                        }))
                      }
                      className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        config.dataSourceMode === 'from-column'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Ikut Nama PIC di Kolum {activePicColumnLetter}
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setConfig((prev) => ({
                          ...prev,
                          dataSourceMode: 'auto-distribute' as DataSourceMode,
                        }))
                      }
                      className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        config.dataSourceMode === 'auto-distribute'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Agih Automatik kepada 7 PIC (Had {config.maxRecordsPerFile}/fail)
                    </button>
                  </div>
                </div>

                {config.dataSourceMode === 'auto-distribute' && (
                  <div className="mt-4 flex flex-wrap items-center gap-5 border-t border-slate-100 pt-3.5">
                    <div className="flex items-center gap-2">
                      <label
                        htmlFor="equal-dist-method"
                        className="text-xs font-medium text-slate-600 whitespace-nowrap"
                      >
                        Kaedah Agihan:
                      </label>
                      <select
                        id="equal-dist-method"
                        value={config.equalDistributionMethod}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            equalDistributionMethod: e.target.value as EqualDistributionMethod,
                          }))
                        }
                        className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                      >
                        <option value="equal-records">
                          Agih jumlah rekod sama rata dahulu, kemudian pecah {config.maxRecordsPerFile}
                        </option>
                        <option value="blocks-of-50">
                          Pecah blok {config.maxRecordsPerFile} dahulu, agih fail sama rata
                        </option>
                      </select>
                    </div>

                    <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={config.writePicToSourceColumn}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            writePicToSourceColumn: e.target.checked,
                          }))
                        }
                        className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                      />
                      <span>Tulis nama PIC terus ke Kolum {activePicColumnLetter}</span>
                    </label>

                    <div className="flex items-center gap-2">
                      <label
                        htmlFor="custom-team-names"
                        className="text-xs font-medium text-slate-600 whitespace-nowrap"
                      >
                        Senarai PIC Tersuai (jika berbeza):
                      </label>
                      <input
                        id="custom-team-names"
                        type="text"
                        value={config.customTeamNamesText}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            customTeamNamesText: e.target.value,
                          }))
                        }
                        placeholder="Kosongkan untuk Ashawina–Liza"
                        className="min-h-[34px] w-60 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                      />
                    </div>
                  </div>
                )}
              </div>

              {/* Row 2: Pendaftar Mapping */}
              <div className="px-5 py-4 space-y-3.5">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-xs font-semibold text-slate-900">
                      2. Pemetaan Pasangan PIC kepada Pendaftar &amp; Agihan Liza
                    </h2>
                    <p className="mt-0.5 text-xs text-slate-500">
                      Turutan fail bermula daripada Ashawina hingga Liza, dan nama Pendaftar diisi
                      secara automatik ke Kolum sasaran serta laporan terperinci.
                    </p>
                  </div>

                  <div className="flex items-center gap-2">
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
                      className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      Tetapan Asal (Don, Nawal, Zarif)
                    </button>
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
                      className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      + Tambah Pendaftar
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 divide-y divide-slate-200 rounded-lg border border-slate-200 md:grid-cols-3 md:divide-x md:divide-y-0">
                  {config.pendaftarRules.map((rule, ruleIdx) => (
                    <div key={rule.id} className="p-3.5 space-y-2">
                      <div className="flex items-center justify-between gap-2">
                        <label
                          htmlFor={`pend-name-${rule.id}`}
                          className="text-[11px] font-semibold text-slate-500"
                        >
                          Pendaftar #{ruleIdx + 1}
                        </label>
                        {config.pendaftarRules.length > 1 && (
                          <button
                            type="button"
                            onClick={() =>
                              setConfig((prev) => ({
                                ...prev,
                                pendaftarRules: prev.pendaftarRules.filter((r) => r.id !== rule.id),
                              }))
                            }
                            className="text-[11px] text-slate-400 hover:text-red-600 cursor-pointer"
                          >
                            Buang
                          </button>
                        )}
                      </div>
                      <input
                        id={`pend-name-${rule.id}`}
                        type="text"
                        value={rule.pendaftarName}
                        onChange={(e) =>
                          setConfig((prev) => ({
                            ...prev,
                            pendaftarRules: prev.pendaftarRules.map((r) =>
                              r.id === rule.id ? { ...r, pendaftarName: e.target.value } : r
                            ),
                          }))
                        }
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-sm font-semibold text-slate-900 focus:border-teal-600 focus:outline-none"
                      />
                      <div>
                        <label
                          htmlFor={`pend-members-${rule.id}`}
                          className="block text-[11px] text-slate-500"
                        >
                          Pasangan PIC (pisah koma):
                        </label>
                        <input
                          id={`pend-members-${rule.id}`}
                          type="text"
                          value={rule.memberNamesText}
                          onChange={(e) =>
                            setConfig((prev) => ({
                              ...prev,
                              pendaftarRules: prev.pendaftarRules.map((r) =>
                                r.id === rule.id ? { ...r, memberNamesText: e.target.value } : r
                              ),
                            }))
                          }
                          className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
                        />
                      </div>
                    </div>
                  ))}
                </div>

                <div className="flex flex-wrap items-center gap-5 pt-1">
                  <div className="flex items-center gap-2">
                    <label
                      htmlFor="split-pool-names"
                      className="text-xs font-medium text-slate-700 whitespace-nowrap"
                    >
                      Agih sama rata antara semua Pendaftar:
                    </label>
                    <input
                      id="split-pool-names"
                      type="text"
                      value={config.pendaftarSplitNamesText}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          pendaftarSplitNamesText: e.target.value,
                        }))
                      }
                      className="min-h-[34px] w-28 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div className="flex items-center gap-2">
                    <label
                      htmlFor="split-pool-files"
                      className="text-xs font-medium text-slate-700 whitespace-nowrap"
                    >
                      Bilangan fail Liza:
                    </label>
                    <input
                      id="split-pool-files"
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
                      className="min-h-[34px] w-20 rounded-lg border border-slate-300 bg-white px-2.5 py-1 font-mono text-xs tabular-nums font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div className="flex items-center gap-2">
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
                      <span>Masukkan nama Pendaftar ke</span>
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
                </div>
              </div>

              {/* Row 3: Sheet, Columns, Naming, and M-P Cleanup */}
              <div className="px-5 py-4 space-y-4">
                <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-5">
                  <div>
                    <label htmlFor="sheet-select" className="block text-xs font-medium text-slate-600">
                      Helaian (Sheet)
                    </label>
                    <select
                      id="sheet-select"
                      value={selectedSheet}
                      onChange={(e) => {
                        const nextSheet = e.target.value;
                        setSelectedSheet(nextSheet);
                        if (workbookData) {
                          const patch = applySheetAutoDetect(
                            workbookData.workbook,
                            nextSheet,
                            config.headerRowNumber,
                            config
                          );
                          setConfig((prev) => ({ ...prev, ...patch }));
                        }
                      }}
                      className="mt-1.5 w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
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
                      Kolum Nama PIC (Asal: S)
                    </label>
                    <select
                      id="pic-col-select"
                      value={config.picColumnIndex}
                      onChange={(e) =>
                        setConfig((prev) => ({ ...prev, picColumnIndex: Number(e.target.value) }))
                      }
                      className="mt-1.5 w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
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
                      Had Rekod / Fail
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
                      className="mt-1.5 w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-xs tabular-nums font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label
                      htmlFor="header-row-input"
                      className="block text-xs font-medium text-slate-600"
                    >
                      Baris Tajuk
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
                        const patch =
                          workbookData && selectedSheet
                            ? applySheetAutoDetect(
                                workbookData.workbook,
                                selectedSheet,
                                nextHeaderRow,
                                config
                              )
                            : {};
                        setConfig((prev) => ({
                          ...prev,
                          headerRowNumber: nextHeaderRow,
                          ...patch,
                        }));
                      }}
                      className="mt-1.5 w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-xs tabular-nums font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label
                      htmlFor="zip-structure-select"
                      className="block text-xs font-medium text-slate-600"
                    >
                      Struktur Arkib ZIP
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
                      className="mt-1.5 w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    >
                      <option value="pendaftar-zips">Sub-ZIP Pendaftar (Don.zip, Nawal.zip, Zarif.zip)</option>
                      <option value="pendaftar-folders">Folder Pendaftar/PIC</option>
                      <option value="flat">Semua fail KPPU terus di akar ZIP</option>
                    </select>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-x-6 gap-y-2.5 border-t border-slate-100 pt-3">
                  <div className="flex items-center gap-2">
                    <label
                      htmlFor="file-naming-select"
                      className="text-xs font-medium text-slate-600 whitespace-nowrap"
                    >
                      Label Fail:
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
                      className="min-h-[32px] rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs font-medium text-slate-900 focus:border-teal-600 focus:outline-none"
                    >
                      <option value="sequential-prefix">Turutan ({config.fileLabelPrefix}1..)</option>
                      <option value="prefix-with-pic">
                        Turutan + Nama PIC ({config.fileLabelPrefix}1_Ashawina)
                      </option>
                      <option value="pic-default">Nama PIC sahaja</option>
                    </select>
                    {config.fileNamingMode !== 'pic-default' && (
                      <input
                        aria-label="Awalan label fail"
                        type="text"
                        value={config.fileLabelPrefix}
                        onChange={(e) =>
                          setConfig((prev) => ({ ...prev, fileLabelPrefix: e.target.value }))
                        }
                        className="min-h-[32px] w-20 rounded-lg border border-slate-300 bg-white px-2 py-1 font-mono text-xs font-semibold text-slate-900 focus:border-teal-600 focus:outline-none"
                      />
                    )}
                  </div>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.transformOptions.stripLeadingZerosColM}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          transformOptions: {
                            ...prev.transformOptions,
                            stripLeadingZerosColM: e.target.checked,
                          },
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Kolum M: Padam sifar di hadapan</span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.transformOptions.extractSeksyenColNToO}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          transformOptions: {
                            ...prev.transformOptions,
                            extractSeksyenColNToO: e.target.checked,
                          },
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Kolum N → O: Pindah Seksyen (jika O kosong)</span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.transformOptions.standardizeMPColumns}
                      onChange={(e) =>
                        setConfig((prev) => ({
                          ...prev,
                          transformOptions: {
                            ...prev.transformOptions,
                            standardizeMPColumns: e.target.checked,
                          },
                        }))
                      }
                      className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                    />
                    <span>Kolum M–P: Huruf besar &amp; Calibri 11pt</span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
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
                    <span>Sertakan Laporan Terperinci Excel dalam ZIP</span>
                  </label>
                </div>
              </div>
            </div>

            {zipProgress?.active && (
              <div className="rounded-xl border border-teal-200 bg-white px-5 py-3.5">
                <div className="flex items-center justify-between text-xs font-medium text-slate-700">
                  <span className="truncate">Menjana fail ZIP: {zipProgress.currentFile}</span>
                  <span className="font-mono tabular-nums text-teal-700">
                    {zipProgress.completed} / {zipProgress.total}
                  </span>
                </div>
                <progress
                  value={zipProgress.completed}
                  max={Math.max(1, zipProgress.total)}
                  className="mt-2 h-2 w-full overflow-hidden rounded-full accent-teal-700"
                />
              </div>
            )}

            {/* Workspace View Switcher + Search/Filter */}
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
                  Ringkasan Pendaftar &amp; PIC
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
                  Rekod Bil ({summary.totalRecords.toLocaleString('ms-MY')})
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
                  Pratonton Kolum A–V
                </button>
              </div>

              {activeTab === 'summary' && (
                <div className="flex flex-wrap items-center gap-3">
                  <div className="relative min-w-[220px]">
                    <Search
                      className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
                      aria-hidden="true"
                    />
                    <input
                      type="search"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Cari PIC atau Pendaftar..."
                      className="w-full min-h-[36px] rounded-lg border border-slate-300 bg-white pl-9 pr-3 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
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

            {activeTab === 'summary' && (
              <AllocationSummaryView
                analysis={analysis}
                summary={summary}
                filteredGroups={filteredGroups}
                transformOptions={config.transformOptions}
                onPreviewChunk={handlePreviewChunk}
              />
            )}

            {activeTab === 'bil-log' && (
              <BilLogView
                analysis={analysis}
                summary={summary}
                sourceFileName={workbookData.fileName}
              />
            )}

            {activeTab === 'preview' && (
              <DataPreviewTable
                analysis={analysis}
                groups={summary.groups}
                selectedPicKey={selectedPicKey}
                selectedChunkId={selectedChunkId}
                picColumnIndex={config.picColumnIndex}
                transformOptions={config.transformOptions}
                onSelectPic={(key) => setSelectedPicKey(key)}
                onSelectChunk={(id) => setSelectedChunkId(id)}
              />
            )}
          </div>
        )}
      </main>
    </div>
  );
}
