import type React from 'react';
import { useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  ChevronDown,
  FileCode2,
  FileText,
  FileUp,
  Loader2,
  SlidersHorizontal,
  Upload,
  Wand2,
} from 'lucide-react';
import type { SharedDocxFile } from '../App';
import { type ComplianceReport, checkDocxCompliance } from '../engine/pptaChecker';
import {
  type FormatResult,
  formatDocxToPpta,
  formatPlainTextToPpta,
} from '../engine/pptaFormatter';
import {
  generateBrokenSampleDocx,
  generatePptaTemplateDocx,
  getDefaultChaptersForTemplate,
  getDefaultTemplateData,
} from '../engine/pptaGenerator';
import {
  type DocumentLanguage,
  type DocumentTemplateId,
  type MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  type SpacingMode,
} from '../engine/pptaRules';
import { AnnotatedDocxPreview } from './AnnotatedDocxPreview';
import { DiffReviewPanel } from './DiffReviewPanel';

const SAMPLE_RAW_TEXT = `# BAB I PENDAHULUAN

## 1.1. Latar Belakang
Ketahanan pangan nasional sejak tahun 2000an memerlukan sistem pemantauan lahan pertanian yang akurat (Wijaya, 2024). Penelitian oleh Santoso dkk. 2023 serta studi kolaboratif (Rahmawati & Putra, 2022) pada bab ke 4 mencatat analisa sensor 50Hz pada suhu 20oC dengan beban uji 25kg dan gaya 100N terhadap 3.764 titik pengamatan.

## 1.2. Tujuan
Penelitian ini bertujuan merancang sistem perapihan naskah otomatis yang mengikuti Pedoman Penyajian Tugas Akhir IPB University 2026.

# BAB II METODE

## 2.1. Waktu dan Tempat
Kegiatan penelitian dilaksanakan pada semester genap di Kampus IPB Dramaga, Bogor.

Tabel 1. Ringkasan parameter standar PPTA IPB 2026 yang diuji pada sistem.

# DAFTAR PUSTAKA
Rahmawati S, Putra H. 2022. Metodologi Penelitian Ilmiah Modern. IPB Press.
Santoso B, Pratama R, Lestari D. 2023. Evaluasi kepatuhan sitasi nama-tahun. Jurnal Teknologi Informasi Indonesia. 8(1):45-54.
Wijaya A. 2024. Otomatisasi penjaminan mutu dokumen akademik. Jurnal Ilmu Komputer dan Agri-Informatika. 11(2):112-124.`;

const TEMPLATE_GROUPS = [
  { cat: 'thesis', label: 'Skripsi, Tesis, dan Disertasi' },
  { cat: 'prototype', label: 'Prototipe' },
  { cat: 'project', label: 'Proyek' },
  { cat: 'group', label: 'Tugas Akhir Berkelompok' },
  { cat: 'seminar', label: 'Kolokium dan Seminar' },
] as const;

const SPACING_LABELS: Record<SpacingMode, string> = {
  'final_1.0': '1,0 spasi (Final PPTA)',
  'draft_1.5': '1,5 spasi (Bimbingan)',
  'draft_2.0': '2,0 spasi (Buram)',
};

const MARGIN_LABELS: Record<MarginMode, string> = {
  mirror_4333: 'Bolak-balik 4-3-3-3 cm (Standar)',
  standard_4333: 'Satu muka 4-3-3-3 cm',
  seminar_3333: 'Simetris 3-3-3-3 cm',
};

function cleanOptionLabel(label: string): string {
  return label.replace(/\s*[—–]\s*/g, ': ');
}

interface DocumentWorkbenchViewProps {
  sharedDocx?: SharedDocxFile | null;
  onSharedDocxChange?: (file: SharedDocxFile | null) => void;
}

export const DocumentWorkbenchView: React.FC<DocumentWorkbenchViewProps> = ({
  sharedDocx,
  onSharedDocxChange,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [inputMode, setInputMode] = useState<'docx' | 'text'>('docx');
  const [language, setLanguage] = useState<DocumentLanguage>('id');
  const [templateId, setTemplateId] = useState<DocumentTemplateId>('skripsi_saintek');
  const [spacingMode, setSpacingMode] = useState<SpacingMode>('final_1.0');
  const [marginMode, setMarginMode] = useState<MarginMode>('mirror_4333');

  // Auto-Fix toggles
  const [fixCitations, setFixCitations] = useState(true);
  const [fixSupplement4, setFixSupplement4] = useState(true);
  const [fixEydTypo, setFixEydTypo] = useState(true);
  const [normalizeChapterHeadings, setNormalizeChapterHeadings] = useState(true);
  const [fixCaptions, setFixCaptions] = useState(true);
  const [formatOpenTables, setFormatOpenTables] = useState(true);
  const [fixBibliographySup9, setFixBibliographySup9] = useState(true);
  const [cleanDoubleSpaces, setCleanDoubleSpaces] = useState(true);

  // Compact drawers when file is active
  const [openDrawer, setOpenDrawer] = useState<'none' | 'settings' | 'options'>('none');

  // Document state
  const [currentBuffer, setCurrentBuffer] = useState<ArrayBuffer | null>(null);
  const [currentFileName, setCurrentFileName] = useState<string>('');
  const [originalSnapshot, setOriginalSnapshot] = useState<{
    buffer: ArrayBuffer;
    fileName: string;
    report: ComplianceReport;
  } | null>(null);
  const [report, setReport] = useState<ComplianceReport | null>(null);
  const [fixResult, setFixResult] = useState<FormatResult | null>(null);

  // Text input mode state (isolated from .docx state so switching modes never cross-contaminates)
  const [rawText, setRawText] = useState<string>('');
  const [showEmptySettings, setShowEmptySettings] = useState(false);
  const [specimenMode, setSpecimenMode] = useState<'before' | 'after'>('before');
  const [textFileName, setTextFileName] = useState<string>('draft-tugas-akhir-ipb');
  const [lastRawText, setLastRawText] = useState<string | undefined>(undefined);
  const [textFixResult, setTextFixResult] = useState<FormatResult | null>(null);

  const [loading, setLoading] = useState(false);
  const [fixing, setFixing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [dragOver, setDragOver] = useState(false);

  const sharedSyncRef = useRef<{
    currentFileName: string;
    loading: boolean;
    runCheck: (buffer: ArrayBuffer, fileName: string) => void;
  }>({ currentFileName: '', loading: false, runCheck: () => {} });

  const runCheck = async (
    buffer: ArrayBuffer,
    fileName: string,
    opts?: {
      language?: DocumentLanguage;
      templateId?: DocumentTemplateId;
      spacingMode?: SpacingMode;
      marginMode?: MarginMode;
    },
  ) => {
    setLoading(true);
    setError(null);
    setFixResult(null);
    setOriginalSnapshot(null);
    try {
      const res = await checkDocxCompliance(buffer, {
        fileName,
        language: opts?.language ?? language,
        templateId: opts?.templateId ?? templateId,
        spacingMode: opts?.spacingMode ?? spacingMode,
        marginMode: opts?.marginMode ?? marginMode,
      });
      setCurrentBuffer(buffer);
      setCurrentFileName(fileName);
      onSharedDocxChange?.({ buffer, fileName });
      setReport(res);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal membaca file Word (.docx).');
    } finally {
      setLoading(false);
    }
  };

  sharedSyncRef.current = { currentFileName, loading, runCheck };

  useEffect(() => {
    if (
      sharedDocx &&
      sharedDocx.fileName !== sharedSyncRef.current.currentFileName &&
      !sharedSyncRef.current.loading
    ) {
      sharedSyncRef.current.runCheck(sharedDocx.buffer, sharedDocx.fileName);
    }
  }, [sharedDocx]);

  const handleFile = async (file: File | undefined) => {
    if (!file) return;
    const lower = file.name.toLowerCase();
    const maxDocxBytes = 35 * 1024 * 1024;
    const maxTextBytes = 2 * 1024 * 1024;
    if (lower.endsWith('.docx')) {
      if (file.size > maxDocxBytes) {
        setError('Ukuran berkas .docx melebihi batas aman 35 MB. Kompres gambar di dalam Word terlebih dahulu.');
        return;
      }
      setInputMode('docx');
      const ab = await file.arrayBuffer();
      await runCheck(ab, file.name);
      return;
    }
    if (lower.endsWith('.md') || lower.endsWith('.txt')) {
      if (file.size > maxTextBytes) {
        setError('Ukuran berkas teks/Markdown melebihi batas aman 2 MB.');
        return;
      }
      const content = await file.text();
      setInputMode('text');
      setRawText(content);
      setTextFileName(file.name.replace(/\.(md|txt)$/i, ''));
      setError(null);
      return;
    }
    setError('Format tidak didukung. Pilih file Word (.docx), teks (.txt), atau Markdown (.md).');
  };

  const updateAndRerun = async (patch: {
    language?: DocumentLanguage;
    templateId?: DocumentTemplateId;
    spacingMode?: SpacingMode;
    marginMode?: MarginMode;
  }) => {
    const nextLang = patch.language ?? language;
    const nextTpl = patch.templateId ?? templateId;
    const nextSp = patch.spacingMode ?? spacingMode;
    const nextMar = patch.marginMode ?? marginMode;
    setLanguage(nextLang);
    setTemplateId(nextTpl);
    setSpacingMode(nextSp);
    setMarginMode(nextMar);
    const baseBuf = originalSnapshot?.buffer ?? currentBuffer;
    const baseName = originalSnapshot?.fileName ?? currentFileName;
    if (inputMode === 'docx' && baseBuf && baseName) {
      await runCheck(baseBuf, baseName, {
        language: nextLang,
        templateId: nextTpl,
        spacingMode: nextSp,
        marginMode: nextMar,
      });
    }
  };

  const handleRunAutoFixDocx = async () => {
    const sourceBuffer = originalSnapshot?.buffer ?? currentBuffer;
    const sourceFileName = originalSnapshot?.fileName ?? currentFileName;
    const sourceReport = originalSnapshot?.report ?? report;
    if (!sourceBuffer || !sourceReport) return;

    setFixing(true);
    setError(null);
    setOpenDrawer('none');
    try {
      const res = await formatDocxToPpta(sourceBuffer, {
        fileName: sourceFileName,
        templateId,
        language,
        spacingMode,
        marginMode,
        fixCitations,
        fixSupplement4,
        fixEydTypo,
        normalizeChapterHeadings,
        fixCaptions,
        cleanDoubleSpaces,
        formatOpenTables,
        fixBibliographySup9,
        sortKeywords: fixBibliographySup9,
      });
      setOriginalSnapshot({
        buffer: sourceBuffer,
        fileName: sourceFileName,
        report: sourceReport,
      });
      setFixResult(res);
      setReport(res.afterReport);
      const nextBuf = await res.blob.arrayBuffer();
      setCurrentBuffer(nextBuf);
      setCurrentFileName(res.outputFileName);
      onSharedDocxChange?.({ buffer: nextBuf, fileName: res.outputFileName });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal merapikan dokumen.');
    } finally {
      setFixing(false);
    }
  };

  const handleFormatPlainText = async () => {
    if (!rawText.trim()) {
      setError('Tempel teks naskah terlebih dahulu.');
      return;
    }
    setFixing(true);
    setError(null);
    setOpenDrawer('none');
    try {
      const res = await formatPlainTextToPpta(rawText, {
        fileName: textFileName || 'draft-tugas-akhir-ipb',
        templateId,
        language,
        spacingMode,
        marginMode,
        fixCitations,
        fixSupplement4,
        fixEydTypo,
        normalizeChapterHeadings,
        fixCaptions,
        cleanDoubleSpaces,
        formatOpenTables,
        fixBibliographySup9,
        sortKeywords: fixBibliographySup9,
      });
      setLastRawText(rawText);
      setTextFixResult(res);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal memformat teks.');
    } finally {
      setFixing(false);
    }
  };

  const handleRestoreOriginal = () => {
    if (!originalSnapshot) return;
    setCurrentBuffer(originalSnapshot.buffer);
    setCurrentFileName(originalSnapshot.fileName);
    setReport(originalSnapshot.report);
    setFixResult(null);
    onSharedDocxChange?.({
      buffer: originalSnapshot.buffer,
      fileName: originalSnapshot.fileName,
    });
    setOriginalSnapshot(null);
  };

  const handleTestBrokenSample = async () => {
    setLoading(true);
    setError(null);
    try {
      const blob = await generateBrokenSampleDocx();
      const ab = await blob.arrayBuffer();
      await runCheck(ab, 'contoh-naskah-belum-rapi.docx');
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal memuat sampel uji.');
      setLoading(false);
    }
  };

  const handleTestCompliantSample = async () => {
    setLoading(true);
    setError(null);
    try {
      const base = getDefaultTemplateData();
      const blob = await generatePptaTemplateDocx({
        ...base,
        language,
        templateId,
        spacingMode,
        marginMode,
        chapters: getDefaultChaptersForTemplate(templateId, language, base.includeTinjauanPustaka),
      });
      const ab = await blob.arrayBuffer();
      await runCheck(ab, `contoh-standar-${templateId}.docx`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal memuat sampel standar.');
      setLoading(false);
    }
  };

  const fixOptions = [
    { label: 'Sitasi nama-tahun & miringkan et al.', checked: fixCitations, onChange: setFixCitations },
    { label: 'Angka, satuan SI, dan simbol', checked: fixSupplement4, onChange: setFixSupplement4 },
    { label: 'Kata baku bahasa Indonesia (EYD V)', checked: fixEydTypo, onChange: setFixEydTypo },
    { label: 'Judul bab dan nomor subbab', checked: normalizeChapterHeadings, onChange: setNormalizeChapterHeadings },
    { label: 'Judul tabel dan gambar', checked: fixCaptions, onChange: setFixCaptions },
    { label: 'Tabel terbuka tanpa garis vertikal', checked: formatOpenTables, onChange: setFormatOpenTables },
    { label: 'Singkatan penerbit dan urut kata kunci', checked: fixBibliographySup9, onChange: setFixBibliographySup9 },
    { label: 'Hapus spasi ganda', checked: cleanDoubleSpaces, onChange: setCleanDoubleSpaces },
  ];

  const selectCls =
    'w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-[12.5px] font-medium text-slate-800 focus:border-[#0B2545] focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10';

  const settingsGrid = (
    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
      <div>
        <label htmlFor="dw-field-1" className="mb-1 block text-[11.5px] font-medium text-slate-500">Jenis Tugas Akhir</label>
        <select id="dw-field-1"
          value={templateId}
          onChange={(e) => updateAndRerun({ templateId: e.target.value as DocumentTemplateId })}
          className={selectCls}
        >
          {TEMPLATE_GROUPS.map((g) => (
            <optgroup key={g.cat} label={g.label}>
              {Object.values(PPTA_TEMPLATES)
                .filter((t) => t.category === g.cat)
                .map((t) => (
                  <option key={t.id} value={t.id}>
                    {cleanOptionLabel(language === 'en' ? t.labelEn : t.labelId)}
                  </option>
                ))}
            </optgroup>
          ))}
        </select>
      </div>
      <div>
        <label htmlFor="dw-settings-lang" className="mb-1 block text-[11.5px] font-medium text-slate-500">Bahasa Naskah</label>
        <select
          id="dw-settings-lang"
          value={language}
          onChange={(e) => updateAndRerun({ language: e.target.value as DocumentLanguage })}
          className={selectCls}
        >
          <option value="id">Bahasa Indonesia</option>
          <option value="en">English</option>
        </select>
      </div>
      <div>
        <label htmlFor="dw-field-2" className="mb-1 block text-[11.5px] font-medium text-slate-500">Spasi Baris</label>
        <select id="dw-field-2"
          value={spacingMode}
          onChange={(e) => updateAndRerun({ spacingMode: e.target.value as SpacingMode })}
          className={selectCls}
        >
          {(Object.keys(SPACING_LABELS) as SpacingMode[]).map((k) => (
            <option key={k} value={k}>
              {SPACING_LABELS[k]}
            </option>
          ))}
        </select>
      </div>
      <div>
        <label htmlFor="dw-settings-margin" className="mb-1 block text-[11.5px] font-medium text-slate-500">Margin Halaman</label>
        <select
          id="dw-settings-margin"
          value={marginMode}
          onChange={(e) => updateAndRerun({ marginMode: e.target.value as MarginMode })}
          className={selectCls}
        >
          {(Object.keys(MARGIN_LABELS) as MarginMode[]).map((k) => (
            <option key={k} value={k}>
              {MARGIN_LABELS[k]}
            </option>
          ))}
        </select>
      </div>
    </div>
  );

  const optionsGrid = (
    <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-4">
      {fixOptions.map((opt) => (
        <label
          key={opt.label}
          className="flex cursor-pointer items-center gap-2.5 rounded-lg border border-slate-200/80 bg-white px-3 py-2 text-[12px] font-medium text-slate-700 hover:bg-slate-50"
        >
          <input
            type="checkbox"
            checked={opt.checked}
            onChange={(e) => opt.onChange(e.target.checked)}
            className="h-4 w-4 rounded border-slate-300 text-[#0B2545] focus:ring-[#0B2545]"
          />
          <span>{opt.label}</span>
        </label>
      ))}
    </div>
  );

  const hasLoadedDocx = inputMode === 'docx' && Boolean(report && currentBuffer);

  return (
    <div className="space-y-4">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,.md,.txt"
        className="hidden"
        onChange={(e) => {
          handleFile(e.target.files?.[0]);
          e.target.value = '';
        }}
      />

      {/* ================= COMPACT ACTIVE BAR (ONCE FILE IS LOADED) ================= */}
      {hasLoadedDocx && (
        <div className="rounded-2xl border border-slate-200/90 bg-white">
          <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-3">
            <div className="flex min-w-0 items-center gap-2.5">
              <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#0B2545]/8 text-[#0B2545]">
                <FileText className="h-4 w-4" />
              </div>
              <div className="min-w-0">
                <div className="truncate text-[13.5px] font-semibold text-slate-900">
                  {originalSnapshot?.fileName || currentFileName}
                </div>
                <div className="text-[11.5px] text-slate-500">
                  {PPTA_TEMPLATES[templateId].shortLabel} ({language.toUpperCase()}) · {PPTA_SPECS.spacing[spacingMode].multiplier} spasi
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 hover:bg-slate-50"
              >
                <FileUp className="h-3.5 w-3.5" />
                Ganti File
              </button>
              <button
                type="button"
                onClick={() => setInputMode('text')}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 hover:bg-slate-50"
              >
                <FileCode2 className="h-3.5 w-3.5" />
                Tempel Teks
              </button>
              <button
                type="button"
                onClick={() => setOpenDrawer((d) => (d === 'settings' ? 'none' : 'settings'))}
                className={`inline-flex items-center gap-1 rounded-lg border px-3 py-1.5 text-[12px] font-medium transition ${
                  openDrawer === 'settings'
                    ? 'border-[#0B2545] bg-[#0B2545]/5 text-[#0B2545]'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <SlidersHorizontal className="h-3.5 w-3.5" />
                Pengaturan
                <ChevronDown className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => setOpenDrawer((d) => (d === 'options' ? 'none' : 'options'))}
                className={`inline-flex items-center gap-1 rounded-lg border px-3 py-1.5 text-[12px] font-medium transition ${
                  openDrawer === 'options'
                    ? 'border-[#0B2545] bg-[#0B2545]/5 text-[#0B2545]'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                Opsi Perbaikan
                <ChevronDown className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={handleRunAutoFixDocx}
                disabled={fixing || loading}
                className="ts-button px-4 py-1.5 text-[12.5px]"
              >
                {fixing ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Wand2 className="h-3.5 w-3.5" />}
                {fixing ? 'Merapikan...' : fixResult ? 'Rapikan Ulang' : 'Rapikan Otomatis'}
              </button>
            </div>
          </div>

          {openDrawer === 'settings' && (
            <div className="border-t border-slate-100 bg-slate-50/60 px-4 py-3.5">{settingsGrid}</div>
          )}
          {openDrawer === 'options' && (
            <div className="border-t border-slate-100 bg-slate-50/60 px-4 py-3.5">{optionsGrid}</div>
          )}
        </div>
      )}

      {/* ================= EMPTY OPENING: ASYMMETRIC FOLIO STAGE ================= */}
      {!hasLoadedDocx && (
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-start">
          {/* LEFT: Upload / Paste Action */}
          <div className="lg:col-span-5">

            <div className="rounded-2xl border border-[#1b1e23]/12 bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#1b1e23]/[0.08] pb-3.5">
                <div className="inline-flex rounded-xl bg-[#ebf0f7] p-1">
                  <button
                    type="button"
                    onClick={() => setInputMode('docx')}
                    className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-[12.5px] font-medium transition ${
                      inputMode === 'docx'
                        ? 'bg-white text-[#1b1e23]'
                        : 'text-[#4c5056] hover:text-[#1b1e23]'
                    }`}
                  >
                    <FileUp className="h-3.5 w-3.5" />
                    Berkas Word
                  </button>
                  <button
                    type="button"
                    onClick={() => setInputMode('text')}
                    className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-[12.5px] font-medium transition ${
                      inputMode === 'text'
                        ? 'bg-white text-[#1b1e23]'
                        : 'text-[#4c5056] hover:text-[#1b1e23]'
                    }`}
                  >
                    <FileCode2 className="h-3.5 w-3.5" />
                    Tempel Teks
                  </button>
                </div>

                {inputMode === 'text' && (
                  <button
                    type="button"
                    onClick={() => setRawText(SAMPLE_RAW_TEXT)}
                    className="rounded-lg border border-[#1b1e23]/12 bg-white px-2.5 py-1 text-[12px] font-medium text-[#1b1e23] transition hover:bg-[#f7faff]"
                  >
                    Isi Contoh
                  </button>
                )}
              </div>

              {/* Primary Document Scope (Always Visible Before Upload) */}
              <div className="mt-4 grid grid-cols-1 gap-2.5 sm:grid-cols-12">
                <div className="sm:col-span-8">
                  <label htmlFor="dw-empty-template" className="mb-1 block text-[11.5px] font-medium text-[#4c5056]">
                    Jenis Tugas Akhir
                  </label>
                  <select
                    id="dw-empty-template"
                    value={templateId}
                    onChange={(e) =>
                      updateAndRerun({ templateId: e.target.value as DocumentTemplateId })
                    }
                    className={selectCls}
                  >
                    {TEMPLATE_GROUPS.map((g) => (
                      <optgroup key={g.cat} label={g.label}>
                        {Object.values(PPTA_TEMPLATES)
                          .filter((t) => t.category === g.cat)
                          .map((t) => (
                            <option key={t.id} value={t.id}>
                              {cleanOptionLabel(t.labelId)}
                            </option>
                          ))}
                      </optgroup>
                    ))}
                  </select>
                </div>
                <div className="sm:col-span-4">
                  <label htmlFor="dw-empty-lang" className="mb-1 block text-[11.5px] font-medium text-[#4c5056]">
                    Bahasa Naskah
                  </label>
                  <select
                    id="dw-empty-lang"
                    value={language}
                    onChange={(e) =>
                      updateAndRerun({ language: e.target.value as DocumentLanguage })
                    }
                    className={selectCls}
                  >
                    <option value="id">Indonesia</option>
                    <option value="en">English</option>
                  </select>
                </div>
              </div>

              {inputMode === 'docx' ? (
                <div
                  onDragOver={(e) => {
                    e.preventDefault();
                    setDragOver(true);
                  }}
                  onDragLeave={() => setDragOver(false)}
                  onDrop={(e) => {
                    e.preventDefault();
                    setDragOver(false);
                    handleFile(e.dataTransfer.files?.[0]);
                  }}
                  onClick={() => fileInputRef.current?.click()}
                  className={`mt-4 flex cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed px-5 py-9 text-center transition ${
                    dragOver
                      ? 'border-[#0b2545] bg-[#ebf0f7]/90'
                      : 'border-[#1b1e23]/20 bg-[#f7faff]/90 hover:border-[#0b2545]/50 hover:bg-[#ebf0f7]/55'
                  }`}
                >
                  {loading ? (
                    <div className="flex flex-col items-center gap-2.5">
                      <Loader2 className="h-6 w-6 animate-spin text-[#0b2545]" />
                      <p className="text-[13px] font-medium text-[#1b1e23]">Memeriksa dokumen...</p>
                    </div>
                  ) : (
                    <>
                      <span className="ts-button px-5 py-2.5 text-[13.5px]">
                        <Upload className="h-4 w-4" />
                        Pilih Berkas Word (.docx)
                      </span>
                      <p className="mt-3 text-[12.5px] text-[#4c5056]">
                        atau seret berkas ke area ini · mendukung .docx, .md, .txt
                      </p>
                    </>
                  )}
                </div>
              ) : (
                <div className="mt-4 space-y-3">
                  <div className="flex flex-wrap items-end justify-between gap-2">
                    <div className="min-w-0 flex-1">
                      <label htmlFor="dw-field-3" className="mb-1 block text-[11.5px] font-medium text-[#4c5056]">
                        Nama Berkas Hasil
                      </label>
                      <input id="dw-field-3"
                        type="text"
                        value={textFileName}
                        onChange={(e) => setTextFileName(e.target.value)}
                        placeholder="draft-tugas-akhir-ipb"
                        className="w-full rounded-xl border border-[#1b1e23]/15 bg-white px-3 py-2 text-[13px] text-[#1b1e23] focus:border-[#0b2545] focus:outline-none"
                      />
                    </div>
                    <button
                      type="button"
                      onClick={handleFormatPlainText}
                      disabled={fixing || !rawText.trim()}
                      className="ts-button px-4 py-2 text-[12.5px]"
                    >
                      {fixing ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Wand2 className="h-3.5 w-3.5" />}
                      {fixing ? 'Memformat...' : 'Ubah ke Word'}
                    </button>
                  </div>
                  <textarea
                    value={rawText}
                    onChange={(e) => setRawText(e.target.value)}
                    rows={8}
                    placeholder="Tempel isi naskah mentah atau klik Isi Contoh di kanan atas..."
                    className="w-full rounded-xl border border-[#1b1e23]/15 bg-[#f7faff]/60 p-3 font-mono text-[12px] leading-relaxed text-[#1b1e23] focus:border-[#0b2545] focus:bg-white focus:outline-none"
                  />
                </div>
              )}

              {/* Quick Sample Launchers */}
              {inputMode === 'docx' && (
                <div className="mt-4 flex flex-wrap items-center justify-between gap-2 border-t border-[#1b1e23]/[0.08] pt-3.5 text-[12px]">
                  <span className="text-[#4c5056]">Belum punya berkas? Uji dengan sampel:</span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={handleTestBrokenSample}
                      disabled={loading}
                      className="rounded-lg border border-[#1b1e23]/12 bg-white px-2.5 py-1 font-medium text-[#1b1e23] transition hover:bg-[#f7faff] disabled:opacity-50"
                    >
                      Draf Belum Rapi
                    </button>
                    <button
                      type="button"
                      onClick={handleTestCompliantSample}
                      disabled={loading}
                      className="rounded-lg border border-[#1b1e23]/12 bg-white px-2.5 py-1 font-medium text-[#1b1e23] transition hover:bg-[#f7faff] disabled:opacity-50"
                    >
                      Draf Standar
                    </button>
                  </div>
                </div>
              )}

              {/* Quiet Collapsible Secondary Options (Spacing & Margin Only) */}
              <div className="mt-3.5 border-t border-[#1b1e23]/[0.08] pt-3.5">
                <button
                  type="button"
                  onClick={() => setShowEmptySettings((v) => !v)}
                  className="flex w-full items-center justify-between gap-2 text-left text-[12px] text-[#4c5056] transition hover:text-[#1b1e23]"
                >
                  <span className="truncate">
                    {SPACING_LABELS[spacingMode]} · {MARGIN_LABELS[marginMode]}
                  </span>
                  <span className="inline-flex shrink-0 items-center gap-1 font-medium text-[#0b2545]">
                    {showEmptySettings ? 'Tutup' : 'Spasi & Margin'}
                    <ChevronDown
                      className={`h-3.5 w-3.5 transition-transform ${showEmptySettings ? 'rotate-180' : ''}`}
                    />
                  </span>
                </button>
                {showEmptySettings && (
                  <div className="mt-3 grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                    <div>
                      <label htmlFor="dw-field-4" className="mb-1 block text-[11.5px] font-medium text-[#4c5056]">
                        Spasi Baris
                      </label>
                      <select id="dw-field-4"
                        value={spacingMode}
                        onChange={(e) =>
                          updateAndRerun({ spacingMode: e.target.value as SpacingMode })
                        }
                        className={selectCls}
                      >
                        {(Object.keys(SPACING_LABELS) as SpacingMode[]).map((k) => (
                          <option key={k} value={k}>
                            {SPACING_LABELS[k]}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label htmlFor="dw-empty-margin" className="mb-1 block text-[11.5px] font-medium text-[#4c5056]">
                        Margin Halaman
                      </label>
                      <select
                        id="dw-empty-margin"
                        value={marginMode}
                        onChange={(e) =>
                          updateAndRerun({ marginMode: e.target.value as MarginMode })
                        }
                        className={selectCls}
                      >
                        {(Object.keys(MARGIN_LABELS) as MarginMode[]).map((k) => (
                          <option key={k} value={k}>
                            {MARGIN_LABELS[k]}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>
                )}
                {inputMode === 'text' && showEmptySettings && <div className="mt-3">{optionsGrid}</div>}
              </div>
            </div>
          </div>

          {/* RIGHT: Interactive Folio Specimen — Real IPB A4 Paper Proof */}
          <div className="lg:col-span-7">
            <div className="overflow-hidden rounded-2xl border border-[#1b1e23]/10 bg-[#ebf0f7]">
              {/* Desk Header with Interactive Before/After Switch */}
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#1b1e23]/[0.09] bg-white/75 px-4 py-2.5">
                <span className="text-[12.5px] font-semibold text-[#1b1e23]">
                  Contoh Perbaikan Otomatis
                </span>
                <div className="inline-flex rounded-lg bg-[#ebf0f7] p-0.5 text-[12px] font-medium">
                  <button
                    type="button"
                    onClick={() => setSpecimenMode('before')}
                    className={`rounded-md px-3 py-1 transition ${
                      specimenMode === 'before'
                        ? 'bg-white font-semibold text-rose-700'
                        : 'text-[#4c5056] hover:text-[#1b1e23]'
                    }`}
                  >
                    Sebelum
                  </button>
                  <button
                    type="button"
                    onClick={() => setSpecimenMode('after')}
                    className={`rounded-md px-3 py-1 transition ${
                      specimenMode === 'after'
                        ? 'bg-white font-semibold text-[#0f766e]'
                        : 'text-[#4c5056] hover:text-[#1b1e23]'
                    }`}
                  >
                    Sesudah
                  </button>
                </div>
              </div>

              {/* Physical A4 Paper Specimen */}
              <div className="p-6 sm:p-8">
                <div className="folio-sheet font-ppta mx-auto max-w-[540px] rounded-[4px] px-7 py-8 text-[13.5px] leading-[1.55] text-[#1b1e23] sm:px-10 sm:py-9">
                  {/* Page Number Mirror Indicator */}
                  <div className="mb-4 flex justify-end text-[11.5px] text-[#4c5056]/70">
                    {specimenMode === 'after' ? '2' : ''}
                  </div>

                  {/* Chapter Heading */}
                  <div
                    className={
                      specimenMode === 'before'
                        ? 'text-left font-sans text-[13px] font-bold text-[#1b1e23]'
                        : 'text-center text-[15px] font-bold tracking-[0.01em] text-[#1b1e23]'
                    }
                  >
                    {specimenMode === 'before' ? (
                      <span className="rounded bg-rose-100 px-1.5 py-0.5 text-rose-900 underline decoration-rose-500 decoration-wavy underline-offset-4">
                        BAB I PENDAHULUAN
                      </span>
                    ) : (
                      <span className="rounded bg-teal-50 px-1.5 py-0.5 text-[#1b1e23]">
                        I PENDAHULUAN
                      </span>
                    )}
                  </div>

                  {/* Subchapter */}
                  <div
                    className={`mt-5 font-bold ${
                      specimenMode === 'before' ? 'font-sans text-[12.5px]' : 'text-[13.5px]'
                    }`}
                  >
                    {specimenMode === 'before' ? (
                      <>
                        <span className="rounded bg-rose-100 px-1 text-rose-900">1.1.</span> Latar
                        Belakang
                      </>
                    ) : (
                      <>
                        <span className="rounded bg-teal-50 px-1 text-[#0f766e]">1.1</span> Latar
                        Belakang
                      </>
                    )}
                  </div>

                  {/* Body Paragraph */}
                  <p
                    className={`mt-2.5 ${
                      specimenMode === 'before'
                        ? 'text-left font-sans text-[12.5px] leading-[1.7] text-[#1b1e23]/85'
                        : 'indent-8 text-justify text-[13.5px] leading-[1.48] text-[#1b1e23]'
                    }`}
                  >
                    {specimenMode === 'before' ? (
                      <>
                        Ketahanan pangan nasional sejak tahun{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">2000an</mark>{' '}
                        memerlukan pemantauan lahan yang akurat{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">
                          (Wijaya, 2024)
                        </mark>
                        . Studi oleh{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">
                          Santoso dkk. 2023
                        </mark>{' '}
                        pada{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">bab ke 4</mark>{' '}
                        mencatat{' '}
                        <mark className="rounded bg-amber-100 px-1 text-amber-950">analisa</mark>{' '}
                        sensor pada suhu{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">20oC</mark> dan
                        gaya <mark className="rounded bg-rose-100 px-1 text-rose-900">100N</mark>{' '}
                        terhadap{' '}
                        <mark className="rounded bg-rose-100 px-1 text-rose-900">3.764</mark>{' '}
                        titik pengamatan.
                      </>
                    ) : (
                      <>
                        Ketahanan pangan nasional sejak tahun{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">2000-an</mark>{' '}
                        memerlukan pemantauan lahan yang akurat{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">
                          (Wijaya 2024)
                        </mark>
                        . Studi oleh{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">
                          Santoso <em>et al.</em> (2023)
                        </mark>{' '}
                        pada{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">bab ke-4</mark>{' '}
                        mencatat{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">analisis</mark>{' '}
                        sensor pada suhu{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">20 °C</mark> dan
                        gaya <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">100 N</mark>{' '}
                        terhadap{' '}
                        <mark className="rounded bg-teal-50 px-1 text-[#0f766e]">3764</mark> titik
                        pengamatan.
                      </>
                    )}
                  </p>

                  {/* Caption preview */}
                  <div
                    className={`mt-5 border-t border-b border-[#1b1e23]/20 py-2 text-[12px] ${
                      specimenMode === 'before'
                        ? 'text-left font-sans text-[#4c5056]'
                        : 'text-center text-[#1b1e23]'
                    }`}
                  >
                    {specimenMode === 'before' ? (
                      <>
                        <span className="rounded bg-rose-100 px-1 text-rose-900">Tabel 1.</span>{' '}
                        Ringkasan hasil pengujian sensor kelembapan tanah
                        <span className="rounded bg-rose-100 px-0.5 text-rose-900">.</span>
                      </>
                    ) : (
                      <>
                        <span className="rounded bg-teal-50 px-1 text-[#0f766e]">Tabel 1</span>{' '}
                        Ringkasan hasil pengujian sensor kelembapan tanah
                      </>
                    )}
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {error && (
        <div className="flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-[12.5px] font-medium text-rose-800">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{error}</span>
        </div>
      )}

      {/* ================= POST-FIX VIEW: REVIEW & VISUAL COMPARE ONLY (NO DUPLICATE CHECKLIST) ================= */}
      {inputMode === 'docx' && fixResult && (
        <DiffReviewPanel
          result={fixResult}
          originalFileName={originalSnapshot?.fileName || currentFileName}
          originalBuffer={originalSnapshot?.buffer ?? null}
          onRestoreOriginal={originalSnapshot ? handleRestoreOriginal : undefined}
        />
      )}

      {inputMode === 'text' && textFixResult && (
        <DiffReviewPanel
          result={textFixResult}
          originalFileName={`${textFileName || 'draft-tugas-akhir-ipb'}.txt`}
          originalRawText={lastRawText}
        />
      )}

      {/* ================= PRE-FIX VIEW: SIDE-BY-SIDE HIGHLIGHTED .DOCX PREVIEW + ISSUE INSPECTOR ================= */}
      {inputMode === 'docx' && report && currentBuffer && !fixResult && (
        <AnnotatedDocxPreview
          buffer={currentBuffer}
          report={report}
          fixing={fixing}
          onRunAutoFix={handleRunAutoFixDocx}
        />
      )}
    </div>
  );
};
