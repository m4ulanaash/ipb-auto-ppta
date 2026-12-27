import React, { useEffect, useRef, useState } from 'react';
import { saveAs } from 'file-saver';
import {
  AlertCircle,
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  FileCheck2,
  FileWarning,
  Loader2,
  SlidersHorizontal,
  Sparkles,
  Upload,
  Wand2,
} from 'lucide-react';
import type { SharedDocxFile } from '../App';
import { CheckStatus, ComplianceReport, checkDocxCompliance } from '../engine/pptaChecker';
import { FormatResult, formatDocxToPpta } from '../engine/pptaFormatter';
import {
  generateBrokenSampleDocx,
  generatePptaTemplateDocx,
  getDefaultChaptersForTemplate,
  getDefaultTemplateData,
} from '../engine/pptaGenerator';
import {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  SpacingMode,
} from '../engine/pptaRules';
import { ScoreRing } from './ScoreRing';

interface AutoCheckerViewProps {
  sharedDocx?: SharedDocxFile | null;
  onSharedDocxChange?: (file: SharedDocxFile | null) => void;
  onGoToFormatter?: () => void;
}

export const AutoCheckerView: React.FC<AutoCheckerViewProps> = ({
  sharedDocx,
  onSharedDocxChange,
  onGoToFormatter,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [language, setLanguage] = useState<DocumentLanguage>('id');
  const [templateId, setTemplateId] = useState<DocumentTemplateId>('skripsi_saintek');
  const [spacingMode, setSpacingMode] = useState<SpacingMode>('final_1.0');
  const [marginMode, setMarginMode] = useState<MarginMode>('mirror_4333');
  const [statusFilter, setStatusFilter] = useState<'all' | CheckStatus>('all');

  const [currentBuffer, setCurrentBuffer] = useState<ArrayBuffer | null>(null);
  const [currentFileName, setCurrentFileName] = useState<string>('');
  const [report, setReport] = useState<ComplianceReport | null>(null);
  const [fixResult, setFixResult] = useState<FormatResult | null>(null);
  const [loading, setLoading] = useState(false);
  const [fixing, setFixing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [dragOver, setDragOver] = useState(false);

  useEffect(() => {
    if (sharedDocx && sharedDocx.fileName !== currentFileName && !loading) {
      runCheck(sharedDocx.buffer, sharedDocx.fileName);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sharedDocx?.fileName]);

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
      setError(err instanceof Error ? err.message : 'Gagal membaca file .docx.');
    } finally {
      setLoading(false);
    }
  };

  const handleFile = async (file: File | undefined) => {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setError('Mohon unggah file Microsoft Word berformat .docx.');
      return;
    }
    const ab = await file.arrayBuffer();
    await runCheck(ab, file.name);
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
    if (currentBuffer && currentFileName) {
      await runCheck(currentBuffer, currentFileName, {
        language: nextLang,
        templateId: nextTpl,
        spacingMode: nextSp,
        marginMode: nextMar,
      });
    }
  };

  const handleTestBrokenSample = async () => {
    setLoading(true);
    setError(null);
    try {
      const blob = await generateBrokenSampleDocx();
      const ab = await blob.arrayBuffer();
      await runCheck(ab, 'contoh-draft-belum-ppta-2026.docx');
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal membuat sampel uji.');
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
      await runCheck(ab, `contoh-resmi-${templateId}-${language}-2026.docx`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal membuat sampel template.');
      setLoading(false);
    }
  };

  const handleOneClickAutoFix = async () => {
    if (!currentBuffer) return;
    setFixing(true);
    setError(null);
    try {
      const res = await formatDocxToPpta(currentBuffer, {
        fileName: currentFileName,
        templateId,
        language,
        spacingMode,
        marginMode,
        fixCitations: true,
        fixSupplement4: true,
        fixEydTypo: true,
        normalizeChapterHeadings: true,
        fixCaptions: true,
        cleanDoubleSpaces: true,
      });
      setFixResult(res);
      setReport(res.afterReport);
      const nextBuf = await res.blob.arrayBuffer();
      setCurrentBuffer(nextBuf);
      setCurrentFileName(res.outputFileName);
      onSharedDocxChange?.({ buffer: nextBuf, fileName: res.outputFileName });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal memperbaiki file secara otomatis.');
    } finally {
      setFixing(false);
    }
  };

  const filteredChecks =
    report?.checks.filter((c) => (statusFilter === 'all' ? true : c.status === statusFilter)) || [];

  const templateGroups = [
    { cat: 'thesis', label: '1. Skripsi, Tesis & Disertasi' },
    { cat: 'prototype', label: '2. Prototipe (Software / Fisik / Desain)' },
    { cat: 'project', label: '3. Proyek (Bisnis / Kebijakan / Multimedia / Kasus)' },
    { cat: 'group', label: '4. Tugas Akhir Berkelompok' },
    { cat: 'seminar', label: '5. Pra-Sidang (Kolokium / Sempro & Makalah Semhas)' },
  ] as const;

  return (
    <div className="space-y-6">
      {/* Top Workbench: Dropzone + Configuration */}
      <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
        {/* Dropzone Card */}
        <div className="flex flex-col justify-between rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-7">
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
            className={`flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-6 py-10 text-center transition-all ${
              dragOver
                ? 'border-[#0B2545] bg-[#0B2545]/[0.03]'
                : 'border-slate-200 bg-slate-50/60 hover:border-slate-300 hover:bg-slate-50'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".docx"
              className="hidden"
              onChange={(e) => handleFile(e.target.files?.[0])}
            />
            {loading ? (
              <div className="flex flex-col items-center gap-3">
                <Loader2 className="h-8 w-8 animate-spin text-[#0B2545]" />
                <p className="text-[13px] font-semibold text-slate-700">
                  Memvalidasi 18 parameter PPTA IPB 2026...
                </p>
              </div>
            ) : (
              <>
                <div className="flex h-11 w-11 items-center justify-center rounded-xl bg-[#0B2545] text-white shadow-xs">
                  <Upload className="h-5 w-5" />
                </div>
                <p className="mt-3.5 text-[14px] font-semibold text-slate-900">
                  {currentFileName ? currentFileName : 'Unggah draft Microsoft Word (.docx)'}
                </p>
                <p className="mt-1 max-w-md text-[12px] text-slate-500">
                  {currentFileName
                    ? 'Klik atau seret file .docx lain untuk mengaudit ulang.'
                    : 'Seret & lepas file di sini atau klik untuk memilih. Diproses 100% lokal tanpa dikirim ke server.'}
                </p>
              </>
            )}
          </div>

          {/* Sample test links row */}
          <div className="mt-4 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3.5">
            <span className="text-[11.5px] font-medium text-slate-400">
              Belum punya file? Coba demo cepat:
            </span>
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                onClick={handleTestBrokenSample}
                disabled={loading}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 transition hover:border-slate-300 hover:bg-slate-50 disabled:opacity-50"
              >
                <FileWarning className="h-3.5 w-3.5 text-amber-600" />
                Coba Sampel Bermasalah
              </button>
              <button
                type="button"
                onClick={handleTestCompliantSample}
                disabled={loading}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 transition hover:border-slate-300 hover:bg-slate-50 disabled:opacity-50"
              >
                <FileCheck2 className="h-3.5 w-3.5 text-teal-600" />
                Uji Templat Resmi 2026
              </button>
            </div>
          </div>

          {error && (
            <div className="mt-3 flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs font-medium text-rose-800">
              <AlertCircle className="h-4 w-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}
        </div>

        {/* Acuan Pemeriksaan Card */}
        <div className="rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-5">
          <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
            <SlidersHorizontal className="h-4 w-4 text-slate-400" />
            <h2 className="text-[13px] font-semibold text-slate-900">Acuan Pemeriksaan</h2>
          </div>

          <div className="mt-4 space-y-3.5">
            <div>
              <label className="mb-1 block text-[12px] font-medium text-slate-600">
                Jenis Templat (16 Resmi &amp; Pra-Sidang)
              </label>
              <select
                value={templateId}
                onChange={(e) => updateAndRerun({ templateId: e.target.value as DocumentTemplateId })}
                className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
              >
                {templateGroups.map((g) => (
                  <optgroup key={g.cat} label={g.label}>
                    {Object.values(PPTA_TEMPLATES)
                      .filter((t) => t.category === g.cat)
                      .map((t) => (
                        <option key={t.id} value={t.id}>
                          {language === 'en' ? t.labelEn : t.labelId}
                        </option>
                      ))}
                  </optgroup>
                ))}
              </select>
            </div>

            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Bahasa Naskah
                </label>
                <select
                  value={language}
                  onChange={(e) => updateAndRerun({ language: e.target.value as DocumentLanguage })}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                >
                  <option value="id">Bahasa Indonesia</option>
                  <option value="en">English</option>
                </select>
              </div>
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Spasi Baris
                </label>
                <select
                  value={spacingMode}
                  onChange={(e) => updateAndRerun({ spacingMode: e.target.value as SpacingMode })}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                >
                  {(Object.keys(PPTA_SPECS.spacing) as SpacingMode[]).map((k) => (
                    <option key={k} value={k}>
                      {PPTA_SPECS.spacing[k].label}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="mb-1 block text-[12px] font-medium text-slate-600">
                Margin Halaman
              </label>
              <select
                value={marginMode}
                onChange={(e) => updateAndRerun({ marginMode: e.target.value as MarginMode })}
                className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
              >
                {(Object.keys(PPTA_SPECS.margins) as MarginMode[]).map((k) => (
                  <option key={k} value={k}>
                    {PPTA_SPECS.margins[k].label}
                  </option>
                ))}
              </select>
            </div>
          </div>
        </div>
      </div>

      {/* Auto-Fix Success Strip */}
      {fixResult && (
        <div className="flex flex-col gap-4 rounded-2xl border border-teal-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] md:flex-row md:items-center md:justify-between">
          <div className="flex items-start gap-3.5">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-teal-50 text-teal-700">
              <Sparkles className="h-5 w-5" />
            </div>
            <div>
              <div className="flex flex-wrap items-center gap-2">
                <h3 className="text-[15px] font-bold text-slate-900">
                  Auto-Fix Selesai — Skor Naik{' '}
                  <span className="text-slate-400 line-through">
                    {fixResult.beforeReport?.overallScore ?? 0}%
                  </span>{' '}
                  <ArrowRight className="inline h-3.5 w-3.5 text-teal-600" />{' '}
                  <span className="text-teal-700">{fixResult.afterReport.overallScore}%</span>
                </h3>
              </div>
              <p className="mt-1 text-[12px] text-slate-600">
                {fixResult.changes.sectionsFixed} section A4 &amp; mirror •{' '}
                {fixResult.changes.fontsStandardized} font → TNR •{' '}
                {fixResult.changes.chaptersNormalized} judul bab •{' '}
                {fixResult.changes.citationsFixed} sitasi CSE •{' '}
                {fixResult.changes.supplement4Fixed} satuan SI •{' '}
                {fixResult.changes.eydFixed} kata baku EYD V •{' '}
                {fixResult.changes.captionsFixed} caption
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => saveAs(fixResult.blob, fixResult.outputFileName)}
            className="inline-flex shrink-0 items-center justify-center gap-2 rounded-xl bg-[#0F766E] px-5 py-2.5 text-[13px] font-semibold text-white shadow-xs transition hover:bg-[#0B5D56]"
          >
            <Download className="h-4 w-4" />
            Download .docx Hasil Fix
          </button>
        </div>
      )}

      {/* Compliance Report Dashboard */}
      {report && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
            {/* Score & Primary Action */}
            <div className="flex flex-col items-center justify-between rounded-2xl border border-slate-200/80 bg-white p-6 text-center shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-4">
              <div className="flex flex-col items-center">
                <ScoreRing score={report.overallScore} />
                <div className="mt-3 text-[15px] font-bold text-slate-900">{report.grade}</div>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  {PPTA_TEMPLATES[report.templateId].shortLabel} ({report.language.toUpperCase()}) •{' '}
                  {PPTA_SPECS.spacing[report.spacingMode].multiplier} Spasi
                </p>
              </div>

              <div className="mt-5 w-full space-y-2">
                {report.autoFixableCount > 0 && (
                  <button
                    type="button"
                    onClick={handleOneClickAutoFix}
                    disabled={fixing}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-xl bg-[#0B2545] px-4 py-2.5 text-[13px] font-semibold text-white shadow-xs transition hover:bg-[#133866] disabled:opacity-50"
                  >
                    {fixing ? (
                      <Loader2 className="h-4 w-4 animate-spin" />
                    ) : (
                      <Wand2 className="h-4 w-4" />
                    )}
                    Auto-Fix {report.autoFixableCount} Pelanggaran
                  </button>
                )}
                {onGoToFormatter && (
                  <button
                    type="button"
                    onClick={onGoToFormatter}
                    className="inline-flex w-full items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[12px] font-medium text-slate-600 transition hover:bg-slate-50 hover:text-slate-900"
                  >
                    Opsi Detail di Auto-Formatter
                    <ArrowRight className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            </div>

            {/* Summary Metrics & Document Metadata */}
            <div className="flex flex-col justify-between rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-8">
              <div>
                <h3 className="text-[12px] font-semibold uppercase tracking-wider text-slate-400">
                  Ringkasan Audit 18 Parameter
                </h3>
                <div className="mt-3 grid grid-cols-3 gap-3">
                  <div className="rounded-xl border border-slate-200/70 bg-slate-50/50 p-3.5">
                    <div className="flex items-center gap-1.5 text-[12px] font-medium text-slate-500">
                      <span className="h-2 w-2 rounded-full bg-teal-600" />
                      Lulus
                    </div>
                    <div className="mt-1 text-2xl font-extrabold tabular-nums text-slate-900">
                      {report.passedCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200/70 bg-slate-50/50 p-3.5">
                    <div className="flex items-center gap-1.5 text-[12px] font-medium text-slate-500">
                      <span className="h-2 w-2 rounded-full bg-amber-500" />
                      Peringatan
                    </div>
                    <div className="mt-1 text-2xl font-extrabold tabular-nums text-slate-900">
                      {report.warningCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-slate-200/70 bg-slate-50/50 p-3.5">
                    <div className="flex items-center gap-1.5 text-[12px] font-medium text-slate-500">
                      <span className="h-2 w-2 rounded-full bg-rose-600" />
                      Perlu Diperbaiki
                    </div>
                    <div className="mt-1 text-2xl font-extrabold tabular-nums text-slate-900">
                      {report.failedCount}
                    </div>
                  </div>
                </div>
              </div>

              <div className="mt-5 grid grid-cols-2 gap-x-5 gap-y-3 border-t border-slate-100 pt-4 text-[12px] sm:grid-cols-3">
                <div>
                  <span className="text-slate-400">Kertas &amp; Mirror</span>
                  <p className="mt-0.5 font-semibold text-slate-800">
                    {report.stats.detectedPaper} ({report.stats.mirrorMarginsEnabled ? 'Bolak-Balik' : '1 Muka'})
                  </p>
                </div>
                <div>
                  <span className="text-slate-400">Font Dominan</span>
                  <p className="mt-0.5 truncate font-semibold text-slate-800">
                    {report.stats.detectedFonts[0] || '-'}
                  </p>
                </div>
                <div>
                  <span className="text-slate-400">Ukuran / Spasi</span>
                  <p className="mt-0.5 font-semibold text-slate-800">
                    {report.stats.detectedBodySizePt} • {report.stats.detectedSpacing}
                  </p>
                </div>
                <div className="col-span-2">
                  <span className="text-slate-400">Margin Terdeteksi</span>
                  <p className="mt-0.5 font-semibold text-slate-800">{report.stats.detectedMargins}</p>
                </div>
                <div>
                  <span className="text-slate-400">Volume Naskah</span>
                  <p className="mt-0.5 font-semibold tabular-nums text-slate-800">
                    {report.stats.wordCount.toLocaleString('id-ID')} kata (~{report.stats.estimatedPages} hal)
                  </p>
                </div>
              </div>
            </div>
          </div>

          {/* Detailed 18-Parameter Checklist */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
            <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
              <div>
                <h3 className="text-[15px] font-bold text-slate-900">
                  Detail 18 Parameter Validasi
                </h3>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  Tata letak, Deklarasi AI, Abstrak, Satuan SI, Gambar 300 DPI, Sitasi CSE &amp; EYD V.
                </p>
              </div>
              <div className="inline-flex rounded-xl bg-slate-100/90 p-1">
                {(
                  [
                    ['all', `Semua (${report.checks.length})`],
                    ['fail', `Gagal (${report.failedCount})`],
                    ['warning', `Peringatan (${report.warningCount})`],
                    ['pass', `Lulus (${report.passedCount})`],
                  ] as const
                ).map(([val, label]) => (
                  <button
                    key={val}
                    type="button"
                    onClick={() => setStatusFilter(val)}
                    className={`rounded-lg px-3 py-1.5 text-[12px] font-semibold transition ${
                      statusFilter === val
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-500 hover:text-slate-800'
                    }`}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </div>

            <div className="divide-y divide-slate-100">
              {filteredChecks.map((item) => (
                <div key={item.id} className="py-4 first:pt-4 last:pb-0">
                  <div className="flex items-start gap-3.5">
                    <div className="mt-0.5 shrink-0">
                      {item.status === 'pass' && <CheckCircle2 className="h-[18px] w-[18px] text-teal-600" />}
                      {item.status === 'warning' && <AlertTriangle className="h-[18px] w-[18px] text-amber-500" />}
                      {item.status === 'fail' && <AlertCircle className="h-[18px] w-[18px] text-rose-600" />}
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-center gap-2">
                        <h4 className="text-[13.5px] font-semibold text-slate-900">{item.title}</h4>
                        <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-500">
                          {item.category}
                        </span>
                        {item.autoFixable && item.status !== 'pass' && (
                          <span className="inline-flex items-center gap-1 rounded-md bg-[#0B2545]/[0.07] px-2 py-0.5 text-[11px] font-semibold text-[#0B2545]">
                            <Wand2 className="h-3 w-3" />
                            Auto-Fix
                          </span>
                        )}
                      </div>

                      <div className="mt-2 grid grid-cols-1 gap-2 text-[12px] sm:grid-cols-2">
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 text-slate-700">
                          <span className="font-medium text-slate-400">Standar: </span>
                          {item.expected}
                        </div>
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 text-slate-700">
                          <span className="font-medium text-slate-400">Terdeteksi: </span>
                          {item.actual}
                        </div>
                      </div>

                      {item.status !== 'pass' && (
                        <p className="mt-2 text-[12px] text-slate-600">
                          <span className="font-semibold text-slate-900">Saran:</span> {item.recommendation}
                        </p>
                      )}

                      {item.samples && item.samples.length > 0 && (
                        <ul className="mt-2 space-y-1 rounded-lg border border-slate-200/70 bg-slate-50/50 px-3 py-2 font-mono text-[11px] text-slate-600">
                          {item.samples.map((s, idx) => (
                            <li key={idx}>• {s}</li>
                          ))}
                        </ul>
                      )}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
