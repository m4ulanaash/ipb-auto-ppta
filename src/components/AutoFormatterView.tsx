import React, { useRef, useState } from 'react';
import { saveAs } from 'file-saver';
import {
  AlertCircle,
  ArrowRight,
  CheckCircle2,
  Download,
  FileCheck2,
  FileCode2,
  FileUp,
  Loader2,
  SlidersHorizontal,
  Sparkles,
} from 'lucide-react';
import type { SharedDocxFile } from '../App';
import {
  FormatResult,
  formatDocxToPpta,
  formatPlainTextToPpta,
} from '../engine/pptaFormatter';
import {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  SpacingMode,
} from '../engine/pptaRules';
import { DiffReviewPanel } from './DiffReviewPanel';
import { ScoreRing } from './ScoreRing';

const SAMPLE_RAW_MARKDOWN = `# BAB I PENDAHULUAN

## 1.1 Latar Belakang
Ketahanan pangan nasional sejak tahun 2000an memerlukan dukungan sistem pemantauan lahan pertanian berbasis teknologi informasi yang akurat (Wijaya, 2024). Penelitian oleh Santoso dkk. 2023 serta studi kolaboratif (Rahmawati & Putra, 2022) pada bab ke 4 mencatat analisa sensor 50Hz pada suhu 20oC dengan beban uji 25kg dan gaya 100N terhadap 3.764 titik pengamatan.

## 1.2 Tujuan
Penelitian ini bertujuan merancang sistem pemformatan naskah otomatis yang mematuhi seluruh ketentuan Pedoman Penyajian Tugas Akhir (PPTA) IPB University 2026.

# BAB II METODE

## 2.1 Waktu dan Tempat
Kegiatan penelitian dilaksanakan pada semester genap di Kampus IPB Dramaga, Bogor.

Tabel 1. Ringkasan parameter standar PPTA IPB 2026 yang diuji pada sistem.

# BAB III HASIL DAN PEMBAHASAN

## 3.1 Kinerja Pemformatan Otomatis
Hasil pengujian menunjukkan seluruh dokumen mengalami peningkatan kepatuhan format, sitasi CSE 9th, kata baku EYD V, dan penulisan satuan SI Suplemen 4 secara signifikan.

# DAFTAR PUSTAKA
Rahmawati S, Putra H. 2022. Metodologi Penelitian Ilmiah Modern. Bogor (ID): IPB Pr.
Santoso B, Pratama R, Lestari D. 2023. Evaluasi kepatuhan sitasi nama-tahun. Jurnal Teknologi Informasi Indonesia 8(1):45-54.
Wijaya A. 2024. Otomatisasi penjaminan mutu dokumen akademik. Jurnal Ilmu Komputer dan Agri-Informatika 11(2):112-124.`;

interface AutoFormatterViewProps {
  sharedDocx?: SharedDocxFile | null;
  onSharedDocxChange?: (file: SharedDocxFile | null) => void;
}

export const AutoFormatterView: React.FC<AutoFormatterViewProps> = ({
  sharedDocx,
  onSharedDocxChange,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [inputMode, setInputMode] = useState<'file' | 'text'>('file');

  const [language, setLanguage] = useState<DocumentLanguage>('id');
  const [templateId, setTemplateId] = useState<DocumentTemplateId>('skripsi_saintek');
  const [spacingMode, setSpacingMode] = useState<SpacingMode>('final_1.0');
  const [marginMode, setMarginMode] = useState<MarginMode>('mirror_4333');

  const [fixCitations, setFixCitations] = useState(true);
  const [fixSupplement4, setFixSupplement4] = useState(true);
  const [fixEydTypo, setFixEydTypo] = useState(true);
  const [normalizeChapterHeadings, setNormalizeChapterHeadings] = useState(true);
  const [fixCaptions, setFixCaptions] = useState(true);
  const [cleanDoubleSpaces, setCleanDoubleSpaces] = useState(true);
  const [formatOpenTables, setFormatOpenTables] = useState(true);
  const [fixBibliographySup9, setFixBibliographySup9] = useState(true);
  const [sortKeywords, setSortKeywords] = useState(true);

  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [rawText, setRawText] = useState<string>(SAMPLE_RAW_MARKDOWN);
  const [textFileName, setTextFileName] = useState<string>('draft-skripsi-ipb-2026');
  const [lastOriginalBuffer, setLastOriginalBuffer] = useState<ArrayBuffer | null>(null);
  const [lastOriginalRawText, setLastOriginalRawText] = useState<string | undefined>(undefined);

  const [processing, setProcessing] = useState(false);
  const [result, setResult] = useState<FormatResult | null>(null);
  const [error, setError] = useState<string | null>(null);

  const handleRunFormat = async () => {
    setProcessing(true);
    setError(null);
    setResult(null);
    const commonOpts = {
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
      sortKeywords,
    };

    try {
      if (inputMode === 'file') {
        if (selectedFile) {
          const nameLower = selectedFile.name.toLowerCase();
          if (nameLower.endsWith('.docx')) {
            const ab = await selectedFile.arrayBuffer();
            setLastOriginalBuffer(ab);
            setLastOriginalRawText(undefined);
            onSharedDocxChange?.({ buffer: ab, fileName: selectedFile.name });
            setResult(await formatDocxToPpta(ab, { ...commonOpts, fileName: selectedFile.name }));
          } else if (nameLower.endsWith('.md') || nameLower.endsWith('.txt')) {
            const content = await selectedFile.text();
            setLastOriginalBuffer(null);
            setLastOriginalRawText(content);
            setResult(await formatPlainTextToPpta(content, { ...commonOpts, fileName: selectedFile.name }));
          } else {
            throw new Error('Format file tidak didukung. Gunakan .docx, .md, atau .txt.');
          }
        } else if (sharedDocx) {
          setLastOriginalBuffer(sharedDocx.buffer);
          setLastOriginalRawText(undefined);
          setResult(
            await formatDocxToPpta(sharedDocx.buffer, {
              ...commonOpts,
              fileName: sharedDocx.fileName,
            }),
          );
        } else {
          throw new Error('Pilih file .docx, .md, atau .txt terlebih dahulu.');
        }
      } else {
        if (!rawText.trim()) {
          throw new Error('Masukkan teks atau Markdown draft terlebih dahulu.');
        }
        setLastOriginalBuffer(null);
        setLastOriginalRawText(rawText);
        setResult(
          await formatPlainTextToPpta(rawText, {
            ...commonOpts,
            fileName: textFileName || 'naskah-ppta-2026',
          }),
        );
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal memformat dokumen.');
    } finally {
      setProcessing(false);
    }
  };

  const toggleOptions = [
    {
      label: 'Sitasi CSE 9th (Suplemen 7–8)',
      desc: '(Nama, 2024) → (Nama 2024), dkk. → et al., & → dan/and',
      checked: fixCitations,
      onChange: setFixCitations,
    },
    {
      label: 'Angka & Satuan SI (Suplemen 4)',
      desc: '20oC → 20 °C, 100N → 100 N, ke 4 → ke-4, 3.764 → 3764',
      checked: fixSupplement4,
      onChange: setFixSupplement4,
    },
    {
      label: 'Auto-Fix Kata Baku EYD V',
      desc: 'analisa → analisis, resiko → risiko, aktifitas → aktivitas, praktek → praktik',
      checked: fixEydTypo,
      onChange: setFixEydTypo,
    },
    {
      label: 'Normalisasi Judul Bab & Subbab',
      desc: 'Hapus awalan BAB/CHAPTER, H1 14pt Kapital (+24pt), H3 non-bold',
      checked: normalizeChapterHeadings,
      onChange: setNormalizeChapterHeadings,
    },
    {
      label: 'Caption Tabel & Gambar (Suplemen 5–6)',
      desc: 'Hapus titik nomor/akhir tabel & jarak 2 spasi ke teks utama',
      checked: fixCaptions,
      onChange: setFixCaptions,
    },
    {
      label: 'Tabel Terbuka 3-Garis (Suplemen 5)',
      desc: 'Hapus garis vertikal, header berulang lintas halaman, padding 3 pt',
      checked: formatOpenTables,
      onChange: setFormatOpenTables,
    },
    {
      label: 'Daftar Pustaka & Kata Kunci (Sup. 8–9)',
      desc: 'Auto-italic et al., singkat penerbit resmi & urutkan Kata kunci A–Z',
      checked: fixBibliographySup9 && sortKeywords,
      onChange: (v: boolean) => {
        setFixBibliographySup9(v);
        setSortKeywords(v);
      },
    },
    {
      label: 'Bersihkan Spasi Ganda',
      desc: 'Hapus kelebihan spasi tidak sengaja di antara kata',
      checked: cleanDoubleSpaces,
      onChange: setCleanDoubleSpaces,
    },
  ];

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
        {/* Left: Input Area */}
        <div className="flex flex-col rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-7">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
            <div className="inline-flex rounded-xl bg-slate-100/90 p-1">
              <button
                type="button"
                onClick={() => setInputMode('file')}
                className={`inline-flex items-center gap-2 rounded-lg px-3.5 py-1.5 text-[12.5px] font-semibold transition ${
                  inputMode === 'file'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                <FileUp className="h-3.5 w-3.5" />
                Upload File (.docx / .md)
              </button>
              <button
                type="button"
                onClick={() => setInputMode('text')}
                className={`inline-flex items-center gap-2 rounded-lg px-3.5 py-1.5 text-[12.5px] font-semibold transition ${
                  inputMode === 'text'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                <FileCode2 className="h-3.5 w-3.5" />
                Paste Teks / Markdown
              </button>
            </div>

            {inputMode === 'text' && (
              <button
                type="button"
                onClick={() => setRawText(SAMPLE_RAW_MARKDOWN)}
                className="text-[12px] font-semibold text-[#0B2545] hover:underline"
              >
                Muat Contoh Draft
              </button>
            )}
          </div>

          {inputMode === 'file' ? (
            <div className="mt-4 flex flex-1 flex-col">
              {sharedDocx && !selectedFile && (
                <div className="mb-3 flex items-center gap-2.5 rounded-xl border border-teal-200/80 bg-teal-50/50 px-3.5 py-2.5 text-[12px] text-teal-900">
                  <FileCheck2 className="h-4 w-4 shrink-0 text-teal-700" />
                  <span>
                    File tersinkron dari Checker: <strong>{sharedDocx.fileName}</strong> — siap langsung diformat!
                  </span>
                </div>
              )}

              <div
                onClick={() => fileInputRef.current?.click()}
                className="flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed border-slate-200 bg-slate-50/60 px-6 py-12 text-center transition hover:border-slate-300 hover:bg-slate-50"
              >
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".docx,.md,.txt"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0] || null;
                    setSelectedFile(f);
                    setError(null);
                    setResult(null);
                  }}
                />
                <div className="flex h-11 w-11 items-center justify-center rounded-xl bg-[#0B2545] text-white shadow-xs">
                  <FileUp className="h-5 w-5" />
                </div>
                <p className="mt-3.5 text-[14px] font-semibold text-slate-900">
                  {selectedFile
                    ? selectedFile.name
                    : sharedDocx
                      ? `File tersinkron dari Checker: ${sharedDocx.fileName}`
                      : 'Pilih file .docx, .md, atau .txt'}
                </p>
                <p className="mt-1 max-w-md text-[12px] text-slate-500">
                  {selectedFile
                    ? `${(selectedFile.size / 1024).toFixed(1)} KB — siap diformat sesuai standar PPTA 2026.`
                    : sharedDocx
                      ? 'Siap langsung diformat tanpa perlu upload ulang! Klik area ini jika ingin mengganti file.'
                      : 'Gambar, tabel, persamaan matematika & blok Courier New tetap terjaga aman.'}
                </p>
              </div>
            </div>
          ) : (
            <div className="mt-4 flex flex-1 flex-col space-y-3">
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Nama File Output
                </label>
                <input
                  type="text"
                  value={textFileName}
                  onChange={(e) => setTextFileName(e.target.value)}
                  placeholder="draft-skripsi-ipb-2026"
                  className="w-full max-w-xs rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                />
              </div>
              <div className="flex-1">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Isi Naskah (Markdown / Plain Text)
                </label>
                <textarea
                  value={rawText}
                  onChange={(e) => setRawText(e.target.value)}
                  rows={14}
                  placeholder="Tempel teks atau Markdown draft Anda..."
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 font-mono text-[12px] leading-relaxed text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                />
              </div>
            </div>
          )}

          {error && (
            <div className="mt-4 flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs font-medium text-rose-800">
              <AlertCircle className="h-4 w-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}
        </div>

        {/* Right: Formatter Options */}
        <div className="flex flex-col justify-between rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-5">
          <div className="space-y-4">
            <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
              <SlidersHorizontal className="h-4 w-4 text-slate-400" />
              <h3 className="text-[13px] font-semibold text-slate-900">Pengaturan Format</h3>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">Bahasa</label>
                <select
                  value={language}
                  onChange={(e) => setLanguage(e.target.value as DocumentLanguage)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[12.5px] font-medium text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                >
                  <option value="id">Indonesia</option>
                  <option value="en">English</option>
                </select>
              </div>
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">Templat</label>
                <select
                  value={templateId}
                  onChange={(e) => setTemplateId(e.target.value as DocumentTemplateId)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[12.5px] font-medium text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                >
                  {Object.values(PPTA_TEMPLATES).map((t) => (
                    <option key={t.id} value={t.id}>
                      {t.shortLabel}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">Spasi Baris</label>
                <select
                  value={spacingMode}
                  onChange={(e) => setSpacingMode(e.target.value as SpacingMode)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[12.5px] font-medium text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                >
                  {(Object.keys(PPTA_SPECS.spacing) as SpacingMode[]).map((k) => (
                    <option key={k} value={k}>
                      {PPTA_SPECS.spacing[k].label}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="mb-1 block text-[12px] font-medium text-slate-600">Margin</label>
                <select
                  value={marginMode}
                  onChange={(e) => setMarginMode(e.target.value as MarginMode)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[12.5px] font-medium text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                >
                  {(Object.keys(PPTA_SPECS.margins) as MarginMode[]).map((k) => (
                    <option key={k} value={k}>
                      {PPTA_SPECS.margins[k].label}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div className="space-y-1.5 border-t border-slate-100 pt-3.5">
              <div className="pb-1 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                Otomatisasi Perbaikan
              </div>
              {toggleOptions.map((opt) => (
                <label
                  key={opt.label}
                  className="flex cursor-pointer items-start gap-3 rounded-xl px-2.5 py-2 transition hover:bg-slate-50"
                >
                  <input
                    type="checkbox"
                    checked={opt.checked}
                    onChange={(e) => opt.onChange(e.target.checked)}
                    className="mt-0.5 h-4 w-4 rounded border-slate-300 text-[#0B2545] focus:ring-[#0B2545]"
                  />
                  <div className="min-w-0">
                    <div className="text-[12.5px] font-semibold text-slate-800">{opt.label}</div>
                    <div className="text-[11px] text-slate-500">{opt.desc}</div>
                  </div>
                </label>
              ))}
            </div>
          </div>

          <button
            type="button"
            onClick={handleRunFormat}
            disabled={processing}
            className="mt-5 inline-flex w-full items-center justify-center gap-2 rounded-xl bg-[#0B2545] px-5 py-3 text-[13px] font-semibold text-white shadow-xs transition hover:bg-[#133866] disabled:opacity-50"
          >
            {processing ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <Sparkles className="h-4 w-4" />
            )}
            {processing ? 'Memformat Dokumen...' : 'Format Sekarang ke PPTA IPB 2026'}
          </button>
        </div>
      </div>

      {/* Result Panel + Detailed Diff Review */}
      {result && (
        <div className="space-y-5">
          <div className="rounded-2xl border border-teal-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
            <div className="flex flex-col gap-6 md:flex-row md:items-center md:justify-between">
              <div className="flex flex-wrap items-center gap-5">
                {result.beforeReport && (
                  <div className="flex items-center gap-3.5">
                    <ScoreRing score={result.beforeReport.overallScore} size={90} strokeWidth={7} label="Sebelum" />
                    <ArrowRight className="h-5 w-5 text-slate-400" />
                  </div>
                )}
                <ScoreRing score={result.afterReport.overallScore} size={106} strokeWidth={8} label="Sesudah" />
                <div>
                  <div className="inline-flex items-center gap-1.5 text-[12px] font-semibold text-teal-700">
                    <CheckCircle2 className="h-4 w-4" />
                    Dokumen Siap Diunduh
                  </div>
                  <h3 className="mt-1 text-[16px] font-bold text-slate-900">{result.outputFileName}</h3>
                  <p className="mt-0.5 text-[12px] text-slate-500">
                    A4 • {PPTA_SPECS.margins[marginMode].mirror ? 'Mirror Bolak-Balik' : '1 Muka'} • Times New Roman 12/14pt • Spasi {PPTA_SPECS.spacing[spacingMode].multiplier}
                  </p>
                </div>
              </div>

              <button
                type="button"
                onClick={() => saveAs(result.blob, result.outputFileName)}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-[#0F766E] px-5 py-3 text-[13px] font-semibold text-white shadow-xs transition hover:bg-[#0B5D56]"
              >
                <Download className="h-4 w-4" />
                Download .docx Hasil Format
              </button>
            </div>

            <div className="mt-5 grid grid-cols-2 gap-2.5 border-t border-slate-100 pt-5 sm:grid-cols-5 lg:grid-cols-10">
              {[
                ['Section A4', result.changes.sectionsFixed],
                ['Run → TNR', result.changes.fontsStandardized],
                ['Paragraf', result.changes.paragraphsFormatted],
                ['Judul Bab', result.changes.chaptersNormalized],
                ['Sitasi CSE', result.changes.citationsFixed],
                ['et al. Italic', result.changes.etAlItalicized],
                ['Angka & SI', result.changes.supplement4Fixed],
                ['EYD V', result.changes.eydFixed],
                ['Tabel Terbuka', result.changes.tablesFormattedOpen],
                ['Sup. 9 / Kw', result.changes.publishersAbbreviated + result.changes.keywordsSorted],
              ].map(([label, val]) => (
                <div key={String(label)} className="rounded-xl border border-slate-100 bg-slate-50/70 p-3">
                  <div className="text-[11px] font-medium text-slate-500">{label}</div>
                  <div className="mt-0.5 text-lg font-extrabold tabular-nums text-slate-900">{val}</div>
                </div>
              ))}
            </div>
          </div>

          <DiffReviewPanel
            result={result}
            originalFileName={
              inputMode === 'file'
                ? selectedFile?.name || sharedDocx?.fileName
                : `${textFileName || 'naskah-ppta-2026'}.md`
            }
            originalBuffer={lastOriginalBuffer}
            originalRawText={lastOriginalRawText}
          />
        </div>
      )}
    </div>
  );
};
