import React, { useEffect, useMemo, useRef, useState } from 'react';
import { saveAs } from 'file-saver';
import {
  BookMarked,
  Bot,
  CheckCircle2,
  Copy,
  Download,
  Eye,
  FileArchive,
  FileJson,
  FileText,
  FileUp,
  Globe,
  GraduationCap,
  Languages,
  Loader2,
  Plus,
  Printer,
  RotateCcw,
  Search,
  Sparkles,
  Table2,
  Trash2,
  Upload,
  UserCheck,
  Users,
} from 'lucide-react';
import { searchReferencesByQuery } from '../engine/crossrefClient';
import {
  buildSmartFileName,
  exportReferencesToBibtex,
  generateOverleafLatexZip,
  parseBibtexToReferences,
} from '../engine/latexExporter';
import {
  PptaTemplateData,
  generatePptaTemplateDocx,
  getDefaultChaptersForTemplate,
  getDefaultTemplateData,
} from '../engine/pptaGenerator';
import { translateAbstractBundle } from '../engine/translator';
import {
  DocumentLanguage,
  DocumentTemplateId,
  IPB_FACULTIES,
  MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  PresentationMode,
  ReferenceEntry,
  ReferenceType,
  SpacingMode,
  abbreviatePublisherSupplement9,
  countContentWordsExcludingPrepositions,
  countWords,
  formatBibliographyCSE,
  formatInTextCitationCSE,
  sortKeywordsAlphabetically,
} from '../engine/pptaRules';

type BuilderStep = 'meta' | 'ai_approval' | 'front2026' | 'chapters' | 'references';
type PreviewPage = 'cover' | 'declaration' | 'highlights' | 'abstract' | 'approval' | 'chapter1' | 'bibliography';

const STORAGE_KEY = 'ipb_auto_ppta_2026_state_v1';

export const TemplateBuilderView: React.FC = () => {
  const [data, setData] = useState<PptaTemplateData>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        return { ...getDefaultTemplateData(), ...parsed };
      }
    } catch {
      // ignore storage errors
    }
    return getDefaultTemplateData();
  });

  const [step, setStep] = useState<BuilderStep>('meta');
  const [previewPage, setPreviewPage] = useState<PreviewPage>('cover');
  const [downloading, setDownloading] = useState(false);
  const [downloadingLatex, setDownloadingLatex] = useState(false);
  const [translatingAbs, setTranslatingAbs] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const bibFileInputRef = useRef<HTMLInputElement>(null);
  const jsonFileInputRef = useRef<HTMLInputElement>(null);
  const [bibImportStatus, setBibImportStatus] = useState<string | null>(null);
  const [backupStatus, setBackupStatus] = useState<string | null>(null);
  const [crQuery, setCrQuery] = useState('');
  const [crLoading, setCrLoading] = useState(false);
  const [crError, setCrError] = useState<string | null>(null);
  const [crResults, setCrResults] = useState<ReferenceEntry[]>([]);
  const [crAddedIds, setCrAddedIds] = useState<Record<string, boolean>>({});

  const [newRef, setNewRef] = useState<Omit<ReferenceEntry, 'id'>>({
    type: 'journal',
    authors: '',
    year: '2025',
    title: '',
    source: '',
    city: 'Bogor (ID)',
    volume: '',
    issue: '',
    pages: '',
    doiOrUrl: '',
    accessedDate: '',
  });

  // Auto-save to localStorage
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    } catch {
      // ignore quota errors
    }
  }, [data]);

  const isEn = data.language === 'en';
  const faculty = useMemo(
    () => IPB_FACULTIES.find((f) => f.code === data.facultyCode) || IPB_FACULTIES[0],
    [data.facultyCode],
  );
  const tpl = PPTA_TEMPLATES[data.templateId];

  const primaryTitle = isEn ? data.titleEn : data.titleId;
  const titleContentWords = useMemo(
    () => countContentWordsExcludingPrepositions(primaryTitle),
    [primaryTitle],
  );
  const gaTitleText = isEn ? data.graphicalAbstractTitleEn : data.graphicalAbstractTitleId;
  const gaTitleWords = useMemo(
    () => countContentWordsExcludingPrepositions(gaTitleText),
    [gaTitleText],
  );
  const abstractIdWords = useMemo(() => countWords(data.abstractId), [data.abstractId]);
  const abstractEnWords = useMemo(() => countWords(data.abstractEn), [data.abstractEn]);
  const sortedKwId = useMemo(() => sortKeywordsAlphabetically(data.keywordsId), [data.keywordsId]);
  const sortedKwEn = useMemo(() => sortKeywordsAlphabetically(data.keywordsEn), [data.keywordsEn]);
  const sortedRefs = useMemo(
    () =>
      [...data.references].sort((a, b) =>
        a.authors.localeCompare(b.authors, 'id', { sensitivity: 'base' }),
      ),
    [data.references],
  );

  const handleTemplateOrLangChange = (
    nextTplId: DocumentTemplateId,
    nextLang: DocumentLanguage,
  ) => {
    const spec = PPTA_TEMPLATES[nextTplId];
    setData((prev) => ({
      ...prev,
      templateId: nextTplId,
      language: nextLang,
      facultyCode:
        nextTplId !== prev.templateId ? spec.defaultFacultyCode : prev.facultyCode,
      chapters: getDefaultChaptersForTemplate(nextTplId, nextLang, prev.includeTinjauanPustaka),
    }));
  };

  const handleToggleTinjauanPustaka = (checked: boolean) => {
    setData((prev) => ({
      ...prev,
      includeTinjauanPustaka: checked,
      chapters: getDefaultChaptersForTemplate(prev.templateId, prev.language, checked),
    }));
  };

  const handleUpdateSubchapter = (
    chId: string,
    subId: string,
    field: 'title' | 'body',
    value: string,
  ) => {
    setData((prev) => ({
      ...prev,
      chapters: prev.chapters.map((ch) =>
        ch.id !== chId
          ? ch
          : {
              ...ch,
              subchapters: ch.subchapters.map((s) =>
                s.id !== subId ? s : { ...s, [field]: value },
              ),
            },
      ),
    }));
  };

  const handleAddSubchapter = (chId: string) => {
    setData((prev) => ({
      ...prev,
      chapters: prev.chapters.map((ch, idx) =>
        ch.id !== chId
          ? ch
          : {
              ...ch,
              subchapters: [
                ...ch.subchapters,
                {
                  id: `sub-${Date.now()}`,
                  number: `${idx + 1}.${ch.subchapters.length + 1}`,
                  title: prev.language === 'en' ? 'New Subchapter' : 'Subbab Baru',
                  body:
                    prev.language === 'en'
                      ? 'Write your academic elaboration here following IPB PPTA 2026 standards.'
                      : 'Tuliskan uraian akademik Anda di sini sesuai standar PPTA IPB 2026.',
                },
              ],
            },
      ),
    }));
  };

  const handleUpdateHighlight = (langKey: 'highlightsId' | 'highlightsEn', idx: number, val: string) => {
    setData((prev) => {
      const next = [...prev[langKey]];
      next[idx] = val;
      return { ...prev, [langKey]: next };
    });
  };

  const handleAddReference = () => {
    if (!newRef.authors.trim() || !newRef.title.trim()) return;
    setData((prev) => ({
      ...prev,
      references: [...prev.references, { ...newRef, id: `ref-${Date.now()}` }],
    }));
    setNewRef({
      type: newRef.type,
      authors: '',
      year: '2025',
      title: '',
      source: '',
      city: 'Bogor (ID)',
      volume: '',
      issue: '',
      pages: '',
      doiOrUrl: '',
      accessedDate: '',
    });
  };

  const handleDownloadDocx = async () => {
    setDownloading(true);
    try {
      const blob = await generatePptaTemplateDocx(data);
      saveAs(blob, buildSmartFileName(data, 'docx'));
    } finally {
      setDownloading(false);
    }
  };

  const handleDownloadLatexZip = async () => {
    setDownloadingLatex(true);
    try {
      const blob = await generateOverleafLatexZip(data);
      saveAs(blob, buildSmartFileName(data, 'zip'));
    } finally {
      setDownloadingLatex(false);
    }
  };

  const handleImportBibFile = async (file: File | undefined) => {
    if (!file) return;
    const text = await file.text();
    const parsed = parseBibtexToReferences(text);
    if (parsed.length === 0) {
      setBibImportStatus('Tidak ditemukan entri BibTeX (@article, @book, dll.) di file tersebut.');
      return;
    }
    setData((prev) => ({ ...prev, references: [...prev.references, ...parsed] }));
    setBibImportStatus(`Berhasil mengimpor ${parsed.length} referensi BibTeX ke format CSE PPTA IPB!`);
    setTimeout(() => setBibImportStatus(null), 4000);
    if (bibFileInputRef.current) bibFileInputRef.current.value = '';
  };

  const handleExportBib = () => {
    const bib = exportReferencesToBibtex(data.references);
    const blob = new Blob([bib], { type: 'text/plain;charset=utf-8' });
    saveAs(blob, buildSmartFileName(data, 'bib'));
  };

  const handleReset = () => {
    const fresh = getDefaultTemplateData();
    setData(fresh);
    localStorage.removeItem(STORAGE_KEY);
  };

  const handleExportJson = () => {
    const payload = JSON.stringify(
      { version: 'ipb-auto-ppta-2026-v1', exportedAt: new Date().toISOString(), data },
      null,
      2,
    );
    const blob = new Blob([payload], { type: 'application/json;charset=utf-8' });
    const safeNim = (data.nim || 'Draft').replace(/[^A-Za-z0-9_-]/g, '');
    saveAs(blob, `Backup_PPTA_IPB_${safeNim}.json`);
    setBackupStatus('Backup .json berhasil diunduh!');
    setTimeout(() => setBackupStatus(null), 3500);
  };

  const handleImportJson = async (file: File | undefined) => {
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const restored = parsed?.data && typeof parsed.data === 'object' ? parsed.data : parsed;
      if (!restored || typeof restored !== 'object' || !('titleId' in restored || 'authorName' in restored)) {
        setBackupStatus('File JSON tidak valid (bukan backup IPB Auto PPTA).');
        return;
      }
      setData({ ...getDefaultTemplateData(), ...restored });
      setBackupStatus(`Backup "${file.name}" berhasil dimuat kembali!`);
      setTimeout(() => setBackupStatus(null), 4000);
    } catch {
      setBackupStatus('Gagal membaca file backup .json.');
    } finally {
      if (jsonFileInputRef.current) jsonFileInputRef.current.value = '';
    }
  };

  const handleCrossrefSearch = async () => {
    if (!crQuery.trim()) return;
    setCrLoading(true);
    setCrError(null);
    try {
      const items = await searchReferencesByQuery(crQuery);
      setCrResults(items);
      if (items.length === 0) {
        setCrError('Tidak ditemukan artikel yang cocok di Crossref.');
      }
    } catch (e) {
      setCrError(e instanceof Error ? e.message : 'Gagal menghubungi Crossref API.');
      setCrResults([]);
    } finally {
      setCrLoading(false);
    }
  };

  const handleAddCrossrefResult = (ref: ReferenceEntry) => {
    setData((prev) => ({
      ...prev,
      references: [...prev.references, { ...ref, id: `ref-${Date.now()}-${Math.random().toString(36).slice(2, 6)}` }],
    }));
    setCrAddedIds((prev) => ({ ...prev, [ref.id]: true }));
  };

  const handleAutoTranslateInTemplate = async () => {
    setTranslatingAbs(true);
    try {
      const from: DocumentLanguage = data.language;
      const to: DocumentLanguage = from === 'id' ? 'en' : 'id';
      const res = await translateAbstractBundle({
        from,
        to,
        title: from === 'id' ? data.titleId : data.titleEn,
        abstractText: from === 'id' ? data.abstractId : data.abstractEn,
        keywords: from === 'id' ? sortedKwId : sortedKwEn,
        highlights: from === 'id' ? data.highlightsId : data.highlightsEn,
      });
      setData((prev) =>
        from === 'id'
          ? {
              ...prev,
              titleEn: res.title.toUpperCase(),
              abstractEn: res.abstractText,
              keywordsEn: res.keywords.join(', '),
              highlightsEn: res.highlights,
            }
          : {
              ...prev,
              titleId: res.title.toUpperCase(),
              abstractId: res.abstractText,
              keywordsId: res.keywords.join(', '),
              highlightsId: res.highlights,
            },
      );
    } finally {
      setTranslatingAbs(false);
    }
  };

  const copyCitation = (ref: ReferenceEntry) => {
    navigator.clipboard?.writeText(formatInTextCitationCSE(ref.authors, ref.year, data.language));
    setCopiedId(ref.id);
    setTimeout(() => setCopiedId(null), 1500);
  };

  const steps: { id: BuilderStep; label: string; icon: React.ReactNode }[] = [
    { id: 'meta', label: '1. Sampul', icon: <GraduationCap className="h-3.5 w-3.5" /> },
    { id: 'ai_approval', label: '2. Pengesahan', icon: <Bot className="h-3.5 w-3.5" /> },
    { id: 'front2026', label: '3. Abstrak', icon: <Sparkles className="h-3.5 w-3.5" /> },
    { id: 'chapters', label: '4. Bab', icon: <BookMarked className="h-3.5 w-3.5" /> },
    { id: 'references', label: '5. Pustaka', icon: <FileText className="h-3.5 w-3.5" /> },
  ];

  const templateGroups = [
    { cat: 'thesis', label: '1. Skripsi, Tesis & Disertasi' },
    { cat: 'prototype', label: '2. Prototipe (Software / Fisik / Desain)' },
    { cat: 'project', label: '3. Proyek (Bisnis / Kebijakan / Multimedia / Kasus)' },
    { cat: 'group', label: '4. Tugas Akhir Berkelompok' },
    { cat: 'seminar', label: '5. Pra-Sidang (Kolokium / Sempro & Makalah Semhas)' },
  ] as const;

  const isDigitalCover = data.presentationMode === 'digital_watermark';

  return (
    <div className="space-y-5">
      {/* Sleek Studio Action Toolbar */}
      <div className="flex flex-col gap-3.5 rounded-2xl border border-slate-200/80 bg-white px-5 py-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:flex-row lg:items-center lg:justify-between">
        <div className="min-w-0">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="truncate text-[16px] font-bold tracking-tight text-slate-900">
              {isEn ? tpl.labelEn : tpl.labelId}
            </h2>
            <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-semibold text-slate-500">
              Auto-Save
            </span>
          </div>
          {backupStatus && (
            <p className="mt-1 text-[12px] font-semibold text-teal-700">{backupStatus}</p>
          )}
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <input
            ref={jsonFileInputRef}
            type="file"
            accept=".json,application/json"
            className="hidden"
            onChange={(e) => handleImportJson(e.target.files?.[0])}
          />
          <div className="inline-flex items-center rounded-xl border border-slate-200 bg-slate-50/70 p-0.5">
            <button
              type="button"
              onClick={handleExportJson}
              className="inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1.5 text-[12px] font-medium text-slate-600 transition hover:bg-white hover:text-slate-900"
              title="Simpan seluruh isian proyek ke file .json"
            >
              <FileJson className="h-3.5 w-3.5" />
              Backup .json
            </button>
            <button
              type="button"
              onClick={() => jsonFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1.5 text-[12px] font-medium text-slate-600 transition hover:bg-white hover:text-slate-900"
              title="Muat kembali file backup .json"
            >
              <Upload className="h-3.5 w-3.5" />
              Restore
            </button>
            <button
              type="button"
              onClick={handleReset}
              className="inline-flex items-center gap-1 rounded-lg px-2.5 py-1.5 text-[12px] font-medium text-slate-500 transition hover:bg-white hover:text-slate-900"
              title="Reset ke contoh bawaan"
            >
              <RotateCcw className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1 rounded-lg px-2.5 py-1.5 text-[12px] font-medium text-slate-500 transition hover:bg-white hover:text-slate-900"
              title="Cetak / PDF"
            >
              <Printer className="h-3.5 w-3.5" />
            </button>
          </div>
          <button
            type="button"
            onClick={handleDownloadLatexZip}
            disabled={downloadingLatex}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[12.5px] font-semibold text-slate-800 shadow-2xs transition hover:border-slate-300 hover:bg-slate-50 disabled:opacity-50"
          >
            {downloadingLatex ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <FileArchive className="h-3.5 w-3.5 text-teal-700" />
            )}
            LaTeX .zip
          </button>
          <button
            type="button"
            onClick={handleDownloadDocx}
            disabled={downloading}
            className="inline-flex items-center gap-2 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white shadow-xs transition hover:bg-[#133866] disabled:opacity-50"
          >
            {downloading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}
            Download .docx
          </button>
        </div>
      </div>

      {/* Main Split Workspace */}
      <div className="grid grid-cols-1 gap-5 xl:grid-cols-12">
        {/* Left Editor Panel */}
        <div className="rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] xl:col-span-7">
          <div className="grid grid-cols-2 gap-1 rounded-xl bg-slate-100/90 p-1 sm:grid-cols-5">
            {steps.map((s) => (
              <button
                key={s.id}
                type="button"
                onClick={() => setStep(s.id)}
                className={`inline-flex items-center justify-center gap-1.5 rounded-lg px-2.5 py-2 text-[12px] font-semibold transition ${
                  step === s.id
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                {s.icon}
                <span className="truncate">{s.label}</span>
              </button>
            ))}
          </div>

          <div className="mt-5">
            {/* STEP 1: TEMPLATE, LANGUAGE, COVER */}
            {step === 'meta' && (
              <div className="space-y-4">
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                  <div>
                    <label className="flex items-center gap-1 text-xs font-semibold text-slate-700">
                      <Globe className="h-3.5 w-3.5 text-[#0F2B5B]" />
                      Bahasa Templat
                    </label>
                    <select
                      value={data.language}
                      onChange={(e) =>
                        handleTemplateOrLangChange(data.templateId, e.target.value as DocumentLanguage)
                      }
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    >
                      <option value="id">Bahasa Indonesia (Suplemen ID)</option>
                      <option value="en">English (Supplement EN)</option>
                    </select>
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-700">
                      Kategori &amp; Jenis Tugas Akhir (16 Templat Resmi Suplemen 1 + Pra-Sidang)
                    </label>
                    <select
                      value={data.templateId}
                      onChange={(e) =>
                        handleTemplateOrLangChange(e.target.value as DocumentTemplateId, data.language)
                      }
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    >
                      {templateGroups.map((g) => (
                        <optgroup key={g.cat} label={g.label}>
                          {Object.values(PPTA_TEMPLATES)
                            .filter((t) => t.category === g.cat)
                            .map((t) => (
                              <option key={t.id} value={t.id}>
                                {isEn ? t.labelEn : t.labelId}
                              </option>
                            ))}
                        </optgroup>
                      ))}
                    </select>
                  </div>
                </div>

                {/* Mode Penyajian 2026: Digital Watermark vs Physical Cover */}
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">
                      Mode Penyajian Sampul (PPTA 2026)
                    </label>
                    <select
                      value={data.presentationMode}
                      onChange={(e) =>
                        setData({ ...data, presentationMode: e.target.value as PresentationMode })
                      }
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    >
                      <option value="digital_watermark">
                        Digital Repositori (Latar Putih + Watermark IPB 50% — Utama)
                      </option>
                      <option value="physical_cover">
                        Cetak Fisik Opsional (Sampul Warna Fakultas 2026)
                      </option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700">
                      Fakultas / Sekolah (Daftar Resmi 2026)
                    </label>
                    <select
                      value={data.facultyCode}
                      onChange={(e) => {
                        const f = IPB_FACULTIES.find((x) => x.code === e.target.value);
                        setData({
                          ...data,
                          facultyCode: e.target.value,
                          degreeName: f?.defaultDegree || data.degreeName,
                        });
                      }}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    >
                      {IPB_FACULTIES.map((f) => (
                        <option key={f.code} value={f.code}>
                          {f.code} — {f.name} ({f.coverColorName})
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                {/* Title with Live 15-word Content Counter */}
                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-semibold text-slate-700">
                      Judul Bahasa Indonesia (maks. 15 kata non-preposisi, 3 baris segitiga terbalik)
                    </label>
                    <span
                      className={`rounded-full px-2 py-0.5 text-[11px] font-bold ${
                        titleContentWords <= 15
                          ? 'bg-emerald-50 text-emerald-700'
                          : 'bg-rose-50 text-rose-700'
                      }`}
                    >
                      {titleContentWords} / 15 kata inti
                    </span>
                  </div>
                  <textarea
                    rows={2}
                    value={data.titleId}
                    onChange={(e) => setData({ ...data, titleId: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                  />
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-700">
                    Judul Bahasa Inggris (untuk Abstract / Templat EN)
                  </label>
                  <textarea
                    rows={2}
                    value={data.titleEn}
                    onChange={(e) => setData({ ...data, titleEn: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                  />
                </div>

                {/* Author / Group Members */}
                {tpl.isGroup ? (
                  <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5">
                    <div className="flex items-center justify-between">
                      <span className="inline-flex items-center gap-1.5 text-xs font-bold text-[#0F2B5B]">
                        <Users className="h-3.5 w-3.5" />
                        Anggota Kelompok Tugas Akhir
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          setData((prev) => ({
                            ...prev,
                            groupMembers: [
                              ...prev.groupMembers,
                              { id: `gm-${Date.now()}`, name: 'Nama Anggota Baru', nim: 'G64012110XX' },
                            ],
                          }))
                        }
                        className="inline-flex items-center gap-1 rounded-lg bg-white px-2 py-1 text-[11px] font-semibold text-[#0F2B5B] ring-1 ring-slate-200"
                      >
                        <Plus className="h-3 w-3" /> Tambah Anggota
                      </button>
                    </div>
                    <div className="mt-2.5 space-y-2">
                      {data.groupMembers.map((gm, idx) => (
                        <div key={gm.id} className="grid grid-cols-12 gap-2">
                          <input
                            type="text"
                            value={gm.name}
                            onChange={(e) => {
                              const next = [...data.groupMembers];
                              next[idx] = { ...gm, name: e.target.value };
                              setData({ ...data, groupMembers: next, authorName: next[0]?.name || '' });
                            }}
                            className="col-span-7 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                          />
                          <input
                            type="text"
                            value={gm.nim}
                            onChange={(e) => {
                              const next = [...data.groupMembers];
                              next[idx] = { ...gm, nim: e.target.value };
                              setData({ ...data, groupMembers: next, nim: next[0]?.nim || '' });
                            }}
                            className="col-span-4 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs uppercase"
                          />
                          <button
                            type="button"
                            onClick={() =>
                              setData({
                                ...data,
                                groupMembers: data.groupMembers.filter((x) => x.id !== gm.id),
                              })
                            }
                            className="col-span-1 flex items-center justify-center text-slate-400 hover:text-rose-600"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                    <div className="sm:col-span-2">
                      <label className="block text-xs font-semibold text-slate-700">Nama Lengkap</label>
                      <input
                        type="text"
                        value={data.authorName}
                        onChange={(e) => setData({ ...data, authorName: e.target.value })}
                        className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-700">NIM</label>
                      <input
                        type="text"
                        value={data.nim}
                        onChange={(e) => setData({ ...data, nim: e.target.value })}
                        className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs uppercase focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                      />
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Program Studi</label>
                    <input
                      type="text"
                      value={data.studyProgram}
                      onChange={(e) => setData({ ...data, studyProgram: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Gelar</label>
                    <input
                      type="text"
                      value={data.degreeName}
                      onChange={(e) => setData({ ...data, degreeName: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Tahun</label>
                    <input
                      type="text"
                      value={data.year}
                      onChange={(e) => setData({ ...data, year: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs focus:border-[#0F2B5B] focus:bg-white focus:outline-none"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-3 border-t border-slate-100 pt-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Spasi Baris</label>
                    <select
                      value={data.spacingMode}
                      onChange={(e) => setData({ ...data, spacingMode: e.target.value as SpacingMode })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold"
                    >
                      {(Object.keys(PPTA_SPECS.spacing) as SpacingMode[]).map((k) => (
                        <option key={k} value={k}>
                          {PPTA_SPECS.spacing[k].label}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Margin Halaman</label>
                    <select
                      value={data.marginMode}
                      onChange={(e) => setData({ ...data, marginMode: e.target.value as MarginMode })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold"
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
            )}

            {/* STEP 2: 2026 AI DECLARATION & APPROVAL PAGE */}
            {step === 'ai_approval' && (
              <div className="space-y-4">
                <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-4">
                  <div className="flex items-center justify-between">
                    <span className="inline-flex items-center gap-1.5 text-xs font-bold text-indigo-950">
                      <Bot className="h-4 w-4 text-indigo-700" />
                      Deklarasi Penggunaan Kecerdasan Buatan / AI (Wajib PPTA 2026)
                    </span>
                    <label className="inline-flex cursor-pointer items-center gap-2 text-xs font-semibold text-indigo-900">
                      <input
                        type="checkbox"
                        checked={data.usedAi}
                        onChange={(e) => setData({ ...data, usedAi: e.target.checked })}
                        className="rounded border-indigo-300 text-indigo-700"
                      />
                      Menggunakan bantuan AI
                    </label>
                  </div>
                  {data.usedAi && (
                    <div className="mt-3 grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                      <div>
                        <label className="text-[11px] font-semibold text-indigo-900">Nama Alat / Layanan AI</label>
                        <input
                          type="text"
                          value={data.aiToolsUsed}
                          onChange={(e) => setData({ ...data, aiToolsUsed: e.target.value })}
                          placeholder="Mis. Grammarly, ChatGPT, Claude"
                          className="mt-1 w-full rounded-lg border border-indigo-200 bg-white px-3 py-1.5 text-xs"
                        />
                      </div>
                      <div>
                        <label className="text-[11px] font-semibold text-indigo-900">Alasan / Tujuan Penggunaan</label>
                        <input
                          type="text"
                          value={data.aiUsageReason}
                          onChange={(e) => setData({ ...data, aiUsageReason: e.target.value })}
                          placeholder="Mis. penyuntingan bahasa & cek ejaan"
                          className="mt-1 w-full rounded-lg border border-indigo-200 bg-white px-3 py-1.5 text-xs"
                        />
                      </div>
                    </div>
                  )}
                </div>

                {/* Tim Penguji (Halaman Genap) */}
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Tim Penguji 1</label>
                    <input
                      type="text"
                      value={data.examiner1Name}
                      onChange={(e) => setData({ ...data, examiner1Name: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Tim Penguji 2</label>
                    <input
                      type="text"
                      value={data.examiner2Name}
                      onChange={(e) => setData({ ...data, examiner2Name: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                </div>

                {/* Pembimbing */}
                <div className="grid grid-cols-1 gap-3 border-t border-slate-100 pt-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Pembimbing 1</label>
                    <input
                      type="text"
                      value={data.supervisor1Name}
                      onChange={(e) => setData({ ...data, supervisor1Name: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">NIP Pembimbing 1</label>
                    <input
                      type="text"
                      value={data.supervisor1Nip}
                      onChange={(e) => setData({ ...data, supervisor1Nip: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Pembimbing 2 (opsional)</label>
                    <input
                      type="text"
                      value={data.supervisor2Name}
                      onChange={(e) => setData({ ...data, supervisor2Name: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">NIP Pembimbing 2</label>
                    <input
                      type="text"
                      value={data.supervisor2Nip}
                      onChange={(e) => setData({ ...data, supervisor2Nip: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                </div>

                {/* Kaprodi & Kadep/Wadek */}
                <div className="grid grid-cols-1 gap-3 border-t border-slate-100 pt-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Ketua Program Studi</label>
                    <input
                      type="text"
                      value={data.headOfProdiName}
                      onChange={(e) => setData({ ...data, headOfProdiName: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">NIP Kaprodi</label>
                    <input
                      type="text"
                      value={data.headOfProdiNip}
                      onChange={(e) => setData({ ...data, headOfProdiNip: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div className="sm:col-span-2">
                    <label className="inline-flex cursor-pointer items-center gap-2 rounded-xl bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 ring-1 ring-slate-200">
                      <input
                        type="checkbox"
                        checked={data.showSecondOfficial !== false}
                        onChange={(e) => setData({ ...data, showSecondOfficial: e.target.checked })}
                        className="rounded border-slate-300 text-[#0F2B5B]"
                      />
                      Tampilkan Pejabat Kedua (Ketua Departemen / Wakil Dekan / Dekan — opsional per prodi)
                    </label>
                  </div>
                  {data.showSecondOfficial !== false && (
                    <>
                      <div>
                        <label className="block text-xs font-semibold text-slate-700">Ketua Departemen / Wadek / Dekan</label>
                        <input
                          type="text"
                          value={data.headOfDeptName}
                          onChange={(e) => setData({ ...data, headOfDeptName: e.target.value })}
                          className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-slate-700">NIP Kadep / Wadek / Dekan</label>
                        <input
                          type="text"
                          value={data.headOfDeptNip}
                          onChange={(e) => setData({ ...data, headOfDeptNip: e.target.value })}
                          className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                        />
                      </div>
                    </>
                  )}
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Tanggal Ujian</label>
                    <input
                      type="text"
                      value={data.examDate}
                      onChange={(e) => setData({ ...data, examDate: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700">Bulan &amp; Tahun Lulus</label>
                    <input
                      type="text"
                      value={data.graduationMonthYear}
                      onChange={(e) => setData({ ...data, graduationMonthYear: e.target.value })}
                      className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                    />
                  </div>
                </div>
              </div>
            )}

            {/* STEP 3: SOROTAN / HIGHLIGHTS, GRAPHICAL ABSTRACT, ABSTRACT (<=200 WORDS) */}
            {step === 'front2026' && (
              <div className="max-h-[540px] space-y-4 overflow-y-auto pr-1">
                {/* Sorotan (3-5 points, <=100 chars each) */}
                <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-bold text-[#0F2B5B]">
                      {isEn ? 'HIGHLIGHTS (3–5 points, max 100 chars/point)' : 'SOROTAN (3–5 poin, maks. 100 karakter/poin)'}
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        const key = isEn ? 'highlightsEn' : 'highlightsId';
                        if (data[key].length < 5) {
                          setData({ ...data, [key]: [...data[key], ''] });
                        }
                      }}
                      className="text-[11px] font-semibold text-[#0F2B5B] hover:underline"
                    >
                      + Tambah Poin
                    </button>
                  </div>
                  <div className="mt-2.5 space-y-2">
                    {(isEn ? data.highlightsEn : data.highlightsId).map((pt, i) => (
                      <div key={i} className="flex items-center gap-2">
                        <input
                          type="text"
                          value={pt}
                          onChange={(e) =>
                            handleUpdateHighlight(isEn ? 'highlightsEn' : 'highlightsId', i, e.target.value)
                          }
                          className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                        />
                        <span
                          className={`w-16 shrink-0 rounded-full px-2 py-0.5 text-center text-[10px] font-bold ${
                            pt.length <= 100 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'
                          }`}
                        >
                          {pt.length}/100
                        </span>
                      </div>
                    ))}
                  </div>
                </div>

                {/* Graphical Abstract Title (<=6 content words) */}
                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-semibold text-slate-700">
                      Judul {tpl.usesGraphicalSummary ? 'Ringkasan Visual' : 'Abstrak Grafis'} (maks. 6 kata non-preposisi — Suplemen 6)
                    </label>
                    <span
                      className={`rounded-full px-2 py-0.5 text-[11px] font-bold ${
                        gaTitleWords <= 6 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'
                      }`}
                    >
                      {gaTitleWords} / 6 kata inti
                    </span>
                  </div>
                  <input
                    type="text"
                    value={gaTitleText}
                    onChange={(e) =>
                      setData(
                        isEn
                          ? { ...data, graphicalAbstractTitleEn: e.target.value }
                          : { ...data, graphicalAbstractTitleId: e.target.value },
                      )
                    }
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold"
                  />
                </div>

                {/* ABSTRAK ID (<=200 words!) */}
                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-semibold text-slate-700">
                      ABSTRAK (Bahasa Indonesia — maks. 200 kata sesuai PPTA 2026!)
                    </label>
                    <span
                      className={`rounded-full px-2 py-0.5 text-[11px] font-bold ${
                        abstractIdWords <= 200 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'
                      }`}
                    >
                      {abstractIdWords} / 200 kata
                    </span>
                  </div>
                  <textarea
                    rows={4}
                    value={data.abstractId}
                    onChange={(e) => setData({ ...data, abstractId: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-xs leading-relaxed"
                  />
                  <input
                    type="text"
                    value={data.keywordsId}
                    onChange={(e) => setData({ ...data, keywordsId: e.target.value })}
                    placeholder="Kata kunci (maks 5, pisahkan koma)..."
                    className="mt-1.5 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
                  />
                  <p className="mt-1 text-[11px] text-emerald-700">
                    Urut abjad otomatis ({sortedKwId.length}/5): <strong>{sortedKwId.join(', ')}</strong>
                  </p>
                </div>

                {/* ABSTRACT EN (auto-italicized in ID docs!) */}
                <div className="border-t border-slate-100 pt-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <label className="text-xs font-semibold text-slate-700">
                      ABSTRACT (English — otomatis dicetak <em>italic</em> pada naskah ID)
                    </label>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={handleAutoTranslateInTemplate}
                        disabled={translatingAbs}
                        className="inline-flex items-center gap-1 rounded-lg bg-indigo-700 px-2.5 py-1 text-[11px] font-bold text-white hover:bg-indigo-800 disabled:opacity-50"
                      >
                        {translatingAbs ? (
                          <Loader2 className="h-3 w-3 animate-spin" />
                        ) : (
                          <Languages className="h-3 w-3" />
                        )}
                        {translatingAbs
                          ? 'Menerjemahkan...'
                          : isEn
                            ? 'Auto-Translate EN → ID'
                            : 'Auto-Translate ID → EN'}
                      </button>
                      <span
                        className={`rounded-full px-2 py-0.5 text-[11px] font-bold ${
                          abstractEnWords <= 200 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'
                        }`}
                      >
                        {abstractEnWords} / 200 words
                      </span>
                    </div>
                  </div>
                  <textarea
                    rows={4}
                    value={data.abstractEn}
                    onChange={(e) => setData({ ...data, abstractEn: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-xs italic leading-relaxed"
                  />
                  <input
                    type="text"
                    value={data.keywordsEn}
                    onChange={(e) => setData({ ...data, keywordsEn: e.target.value })}
                    className="mt-1.5 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs italic"
                  />
                </div>

                {tpl.usesGraphicalSummary && (
                  <div className="space-y-3 rounded-xl border border-teal-200 bg-teal-50/50 p-3.5">
                    <div>
                      <span className="text-xs font-bold text-teal-950">
                        RINGKASAN &amp; SUMMARY (Khusus Tesis, Disertasi, Prototipe &amp; Proyek — Maks. 2 Halaman)
                      </span>
                      <p className="mt-0.5 text-[11px] text-teal-900/75">
                        Otomatis dibuat sebagai halaman <code>RINGKASAN</code> &amp; <code>SUMMARY</code> (bahasa asing <em>italic</em>) di dalam file <code>.docx</code>.
                      </p>
                    </div>
                    <div>
                      <label className="block text-[11px] font-semibold text-teal-950">
                        RINGKASAN (Bahasa Indonesia)
                      </label>
                      <textarea
                        rows={3}
                        value={data.ringkasanId || ''}
                        onChange={(e) => setData({ ...data, ringkasanId: e.target.value })}
                        placeholder="Ringkasan komprehensif latar belakang, metode, hasil utama, dan implikasi..."
                        className="mt-1 w-full rounded-lg border border-teal-200 bg-white p-2.5 text-xs leading-relaxed"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-semibold text-teal-950">
                        SUMMARY (English — otomatis <em>italic</em> pada naskah ID)
                      </label>
                      <textarea
                        rows={3}
                        value={data.ringkasanEn || ''}
                        onChange={(e) => setData({ ...data, ringkasanEn: e.target.value })}
                        placeholder="Comprehensive summary of background, methodology, key findings, and implications..."
                        className="mt-1 w-full rounded-lg border border-teal-200 bg-white p-2.5 text-xs italic leading-relaxed"
                      />
                    </div>
                  </div>
                )}

                <div className="border-t border-slate-100 pt-3">
                  <label className="block text-xs font-semibold text-slate-700">
                    {isEn ? 'PREFACE' : 'PRAKATA'}
                  </label>
                  <textarea
                    rows={3}
                    value={data.prakata}
                    onChange={(e) => setData({ ...data, prakata: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-xs leading-relaxed"
                  />
                </div>
              </div>
            )}

            {/* STEP 4: CHAPTERS */}
            {step === 'chapters' && (
              <div className="space-y-4">
                {data.templateId === 'skripsi_saintek' && (
                  <label className="flex cursor-pointer items-center justify-between rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 text-xs">
                    <span>
                      <strong className="text-slate-900">Sertakan Bab II TINJAUAN PUSTAKA (Opsional pada Skripsi Sain-Tek-Kes)</strong>
                    </span>
                    <input
                      type="checkbox"
                      checked={data.includeTinjauanPustaka}
                      onChange={(e) => handleToggleTinjauanPustaka(e.target.checked)}
                      className="h-4 w-4 rounded border-slate-300 text-[#0F2B5B]"
                    />
                  </label>
                )}

                <div className="max-h-[480px] space-y-4 overflow-y-auto pr-1">
                  {data.chapters.map((ch) => (
                    <div key={ch.id} className="rounded-xl border border-slate-200 bg-slate-50/60 p-4">
                      <div className="flex items-center justify-between">
                        <h4 className="text-sm font-bold text-[#0F2B5B]">
                          {ch.roman} {ch.title}
                        </h4>
                        <button
                          type="button"
                          onClick={() => handleAddSubchapter(ch.id)}
                          className="inline-flex items-center gap-1 rounded-lg bg-white px-2.5 py-1 text-[11px] font-semibold text-[#0F2B5B] ring-1 ring-slate-200 hover:bg-slate-50"
                        >
                          <Plus className="h-3 w-3" /> Tambah Subbab
                        </button>
                      </div>
                      <div className="mt-3 space-y-2.5">
                        {ch.subchapters.map((sub) => (
                          <div key={sub.id} className="rounded-lg bg-white p-3 ring-1 ring-slate-200/70">
                            <div className="flex items-center gap-2 border-b border-slate-100 pb-1">
                              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] font-bold text-[#0F2B5B]">
                                {sub.number}
                              </span>
                              <input
                                type="text"
                                value={sub.title}
                                onChange={(e) =>
                                  handleUpdateSubchapter(ch.id, sub.id, 'title', e.target.value)
                                }
                                className="flex-1 text-xs font-bold text-slate-900 focus:outline-none"
                              />
                            </div>
                            <textarea
                              rows={2}
                              value={sub.body}
                              onChange={(e) =>
                                handleUpdateSubchapter(ch.id, sub.id, 'body', e.target.value)
                              }
                              className="mt-2 w-full resize-y text-xs leading-relaxed text-slate-700 focus:outline-none"
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* STEP 5: REFERENCES (CSE 9th + BibTeX Import/Export + Supplement 9) */}
            {step === 'references' && (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-indigo-200 bg-indigo-50/50 px-4 py-3">
                  <div className="text-xs">
                    <strong className="text-indigo-950">Integrasi BibTeX (Zotero / Mendeley / Overleaf)</strong>
                    <p className="text-[11px] text-indigo-900/75">
                      Import file <code>.bib</code> langsung ke CSE 9th PPTA IPB atau ekspor seluruh referensi ke <code>.bib</code>.
                    </p>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    <input
                      ref={bibFileInputRef}
                      type="file"
                      accept=".bib,.txt"
                      className="hidden"
                      onChange={(e) => handleImportBibFile(e.target.files?.[0])}
                    />
                    <button
                      type="button"
                      onClick={() => bibFileInputRef.current?.click()}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-indigo-800"
                    >
                      <FileUp className="h-3.5 w-3.5" /> Import .bib
                    </button>
                    <button
                      type="button"
                      onClick={handleExportBib}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-white px-3 py-1.5 text-xs font-semibold text-indigo-800 ring-1 ring-indigo-200 hover:bg-indigo-50"
                    >
                      <Download className="h-3.5 w-3.5" /> Export .bib
                    </button>
                  </div>
                  {bibImportStatus && (
                    <p className="w-full text-xs font-semibold text-emerald-800">{bibImportStatus}</p>
                  )}
                </div>

                {/* Crossref DOI / Title 1-Click Auto-Fill */}
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h4 className="inline-flex items-center gap-1.5 text-xs font-bold uppercase tracking-wider text-emerald-900">
                        <Search className="h-3.5 w-3.5" />
                        Auto-Fill Pustaka via DOI / Judul Artikel (Crossref API → CSE 9th)
                      </h4>
                      <p className="mt-0.5 text-[11px] text-emerald-900/75">
                        Tempel DOI (mis. <code>10.1038/s41586-020-2649-2</code>) atau ketik judul paper untuk langsung diformat sesuai CSE 9th PPTA IPB.
                      </p>
                    </div>
                  </div>
                  <div className="mt-2.5 flex gap-2">
                    <input
                      type="text"
                      value={crQuery}
                      onChange={(e) => setCrQuery(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleCrossrefSearch();
                        }
                      }}
                      placeholder="Tempel DOI atau ketik judul artikel ilmiah..."
                      className="flex-1 rounded-lg border border-emerald-200 bg-white px-3 py-2 text-xs focus:border-emerald-600 focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={handleCrossrefSearch}
                      disabled={crLoading || !crQuery.trim()}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D7A5F] px-3.5 py-2 text-xs font-bold text-white hover:bg-[#09614B] disabled:opacity-50"
                    >
                      {crLoading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Search className="h-3.5 w-3.5" />}
                      Cari DOI
                    </button>
                  </div>
                  {crError && <p className="mt-2 text-xs font-semibold text-rose-700">{crError}</p>}
                  {crResults.length > 0 && (
                    <div className="mt-3 space-y-2">
                      {crResults.map((res) => {
                        const fmt = formatBibliographyCSE(res, data.language, true);
                        const added = Boolean(crAddedIds[res.id]);
                        return (
                          <div
                            key={res.id}
                            className="flex items-start justify-between gap-2 rounded-lg border border-emerald-200/80 bg-white p-2.5 text-xs"
                          >
                            <p className="flex-1 font-ppta text-[12.5px] leading-snug text-slate-800">
                              {fmt.segments.map((seg, i) =>
                                seg.italic ? <em key={i}>{seg.text}</em> : <span key={i}>{seg.text}</span>,
                              )}
                            </p>
                            <button
                              type="button"
                              onClick={() => handleAddCrossrefResult(res)}
                              className={`shrink-0 rounded-lg px-2.5 py-1 text-[11px] font-bold transition ${
                                added
                                  ? 'bg-emerald-100 text-emerald-800'
                                  : 'bg-[#0F2B5B] text-white hover:bg-[#173B7A]'
                              }`}
                            >
                              {added ? '✓ Ditambah' : '+ Tambah'}
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>

                <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-4">
                  <h4 className="text-xs font-bold uppercase tracking-wider text-[#0F2B5B]">
                    Tambah Referensi (Auto CSE 9th + Singkatan Penerbit Suplemen 9)
                  </h4>
                  <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-3">
                    <select
                      value={newRef.type}
                      onChange={(e) => setNewRef({ ...newRef, type: e.target.value as ReferenceType })}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold"
                    >
                      <option value="journal">Artikel Jurnal</option>
                      <option value="book">Buku (Auto-Singkat Penerbit)</option>
                      <option value="proceeding">Prosiding Seminar</option>
                      <option value="thesis">Skripsi / Tesis</option>
                      <option value="website">Sumber Internet</option>
                    </select>
                    <input
                      type="text"
                      placeholder="Penulis (mis. Sunarti E, Purwani R)"
                      value={newRef.authors}
                      onChange={(e) => setNewRef({ ...newRef, authors: e.target.value })}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs sm:col-span-2"
                    />
                    <input
                      type="text"
                      placeholder="Tahun (2025)"
                      value={newRef.year}
                      onChange={(e) => setNewRef({ ...newRef, year: e.target.value })}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    />
                    <input
                      type="text"
                      placeholder="Judul..."
                      value={newRef.title}
                      onChange={(e) => setNewRef({ ...newRef, title: e.target.value })}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs sm:col-span-2"
                    />
                    <input
                      type="text"
                      placeholder={
                        newRef.type === 'book'
                          ? 'Penerbit (mis. Academic Press → Academic Pr)'
                          : 'Nama Jurnal / Prosiding / Situs'
                      }
                      value={newRef.source}
                      onChange={(e) => setNewRef({ ...newRef, source: e.target.value })}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs sm:col-span-2"
                    />
                    <input
                      type="text"
                      placeholder={newRef.type === 'journal' ? 'Vol (12)' : 'Kota (Bogor (ID))'}
                      value={newRef.type === 'journal' ? newRef.volume || '' : newRef.city || ''}
                      onChange={(e) =>
                        setNewRef(
                          newRef.type === 'journal'
                            ? { ...newRef, volume: e.target.value }
                            : { ...newRef, city: e.target.value },
                        )
                      }
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    />
                  </div>
                  {newRef.type === 'book' && newRef.source.trim() && (
                    <p className="mt-1.5 text-[11px] text-emerald-700">
                      Singkatan resmi Suplemen 9:{' '}
                      <strong>{abbreviatePublisherSupplement9(newRef.source)}</strong>
                    </p>
                  )}
                  <button
                    type="button"
                    onClick={handleAddReference}
                    className="mt-3 inline-flex items-center gap-1.5 rounded-lg bg-[#0D7A5F] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#09614B]"
                  >
                    <Plus className="h-3.5 w-3.5" /> Tambah Referensi
                  </button>
                </div>

                <div className="space-y-2">
                  {sortedRefs.map((ref) => {
                    const formatted = formatBibliographyCSE(ref, data.language, true);
                    const inText = formatInTextCitationCSE(ref.authors, ref.year, data.language);
                    return (
                      <div
                        key={ref.id}
                        className="flex items-start justify-between gap-3 rounded-xl border border-slate-200 bg-white p-3 text-xs"
                      >
                        <div className="min-w-0 flex-1">
                          <p className="font-ppta text-[13px] leading-snug text-slate-900">
                            {formatted.segments.map((seg, i) =>
                              seg.italic ? <em key={i}>{seg.text}</em> : <span key={i}>{seg.text}</span>,
                            )}
                          </p>
                          <div className="mt-1 flex items-center gap-2">
                            <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] font-medium text-slate-600">
                              {inText}
                            </span>
                            <button
                              type="button"
                              onClick={() => copyCitation(ref)}
                              className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#0F2B5B] hover:underline"
                            >
                              {copiedId === ref.id ? (
                                <CheckCircle2 className="h-3 w-3 text-emerald-600" />
                              ) : (
                                <Copy className="h-3 w-3" />
                              )}
                              {copiedId === ref.id ? 'Disalin' : 'Salin Sitasi'}
                            </button>
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            setData({ ...data, references: data.references.filter((r) => r.id !== ref.id) })
                          }
                          className="rounded-lg p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                        >
                          <Trash2 className="h-4 w-4" />
                        </button>
                      </div>
                    );
                  })}
                </div>

                <div className="border-t border-slate-100 pt-3">
                  <label className="block text-xs font-semibold text-slate-700">
                    {isEn ? 'BIOGRAPHY' : 'RIWAYAT HIDUP'}
                  </label>
                  <textarea
                    rows={3}
                    value={data.biography}
                    onChange={(e) => setData({ ...data, biography: e.target.value })}
                    className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-xs leading-relaxed"
                  />
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Right: Studio A4 Paper Preview Desk */}
        <div className="studio-canvas rounded-2xl border border-slate-200/80 p-4 xl:col-span-5">
          <div className="flex flex-col gap-2.5 pb-3">
            <div className="flex items-center justify-between">
              <div className="inline-flex items-center gap-1.5 text-[12px] font-semibold text-slate-600">
                <Eye className="h-3.5 w-3.5 text-[#0B2545]" />
                Pratinjau A4
              </div>
              <span className="text-[11px] font-medium text-slate-400">
                {isDigitalCover ? 'Mode Digital' : `Sampul ${faculty.coverColorName}`}
              </span>
            </div>
            <div className="flex flex-wrap gap-1 rounded-xl border border-slate-200/80 bg-white/90 p-1 shadow-2xs">
              {(
                [
                  ['cover', 'Sampul'],
                  ['declaration', 'AI'],
                  ['highlights', 'Sorotan'],
                  ['abstract', 'Abstrak'],
                  ['approval', 'Pengesahan'],
                  ['chapter1', 'Bab I'],
                  ['bibliography', 'Pustaka'],
                ] as const
              ).map(([p, lbl]) => (
                <button
                  key={p}
                  type="button"
                  onClick={() => setPreviewPage(p)}
                  className={`flex-1 rounded-lg px-2 py-1 text-[11px] font-semibold transition ${
                    previewPage === p
                      ? 'bg-[#0B2545] text-white'
                      : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>
          </div>

          <div className="print-area flex justify-center overflow-x-auto py-2">
            <div
              className="a4-paper font-ppta relative origin-top overflow-hidden rounded-sm transition-all"
              style={{
                width: '100%',
                maxWidth: '460px',
                minHeight: '650px',
                padding: '38px 34px 38px 46px',
                backgroundColor:
                  previewPage === 'cover' && !isDigitalCover ? faculty.coverHex : '#FFFFFF',
                color:
                  previewPage === 'cover' && !isDigitalCover ? faculty.inkHex : '#111827',
              }}
            >
              {/* Digital Mode 2026 Left-Side IPB Watermark (50% opacity visual indicator) */}
              {isDigitalCover && (
                <div className="pointer-events-none absolute inset-y-0 left-1.5 flex items-center justify-center opacity-25">
                  <div className="-rotate-90 whitespace-nowrap font-sans text-[10px] font-bold tracking-[0.28em] text-[#0F2B5B]">
                    IPB UNIVERSITY • DIGITAL REPOSITORY WATERMARK 50%
                  </div>
                </div>
              )}

              {/* PREVIEW: COVER (Exact PPTA 2026: Logo IPB 2.5 cm ON TOP, then INSTITUT PERTANIAN BOGOR below!) */}
              {previewPage === 'cover' && (
                <div className="flex h-[570px] flex-col items-center justify-between py-2 text-center">
                  <div className="flex flex-col items-center gap-3">
                    <img
                      src="/ipb-logo.png"
                      alt="Logo Resmi IPB"
                      className="h-14 w-14 object-contain"
                    />
                    <p className="text-[13px] font-bold uppercase tracking-wide">
                      {isEn ? 'IPB UNIVERSITY' : 'INSTITUT PERTANIAN BOGOR'}
                    </p>
                  </div>

                  <div className="space-y-4">
                    <p className="text-[13px] font-bold uppercase leading-snug">
                      {primaryTitle}
                    </p>
                    <p className="text-[12px] font-bold uppercase">
                      {isEn ? tpl.workTitleEn : tpl.workTitleId}
                    </p>
                  </div>

                  <div className="space-y-0.5 text-[12px] font-bold uppercase">
                    {tpl.isGroup ? (
                      data.groupMembers.map((m) => (
                        <p key={m.id}>
                          {m.name} ({m.nim})
                        </p>
                      ))
                    ) : (
                      <>
                        <p>{data.authorName}</p>
                        <p>{data.nim}</p>
                      </>
                    )}
                  </div>

                  <div className="space-y-0.5 text-[12px] font-bold uppercase leading-snug">
                    <p>{isEn ? faculty.englishName : faculty.name}</p>
                    <p>{data.studyProgram}</p>
                    <p>BOGOR</p>
                    <p>{data.year}</p>
                  </div>
                </div>
              )}

              {/* PREVIEW: 2026 AI DECLARATION */}
              {previewPage === 'declaration' && (
                <div className="flex h-[570px] flex-col justify-between text-[11px] leading-snug">
                  <div>
                    <h3 className="text-center text-[12px] font-bold uppercase">
                      {isEn
                        ? `DECLARATION ON ${tpl.workTitleEn}, INFORMATION SOURCES, USE OF AI, AND COPYRIGHT TRANSFER`
                        : `PERNYATAAN MENGENAI ${tpl.workTitleId}, SUMBER INFORMASI, PENGGUNAAN AI, DAN PELIMPAHAN HAK CIPTA`}
                    </h3>
                    <p className="mt-4 indent-6 text-justify">
                      {isEn
                        ? `I hereby declare that the ${tpl.workTitleEn.toLowerCase()} entitled "${primaryTitle}" is one of the requirements to obtain ${data.degreeName}.`
                        : `Dengan ini saya menyatakan bahwa ${tpl.workTitleId.toLowerCase()} dengan judul "${primaryTitle}" merupakan salah satu syarat untuk memperoleh gelar ${data.degreeName}.`}
                    </p>
                    <p className="mt-3 rounded bg-indigo-50/70 p-2 indent-4 text-justify ring-1 ring-indigo-100">
                      {isEn
                        ? data.usedAi
                          ? `In the preparation of this work, I used the assistance of artificial intelligence, specifically ${data.aiToolsUsed}, for ${data.aiUsageReason}. After using that tool/service, I reviewed and edited the content and take full responsibility.`
                          : 'In the preparation of this work, I did not use the assistance of artificial intelligence.'
                        : data.usedAi
                          ? `Dalam penyusunan karya ini, saya menggunakan bantuan kecerdasan buatan ${data.aiToolsUsed} untuk ${data.aiUsageReason}. Setelah menggunakan alat/layanan tersebut, saya meninjau dan menyunting konten sesuai kebutuhan serta bertanggung jawab penuh.`
                          : 'Dalam penyusunan karya ini, saya tidak menggunakan bantuan kecerdasan buatan.'}
                    </p>
                    <p className="mt-3 indent-6 text-justify">
                      {isEn
                        ? 'I hereby transfer the copyright of my written work to IPB University.'
                        : 'Dengan ini saya melimpahkan hak cipta dari karya tulis saya kepada Institut Pertanian Bogor.'}
                    </p>
                    <div className="mt-8 text-right">
                      <p>Bogor, {data.graduationMonthYear}</p>
                      <div className="h-10" />
                      <p>{data.authorName}</p>
                      <p>NIM {data.nim}</p>
                    </div>
                  </div>
                  <div className="border-t border-slate-200 pt-2 text-[10px] text-slate-600">
                    © {isEn ? `Copyright by IPB, ${data.year}` : `Hak Cipta milik IPB, ${data.year}`} — Dilindungi Undang-Undang
                  </div>
                </div>
              )}

              {/* PREVIEW: SOROTAN & GRAPHICAL ABSTRACT */}
              {previewPage === 'highlights' && (
                <div className="flex h-[570px] flex-col justify-between text-[11px] leading-snug">
                  <div>
                    <div className="text-right text-[11px]">i</div>
                    <h3 className="text-center text-[13px] font-bold uppercase">
                      {isEn ? 'HIGHLIGHTS' : 'SOROTAN'}
                    </h3>
                    <p className="mt-3 text-justify">
                      <strong>{data.authorName.toUpperCase()}.</strong> {primaryTitle}.{' '}
                      {isEn ? 'Supervised by' : 'Dibimbing oleh'} {data.supervisor1Name}.
                    </p>
                    <ul className="mt-3 list-disc space-y-1.5 pl-5 text-justify">
                      {(isEn ? data.highlightsEn : data.highlightsId)
                        .filter((h) => h.trim())
                        .map((h, i) => (
                          <li key={i}>{h}</li>
                        ))}
                    </ul>

                    <div className="mt-6 border-t border-dashed border-slate-300 pt-4 text-center">
                      <div className="text-[11px] font-bold uppercase">
                        {isEn
                          ? tpl.usesGraphicalSummary
                            ? 'GRAPHICAL SUMMARY'
                            : 'GRAPHICAL ABSTRACT'
                          : tpl.usesGraphicalSummary
                            ? 'RINGKASAN VISUAL'
                            : 'ABSTRAK GRAFIS'}
                      </div>
                      <div className="mt-2 flex h-28 items-center justify-center rounded border border-dashed border-slate-300 bg-slate-50 font-sans text-[10px] text-slate-400">
                        Gambar Abstrak Grafis (Min. 300 DPI • 1 Halaman)
                      </div>
                      <p className="mt-2 font-bold">{gaTitleText}</p>
                    </div>
                  </div>
                </div>
              )}

              {/* PREVIEW: ABSTRACT */}
              {previewPage === 'abstract' && (
                <div className="flex h-[570px] flex-col justify-between text-[11px] leading-tight">
                  <div>
                    <div className="text-right text-[11px]">iii</div>
                    <h3 className="text-center text-[13px] font-bold uppercase">
                      {isEn ? 'ABSTRACT' : 'ABSTRAK'}
                    </h3>
                    <p className="mt-2.5 text-justify">
                      <strong>{data.authorName.toUpperCase()}.</strong> {primaryTitle}.{' '}
                      {isEn ? 'Supervised by' : 'Dibimbing oleh'} {data.supervisor1Name}.
                    </p>
                    <p className="mt-2.5 indent-6 text-justify">
                      {isEn ? data.abstractEn : data.abstractId}
                    </p>
                    <p className="mt-2.5 text-left">
                      <strong>{isEn ? 'Keywords:' : 'Kata kunci:'}</strong>{' '}
                      {(isEn ? sortedKwEn : sortedKwId).join(', ')}
                    </p>
                    <div className="mt-4 border-t border-dashed border-slate-200 pt-3 italic text-slate-700">
                      <div className="text-center text-[11px] font-bold not-italic">
                        {isEn ? 'ABSTRAK (Italic)' : 'ABSTRACT (Wajib Italic PPTA 2026)'}
                      </div>
                      <p className="mt-1.5 line-clamp-4 indent-6 text-justify text-[10.5px]">
                        {isEn ? data.abstractId : data.abstractEn}
                      </p>
                    </div>
                  </div>
                </div>
              )}

              {/* PREVIEW: APPROVAL (Exact Official PPTA 2026 IPB Layout — NO title heading, NO page number, vertical rows) */}
              {previewPage === 'approval' && (
                <div className="flex h-[570px] flex-col justify-between text-[10.5px] leading-snug">
                  <div>
                    <div className="mt-4 grid grid-cols-[95px_10px_1fr] gap-y-1 text-left">
                      <div>
                        {isEn
                          ? `${tpl.workTitleEn} Title`
                          : `Judul ${tpl.workTitleId.charAt(0) + tpl.workTitleId.slice(1).toLowerCase()}`}
                      </div>
                      <div>:</div>
                      <div>{primaryTitle}</div>

                      <div>{isEn ? 'Name' : 'Nama'}</div>
                      <div>:</div>
                      <div>{data.authorName}</div>

                      <div>{isEn ? 'Student ID (NIM)' : 'NIM'}</div>
                      <div>:</div>
                      <div>{data.nim}</div>
                    </div>

                    <p className="mt-5 text-center">{isEn ? 'Approved by' : 'Disetujui oleh'}</p>
                    <div className="mt-3 space-y-5">
                      <div className="flex items-end justify-between gap-3">
                        <div className="text-left">
                          <p>{isEn ? '1st supervisor:' : 'Pembimbing 1:'}</p>
                          <p>{data.supervisor1Name}</p>
                        </div>
                        <div className="shrink-0 text-center tracking-tight">__________________</div>
                      </div>
                      {data.supervisor2Name && (
                        <div className="flex items-end justify-between gap-3">
                          <div className="text-left">
                            <p>{isEn ? '2nd supervisor:' : 'Pembimbing 2:'}</p>
                            <p>{data.supervisor2Name}</p>
                          </div>
                          <div className="shrink-0 text-center tracking-tight">__________________</div>
                        </div>
                      )}
                    </div>

                    <p className="mt-6 text-center">{isEn ? 'Acknowledged by' : 'Diketahui oleh'}</p>
                    <div className="mt-3 space-y-5">
                      <div className="flex items-end justify-between gap-3">
                        <div className="text-left">
                          <p>
                            {isEn
                              ? `Head of ${data.studyProgram} Study Program:`
                              : `Ketua Program Studi ${data.studyProgram}:`}
                          </p>
                          <p>{data.headOfProdiName}</p>
                          <p>
                            {isEn ? 'Employee ID (NIP)' : 'NIP'} {data.headOfProdiNip}
                          </p>
                        </div>
                        <div className="shrink-0 pb-2 text-center tracking-tight">__________________</div>
                      </div>
                      {data.showSecondOfficial !== false && (
                        <div className="flex items-end justify-between gap-3">
                          <div className="text-left">
                            <p>{data.headOfDeptTitle}:</p>
                            <p>{data.headOfDeptName}</p>
                            <p>
                              {isEn ? 'Employee ID (NIP)' : 'NIP'} {data.headOfDeptNip}
                            </p>
                          </div>
                          <div className="shrink-0 pb-2 text-center tracking-tight">__________________</div>
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-2 pt-3 text-[10px]">
                    <div>
                      {data.templateId.startsWith('disertasi') ? (
                        <>
                          <p>
                            {isEn ? 'Closed Exam Date' : 'Tanggal Ujian Tertutup'}: {data.examDate}
                          </p>
                          <p>
                            {isEn ? 'Promotion Exam Date' : 'Tanggal Ujian Promosi'}:{' '}
                            {data.graduationMonthYear}
                          </p>
                        </>
                      ) : (
                        <p>
                          {isEn ? 'Exam Date' : 'Tanggal Ujian'}: {data.examDate}
                        </p>
                      )}
                    </div>
                    <div>
                      {isEn ? 'Completion Date' : 'Tanggal Lulus'}: {data.graduationMonthYear}
                    </div>
                  </div>
                </div>
              )}

              {/* PREVIEW: CHAPTER 1 */}
              {previewPage === 'chapter1' && (
                <div className="flex h-[570px] flex-col justify-between text-[11px]">
                  <div style={{ lineHeight: data.spacingMode === 'final_1.0' ? 1.25 : 1.65 }}>
                    <h3 className="text-center text-[13px] font-bold uppercase">
                      {data.chapters[0]?.roman} {data.chapters[0]?.title}
                    </h3>
                    <div className="mt-4 space-y-3">
                      {data.chapters[0]?.subchapters.slice(0, 3).map((sub) => (
                        <div key={sub.id}>
                          <h4 className="font-bold">
                            {sub.number} {sub.title}
                          </h4>
                          <p className="mt-0.5 indent-6 text-justify">{sub.body}</p>
                        </div>
                      ))}
                    </div>
                  </div>
                  <div className="text-right text-[10px] text-slate-400">
                    Mirror Margins • Halaman 2+ bernomor Arab pojok atas (kanan/kiri)
                  </div>
                </div>
              )}

              {/* PREVIEW: BIBLIOGRAPHY */}
              {previewPage === 'bibliography' && (
                <div className="flex h-[570px] flex-col justify-between text-[11px] leading-snug">
                  <div>
                    <div className="mb-2 text-right text-[11px]">42</div>
                    <h3 className="text-center text-[13px] font-bold uppercase">
                      {isEn ? 'REFERENCES' : 'DAFTAR PUSTAKA'}
                    </h3>
                    <div className="mt-4 space-y-2.5">
                      {sortedRefs.map((ref) => {
                        const formatted = formatBibliographyCSE(ref, data.language, true);
                        return (
                          <p key={ref.id} className="pl-6 -indent-6 text-justify">
                            {formatted.segments.map((seg, i) =>
                              seg.italic ? <em key={i}>{seg.text}</em> : <span key={i}>{seg.text}</span>,
                            )}
                          </p>
                        );
                      })}
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
