import type React from 'react';
import { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { saveAs } from 'file-saver';
import {
  Check,
  Copy,
  FileDown,
  FileUp,
  Loader2,
  Plus,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import { searchReferencesByQuery } from '../engine/crossrefClient';
import {
  buildSmartFileName,
  exportReferencesToBibtex,
  generateOverleafLatexZip,
  parseBibtexToReferences,
} from '../engine/latexExporter';
import {
  type PptaTemplateData,
  generatePptaTemplateDocx,
  generateSingleChapterDocx,
  getBlankTemplateData,
  getDefaultChaptersForTemplate,
  getDefaultTemplateData,
} from '../engine/pptaGenerator';
import { translateAbstractBundle } from '../engine/translator';
import {
  type DocumentLanguage,
  type DocumentTemplateId,
  IPB_FACULTIES,
  type MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  type PresentationMode,
  type ReferenceEntry,
  type ReferenceType,
  type SpacingMode,
  abbreviatePublisherSupplement9,
  countContentWordsExcludingPrepositions,
  countWords,
  formatBibliographyCSE,
  formatInTextCitationCSE,
  sortKeywordsAlphabetically,
} from '../engine/pptaRules';
import { GeneratedDocxPreview } from './GeneratedDocxPreviewModal';

type WizardScreen = 1 | 2 | 3;
type FormSection =
  | 'identity'
  | 'approval'
  | 'summary'
  | 'chapters'
  | 'references'
  | 'biography';

const DRAFT_STORAGE_KEY = 'ipb_auto_ppta_2026_clean_draft_v2';

const TEMPLATE_GROUPS = [
  { cat: 'thesis', label: 'Skripsi, Tesis, dan Disertasi' },
  { cat: 'seminar', label: 'Proposal Kolokium dan Makalah Seminar' },
  { cat: 'prototype', label: 'Prototipe' },
  { cat: 'project', label: 'Proyek' },
  { cat: 'group', label: 'Tugas Akhir Berkelompok' },
] as const;

const TEMPLATE_HINTS: Record<DocumentTemplateId, string> = {
  skripsi_saintek: '4 sampai 5 bab (Tinjauan Pustaka opsional), Abstrak & Abstrak Grafis',
  skripsi_sosek: '5 bab (Tinjauan Pustaka wajib), Abstrak & Abstrak Grafis',
  tesis_m1: 'Format buku utuh 5 bab (1 penelitian), Ringkasan & Ringkasan Visual',
  tesis_m2: 'Kumpulan bab per artikel/topik penelitian, Ringkasan & Ringkasan Visual',
  disertasi_m1: 'Format buku utuh 5 bab (1 penelitian), Ringkasan & Ringkasan Visual',
  disertasi_m2: 'Rangkaian minimal 3 artikel/publikasi, Ringkasan & Ringkasan Visual',
  kolokium_sempro: 'Usulan penelitian sebelum kolokium, Abstrak & Abstrak Grafis',
  makalah_semhas: 'Format makalah untuk seminar hasil, Abstrak & Abstrak Grafis',
  prototipe_software: '2 bab (Deskripsi Perangkat Lunak + Simpulan), Ringkasan & Ringkasan Visual',
  prototipe_fisik: '2 bab (Deskripsi Prototipe Fisik + Simpulan), Ringkasan & Ringkasan Visual',
  prototipe_desain: '2 bab (Deskripsi Desain + Simpulan), Ringkasan & Ringkasan Visual',
  proyek_bisnis: '2 bab (Deskripsi Rencana Bisnis + Simpulan), Ringkasan & Ringkasan Visual',
  proyek_kebijakan: '2 bab (Deskripsi Risalah Kebijakan + Simpulan), Ringkasan & Ringkasan Visual',
  proyek_multimedia: '2 bab (Deskripsi Produk Multimedia + Simpulan), Ringkasan & Ringkasan Visual',
  proyek_kasus: '5 bab studi kasus, Ringkasan & Ringkasan Visual',
  ta_kelompok: 'Format tim mahasiswa, Ringkasan & Ringkasan Visual',
};

const INPUT_CLASS =
  'mt-1.5 w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-2.5 text-[13px] text-slate-900 placeholder:text-slate-400 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10';

export const TemplateBuilderView: React.FC = () => {
  const [data, setData] = useState<PptaTemplateData>(() => {
    try {
      const saved = localStorage.getItem(DRAFT_STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        return { ...getBlankTemplateData(), ...parsed };
      }
    } catch {
      // ignore storage errors
    }
    return getBlankTemplateData('skripsi_saintek', 'id');
  });

  const [screen, setScreen] = useState<WizardScreen>(1);
  const [section, setSection] = useState<FormSection>('identity');
  const [showAdvanced, setShowAdvanced] = useState(false);
  const [showSup3, setShowSup3] = useState(() => Boolean(data.supervisor3Name?.trim()));

  const [downloadingDocx, setDownloadingDocx] = useState(false);
  const [exportingChapterId, setExportingChapterId] = useState<string | null>(null);
  const [downloadingLatex, setDownloadingLatex] = useState(false);
  const [translating, setTranslating] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const [crQuery, setCrQuery] = useState('');
  const [crLoading, setCrLoading] = useState(false);
  const [crError, setCrError] = useState<string | null>(null);
  const [crResults, setCrResults] = useState<ReferenceEntry[]>([]);
  const [crAddedIds, setCrAddedIds] = useState<Record<string, boolean>>({});

  const bibFileInputRef = useRef<HTMLInputElement>(null);
  const jsonFileInputRef = useRef<HTMLInputElement>(null);

  const [newRef, setNewRef] = useState<Omit<ReferenceEntry, 'id'>>({
    type: 'journal',
    authors: '',
    year: '',
    title: '',
    source: '',
    city: '',
    volume: '',
    issue: '',
    pages: '',
    doiOrUrl: '',
    accessedDate: '',
  });

  useEffect(() => {
    try {
      localStorage.setItem(DRAFT_STORAGE_KEY, JSON.stringify(data));
    } catch {
      // ignore quota errors
    }
  }, [data]);

  const isEn = data.language === 'en';
  const tpl = PPTA_TEMPLATES[data.templateId];
  const faculty = useMemo(
    () => IPB_FACULTIES.find((f) => f.code === data.facultyCode) || IPB_FACULTIES[0],
    [data.facultyCode],
  );

  const primaryTitle = isEn ? data.titleEn : data.titleId;
  const titleWords = useMemo(
    () => countContentWordsExcludingPrepositions(primaryTitle),
    [primaryTitle],
  );
  const gaTitle = isEn ? data.graphicalAbstractTitleEn : data.graphicalAbstractTitleId;
  const gaWords = useMemo(() => countContentWordsExcludingPrepositions(gaTitle), [gaTitle]);
  const absIdWords = useMemo(() => countWords(data.abstractId), [data.abstractId]);
  const absEnWords = useMemo(() => countWords(data.abstractEn), [data.abstractEn]);
  const sortedKwId = useMemo(() => sortKeywordsAlphabetically(data.keywordsId), [data.keywordsId]);
  const sortedKwEn = useMemo(() => sortKeywordsAlphabetically(data.keywordsEn), [data.keywordsEn]);
  const sortedRefs = useMemo(
    () =>
      [...data.references].sort((a, b) =>
        a.authors.localeCompare(b.authors, 'id', { sensitivity: 'base' }),
      ),
    [data.references],
  );

  const flashStatus = (msg: string) => {
    setStatusMsg(msg);
    setTimeout(() => setStatusMsg(null), 3500);
  };

  const handleTemplateOrLangChange = (
    nextTplId: DocumentTemplateId,
    nextLang: DocumentLanguage,
  ) => {
    const spec = PPTA_TEMPLATES[nextTplId];
    const nextFac = IPB_FACULTIES.find((f) => f.code === spec.defaultFacultyCode);
    setData((prev) => ({
      ...prev,
      templateId: nextTplId,
      language: nextLang,
      facultyCode: nextTplId !== prev.templateId ? spec.defaultFacultyCode : prev.facultyCode,
      degreeName:
        nextTplId !== prev.templateId && nextFac ? nextFac.defaultDegree : prev.degreeName,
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

  const handleDownloadDocx = async () => {
    setDownloadingDocx(true);
    try {
      const blob = await generatePptaTemplateDocx(data);
      saveAs(blob, buildSmartFileName(data, 'docx'));
    } catch (err) {
      flashStatus(
        err instanceof Error ? `Gagal membuat file .docx: ${err.message}` : 'Gagal membuat file .docx.',
      );
    } finally {
      setDownloadingDocx(false);
    }
  };

  const handleDownloadSingleChapter = async (chapterId: string, roman: string, title: string) => {
    setExportingChapterId(chapterId);
    try {
      const blob = await generateSingleChapterDocx(data, chapterId);
      const safeTitle = title
        .replace(/[^A-Za-z0-9\s-]/g, '')
        .trim()
        .replace(/\s+/g, '_')
        .slice(0, 36);
      saveAs(blob, `Bab_${roman}_${safeTitle || 'Mandiri'}_PPTA_IPB_2026.docx`);
      flashStatus(`Bab ${roman} berhasil diunduh sebagai .docx mandiri.`);
    } catch (err) {
      flashStatus(
        err instanceof Error ? `Gagal mengekspor Bab ${roman}: ${err.message}` : `Gagal mengekspor Bab ${roman}.`,
      );
    } finally {
      setExportingChapterId(null);
    }
  };

  const handleDownloadLatex = async () => {
    setDownloadingLatex(true);
    try {
      const blob = await generateOverleafLatexZip(data);
      saveAs(blob, buildSmartFileName(data, 'zip'));
    } catch (err) {
      flashStatus(
        err instanceof Error ? `Gagal membuat paket LaTeX: ${err.message}` : 'Gagal membuat paket LaTeX.',
      );
    } finally {
      setDownloadingLatex(false);
    }
  };

  const handleExportDraft = () => {
    const payload = JSON.stringify(
      { version: 'ipb-auto-ppta-2026-v2', exportedAt: new Date().toISOString(), data },
      null,
      2,
    );
    const blob = new Blob([payload], { type: 'application/json;charset=utf-8' });
    const safeNim = (data.nim || 'Draf').replace(/[^A-Za-z0-9_-]/g, '');
    saveAs(blob, `Draf_PPTA_IPB_${safeNim}.json`);
    flashStatus('Draf tersimpan ke komputer.');
  };

  const handleImportDraft = async (file: File | undefined) => {
    if (!file) return;
    if (file.size > 5 * 1024 * 1024) {
      flashStatus('Ukuran berkas draf .json melebihi batas aman 5 MB.');
      if (jsonFileInputRef.current) jsonFileInputRef.current.value = '';
      return;
    }
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const restored = parsed?.data && typeof parsed.data === 'object' ? parsed.data : parsed;
      if (!restored || typeof restored !== 'object' || Array.isArray(restored)) {
        flashStatus('File draf tidak dikenali.');
        return;
      }
      const blank = getBlankTemplateData();
      const safeRestored = {
        ...blank,
        ...restored,
        chapters: Array.isArray(restored.chapters) ? restored.chapters : blank.chapters,
        references: Array.isArray(restored.references) ? restored.references : blank.references,
        tables: Array.isArray(restored.tables) ? restored.tables : blank.tables,
        highlightsId: Array.isArray(restored.highlightsId) ? restored.highlightsId : blank.highlightsId,
        highlightsEn: Array.isArray(restored.highlightsEn) ? restored.highlightsEn : blank.highlightsEn,
        groupMembers: Array.isArray(restored.groupMembers) ? restored.groupMembers : blank.groupMembers,
      };
      setData(safeRestored);
      setShowSup3(Boolean(safeRestored.supervisor3Name?.trim()));
      flashStatus(`Draf "${file.name}" berhasil dimuat.`);
    } catch {
      flashStatus('Gagal membaca file draf.');
    } finally {
      if (jsonFileInputRef.current) jsonFileInputRef.current.value = '';
    }
  };

  const handleImportBib = async (file: File | undefined) => {
    if (!file) return;
    if (file.size > 5 * 1024 * 1024) {
      flashStatus('Ukuran berkas .bib melebihi batas aman 5 MB.');
      if (bibFileInputRef.current) bibFileInputRef.current.value = '';
      return;
    }
    const text = await file.text();
    const parsed = parseBibtexToReferences(text);
    if (parsed.length === 0) {
      flashStatus('Tidak ada entri pustaka yang terbaca dari file .bib.');
      return;
    }
    setData((prev) => ({ ...prev, references: [...prev.references, ...parsed] }));
    flashStatus(`${parsed.length} referensi berhasil diimpor.`);
    if (bibFileInputRef.current) bibFileInputRef.current.value = '';
  };

  const handleExportBib = () => {
    const bib = exportReferencesToBibtex(data.references);
    saveAs(new Blob([bib], { type: 'text/plain;charset=utf-8' }), buildSmartFileName(data, 'bib'));
  };

  const handleCrossrefSearch = async () => {
    if (!crQuery.trim()) return;
    setCrLoading(true);
    setCrError(null);
    try {
      const items = await searchReferencesByQuery(crQuery);
      setCrResults(items);
      if (items.length === 0) setCrError('Artikel tidak ditemukan.');
    } catch (e) {
      setCrError(e instanceof Error ? e.message : 'Gagal mencari artikel.');
      setCrResults([]);
    } finally {
      setCrLoading(false);
    }
  };

  const [refError, setRefError] = useState<string | null>(null);

  const handleAddManualRef = () => {
    if (!newRef.authors.trim() || !newRef.title.trim()) {
      setRefError('Isi minimal nama penulis dan judul karya sebelum menambahkan ke daftar.');
      return;
    }
    setRefError(null);
    setData((prev) => ({
      ...prev,
      references: [...prev.references, { ...newRef, id: `ref-${Date.now()}` }],
    }));
    setNewRef({
      type: newRef.type,
      authors: '',
      year: '',
      title: '',
      source: '',
      city: '',
      volume: '',
      issue: '',
      pages: '',
      doiOrUrl: '',
      accessedDate: '',
    });
  };

  const handleAutoTranslate = async () => {
    setTranslating(true);
    try {
      const from: DocumentLanguage = data.language;
      const to: DocumentLanguage = from === 'id' ? 'en' : 'id';
      const sourceBody = tpl.usesGraphicalSummary
        ? from === 'id'
          ? data.ringkasanId || ''
          : data.ringkasanEn || ''
        : from === 'id'
          ? data.abstractId
          : data.abstractEn;
      const res = await translateAbstractBundle({
        from,
        to,
        title: from === 'id' ? data.titleId : data.titleEn,
        abstractText: sourceBody,
        keywords: from === 'id' ? sortedKwId : sortedKwEn,
        highlights: from === 'id' ? data.highlightsId : data.highlightsEn,
      });
      setData((prev) =>
        from === 'id'
          ? {
              ...prev,
              titleEn: res.title.toUpperCase(),
              ...(tpl.usesGraphicalSummary
                ? { ringkasanEn: res.abstractText }
                : { abstractEn: res.abstractText }),
              keywordsEn: res.keywords.join(', '),
              highlightsEn: res.highlights,
            }
          : {
              ...prev,
              titleId: res.title.toUpperCase(),
              ...(tpl.usesGraphicalSummary
                ? { ringkasanId: res.abstractText }
                : { abstractId: res.abstractText }),
              keywordsId: res.keywords.join(', '),
              highlightsId: res.highlights,
            },
      );
      flashStatus('Terjemahan otomatis berhasil diterapkan.');
    } catch (err) {
      flashStatus(
        err instanceof Error
          ? `Gagal menerjemahkan otomatis: ${err.message}`
          : 'Gagal menerjemahkan otomatis. Periksa koneksi internet Anda.',
      );
    } finally {
      setTranslating(false);
    }
  };

  const sections: { id: FormSection; label: string; done: boolean }[] = [
    {
      id: 'identity',
      label: 'Identitas & Sampul',
      done: Boolean(primaryTitle.trim() && data.authorName.trim() && data.nim.trim()),
    },
    {
      id: 'approval',
      label: 'Pengesahan & AI',
      done: Boolean(data.supervisor1Name.trim() && data.headOfProdiName.trim()),
    },
    {
      id: 'summary',
      label: tpl.usesGraphicalSummary ? 'Ringkasan & Sorotan' : 'Abstrak & Sorotan',
      done: tpl.usesGraphicalSummary
        ? Boolean((isEn ? data.ringkasanEn : data.ringkasanId)?.trim())
        : Boolean((isEn ? data.abstractEn : data.abstractId).trim()),
    },
    {
      id: 'chapters',
      label: 'Bab & Tabel',
      done: Boolean(
        data.prakata.trim() ||
          (data.tables && data.tables.length > 0) ||
          data.chapters.some((ch) => ch.subchapters.some((sub) => sub.body.trim().length > 0)),
      ),
    },
    {
      id: 'references',
      label: `Daftar Pustaka (${data.references.length})`,
      done: data.references.length > 0,
    },
    {
      id: 'biography',
      label: 'Riwayat Hidup',
      done: Boolean(data.biography.trim()),
    },
  ];

  const sectionIndex = sections.findIndex((s) => s.id === section);
  const activeSectionLabel = sections[sectionIndex]?.label || 'bagian ini';
  const prevSection = sectionIndex > 0 ? sections[sectionIndex - 1] : null;
  const nextSection = sectionIndex < sections.length - 1 ? sections[sectionIndex + 1] : null;
  const [clearModalOpen, setClearModalOpen] = useState(false);

  useEffect(() => {
    if (!clearModalOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setClearModalOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [clearModalOpen]);

  const handleClearCurrentSection = () => {
    const blank = getBlankTemplateData(data.templateId, data.language);
    if (section === 'identity') {
      setData((prev) => ({
        ...prev,
        titleId: blank.titleId,
        titleEn: blank.titleEn,
        authorName: blank.authorName,
        nim: blank.nim,
        groupMembers: blank.groupMembers,
        department: blank.department,
        studyProgram: blank.studyProgram,
        degreeName: blank.degreeName,
        year: blank.year,
      }));
    } else if (section === 'approval') {
      setData((prev) => ({
        ...prev,
        usedAi: blank.usedAi,
        aiToolsUsed: blank.aiToolsUsed,
        aiUsageReason: blank.aiUsageReason,
        examiner1Name: blank.examiner1Name,
        examiner2Name: blank.examiner2Name,
        supervisor1Name: blank.supervisor1Name,
        supervisor1Nip: blank.supervisor1Nip,
        supervisor2Name: blank.supervisor2Name,
        supervisor2Nip: blank.supervisor2Nip,
        supervisor3Name: blank.supervisor3Name,
        supervisor3Nip: blank.supervisor3Nip,
        headOfProdiName: blank.headOfProdiName,
        headOfProdiNip: blank.headOfProdiNip,
        showSecondOfficial: blank.showSecondOfficial,
        headOfDeptName: blank.headOfDeptName,
        headOfDeptNip: blank.headOfDeptNip,
        headOfDeptTitle: blank.headOfDeptTitle,
        examDate: blank.examDate,
        graduationMonthYear: blank.graduationMonthYear,
      }));
      setShowSup3(false);
    } else if (section === 'summary') {
      setData((prev) => ({
        ...prev,
        includeHighlights: blank.includeHighlights,
        includeGraphicalAbstract: blank.includeGraphicalAbstract,
        highlightsId: blank.highlightsId,
        highlightsEn: blank.highlightsEn,
        graphicalAbstractTitleId: blank.graphicalAbstractTitleId,
        graphicalAbstractTitleEn: blank.graphicalAbstractTitleEn,
        abstractId: blank.abstractId,
        keywordsId: blank.keywordsId,
        abstractEn: blank.abstractEn,
        keywordsEn: blank.keywordsEn,
        ringkasanId: blank.ringkasanId,
        ringkasanEn: blank.ringkasanEn,
      }));
    } else if (section === 'chapters') {
      setData((prev) => ({
        ...prev,
        prakata: '',
        chapters: getDefaultChaptersForTemplate(
          prev.templateId,
          prev.language,
          prev.includeTinjauanPustaka,
        ).map((ch) => ({
          ...ch,
          subchapters: ch.subchapters.map((sub) => ({ ...sub, body: '' })),
        })),
        tables: [],
      }));
    } else if (section === 'references') {
      setData((prev) => ({ ...prev, references: [] }));
    } else if (section === 'biography') {
      setData((prev) => ({ ...prev, biography: blank.biography }));
    }
    setClearModalOpen(false);
    flashStatus(`Bagian "${activeSectionLabel}" dikosongkan.`);
  };

  const handleClearAll = () => {
    setData(getBlankTemplateData(data.templateId, data.language));
    setShowSup3(false);
    setClearModalOpen(false);
    flashStatus('Semua isian dikosongkan.');
  };

  return (
    <div className="space-y-6">
      <input
        ref={jsonFileInputRef}
        type="file"
        accept=".json,application/json"
        className="hidden"
        onChange={(e) => handleImportDraft(e.target.files?.[0])}
      />
      <input
        ref={bibFileInputRef}
        type="file"
        accept=".bib,.txt"
        className="hidden"
        onChange={(e) => handleImportBib(e.target.files?.[0])}
      />

      {/* Minimal 3-Screen Wizard Bar */}
      <nav
        aria-label="Tahap pembuatan templat"
        className="flex flex-wrap items-center justify-between gap-4 rounded-2xl border border-[#1b1e23]/10 bg-white px-5 py-3"
      >
        <ol className="flex flex-wrap items-center gap-2 sm:gap-3 text-[13px]">
          {(
            [
              [1, 'Pilih Templat'],
              [2, 'Isi Naskah'],
              [3, 'Pratinjau & Unduh'],
            ] as const
          ).map(([num, label], i) => {
            const active = screen === num;
            const passed = screen > num;
            return (
              <li key={num} className="inline-flex items-center gap-2 sm:gap-3">
                {i > 0 && <span aria-hidden="true" className="hidden h-px w-6 bg-[#1b1e23]/15 sm:block" />}
                <button
                  type="button"
                  onClick={() => setScreen(num)}
                  className={`inline-flex items-center gap-2 rounded-xl px-3 py-1.5 transition ${
                    active
                      ? 'bg-[#0b2545] font-medium text-white'
                      : passed
                        ? 'font-medium text-[#1b1e23] hover:bg-[#ebf0f7]'
                        : 'font-medium text-slate-600 hover:bg-[#ebf0f7] hover:text-[#1b1e23]'
                  }`}
                >
                  <span
                    className={`inline-flex h-5 w-5 items-center justify-center rounded-full text-[11px] font-semibold tabular-nums ${
                      active
                        ? 'bg-white/20 text-white'
                        : passed
                          ? 'bg-[#0f766e] text-white'
                          : 'bg-[#ebf0f7] text-[#4c5056]'
                    }`}
                  >
                    {passed ? <Check className="h-3 w-3" /> : num}
                  </span>
                  <span>{label}</span>
                </button>
              </li>
            );
          })}
        </ol>

        {statusMsg && (
          <span className="text-[12px] font-semibold text-[#0f766e]">{statusMsg}</span>
        )}
      </nav>

      {/* ========================================================================
          SCREEN 1: PILIH TEMPLAT + LIVE DOCUMENT BLUEPRINT DESK
         ======================================================================== */}
      {screen === 1 && (
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-start">
          {/* Left: Clean Template Directory */}
          <div className="space-y-4 lg:col-span-7">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div>
                <h2 className="text-[20px] font-semibold tracking-[-0.02em] text-[#1b1e23]">
                  Pilih Jenis Tugas Akhir
                </h2>
                <p className="mt-0.5 text-[13px] text-[#4c5056]">
                  Struktur bab, lembar pengesahan, dan abstrak otomatis mengikuti pilihan ini.
                </p>
              </div>

              <div className="inline-flex rounded-xl bg-[#ebf0f7] p-1 text-[12.5px] font-medium">
                <button
                  type="button"
                  onClick={() => handleTemplateOrLangChange(data.templateId, 'id')}
                  className={`rounded-lg px-3.5 py-1.5 transition ${
                    !isEn ? 'bg-white font-semibold text-[#1b1e23]' : 'text-[#4c5056] hover:text-[#1b1e23]'
                  }`}
                >
                  Indonesia
                </button>
                <button
                  type="button"
                  onClick={() => handleTemplateOrLangChange(data.templateId, 'en')}
                  className={`rounded-lg px-3.5 py-1.5 transition ${
                    isEn ? 'bg-white font-semibold text-[#1b1e23]' : 'text-[#4c5056] hover:text-[#1b1e23]'
                  }`}
                >
                  English
                </button>
              </div>
            </div>

            <div className="divide-y divide-[#1b1e23]/[0.08] rounded-2xl border border-[#1b1e23]/10 bg-white">
              {TEMPLATE_GROUPS.map((group) => {
                const items = Object.values(PPTA_TEMPLATES).filter((t) => t.category === group.cat);
                if (items.length === 0) return null;
                return (
                  <div key={group.cat} className="p-5">
                    <h3 className="text-[12.5px] font-semibold text-[#4c5056]">
                      {group.label}
                    </h3>
                    <div className="mt-3 grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                      {items.map((t) => {
                        const active = data.templateId === t.id;
                        const hint =
                          TEMPLATE_HINTS[t.id] ||
                          (t.usesGraphicalSummary
                            ? 'Ringkasan & Ringkasan Visual'
                            : 'Abstrak & Abstrak Grafis');
                        return (
                          <button
                            key={t.id}
                            type="button"
                            onClick={() => handleTemplateOrLangChange(t.id, data.language)}
                            className={`flex flex-col rounded-xl border px-4 py-3 text-left transition ${
                              active
                                ? 'border-[#0b2545] bg-[#ebf0f7]/70'
                                : 'border-[#1b1e23]/10 bg-white hover:border-[#1b1e23]/25 hover:bg-[#f7faff]'
                            }`}
                          >
                            <span
                              className={`text-[13.5px] font-semibold ${
                                active ? 'text-[#0b2545]' : 'text-[#1b1e23]'
                              }`}
                            >
                              {isEn ? t.labelEn : t.labelId}
                            </span>
                            <span className="mt-0.5 text-[12px] text-[#4c5056]">{hint}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Right: Sticky Live Document Blueprint Specimen */}
          <aside className="lg:sticky lg:top-[72px] lg:col-span-5">
            <div className="overflow-hidden rounded-2xl border border-[#1b1e23]/10 bg-white">
              {/* Miniature IPB Cover Sheet on Folio Desk */}
              <div className="border-b border-[#1b1e23]/[0.08] bg-[#ebf0f7] px-6 py-6">
                <div className="folio-sheet font-ppta mx-auto flex max-w-[260px] flex-col items-center rounded-[3px] px-6 py-6 text-center text-[#1b1e23]">
                  <img
                    src="/ipb-logo.png"
                    alt="Logo IPB"
                    className="h-9 w-9 object-contain"
                  />
                  <div className="mt-2.5 text-[9.5px] font-bold tracking-[0.04em]">
                    {isEn ? 'IPB UNIVERSITY' : 'INSTITUT PERTANIAN BOGOR'}
                  </div>
                  <div className="mt-4 h-1.5 w-36 rounded-full bg-[#1b1e23]/15" />
                  <div className="mt-1.5 h-1.5 w-28 rounded-full bg-[#1b1e23]/12" />
                  <div className="mt-5 text-[10px] font-bold uppercase tracking-[0.05em] text-[#0b2545]">
                    {isEn ? tpl.workTitleEn : tpl.workTitleId}
                  </div>
                  <div className="mt-4 h-1.5 w-24 rounded-full bg-[#1b1e23]/15" />
                  <div className="mt-6 text-[8.5px] font-bold uppercase leading-tight text-[#4c5056]">
                    {(isEn ? faculty.englishName : faculty.name).replace(/\s*\([^)]*\)\s*/g, ' ').trim()}
                    <br />
                    BOGOR · {data.year}
                  </div>
                </div>
              </div>

              {/* Structural Blueprint Summary */}
              <div className="space-y-4 p-5">
                <div>
                  <div className="text-[12px] font-medium text-[#4c5056]">Templat terpilih</div>
                  <div className="mt-0.5 text-[15px] font-semibold text-[#1b1e23]">
                    {isEn ? tpl.labelEn : tpl.labelId}
                  </div>
                  <div className="mt-1 flex flex-wrap gap-1.5 text-[11.5px] text-[#4c5056]">
                    <span className="rounded-md bg-[#ebf0f7] px-2 py-0.5 font-medium text-[#1b1e23]">
                      {isEn ? 'English' : 'Bahasa Indonesia'}
                    </span>
                    <span className="rounded-md bg-[#ebf0f7] px-2 py-0.5 font-medium text-[#1b1e23]">
                      {tpl.usesGraphicalSummary ? 'Ringkasan' : 'Abstrak'}
                    </span>
                    <span className="rounded-md bg-[#ebf0f7] px-2 py-0.5 font-medium text-[#1b1e23] tabular-nums">
                      {data.chapters.length} Bab
                    </span>
                  </div>
                </div>

                <div className="border-t border-[#1b1e23]/[0.08] pt-3.5">
                  <div className="mb-2 text-[12px] font-semibold text-[#1b1e23]">
                    Susunan Bab Otomatis
                  </div>
                  <ol className="space-y-1 text-[12.5px] text-[#4c5056]">
                    {data.chapters.map((ch) => (
                      <li key={ch.id} className="flex items-baseline gap-2">
                        <span className="w-6 shrink-0 font-mono text-[11px] font-semibold text-[#0b2545]">
                          {ch.roman}
                        </span>
                        <span className="truncate text-[#1b1e23]">{ch.title}</span>
                        <span className="ml-auto shrink-0 text-[11px] text-[#4c5056]/75 tabular-nums">
                          {ch.subchapters.length} sub
                        </span>
                      </li>
                    ))}
                  </ol>
                </div>

                <div className="flex flex-col gap-2 border-t border-[#1b1e23]/[0.08] pt-4">
                  <button
                    type="button"
                    onClick={() => {
                      setSection('identity');
                      setScreen(2);
                    }}
                    className="ts-button w-full px-5 py-2.5 text-[13.5px]"
                  >
                    Lanjut Isi Naskah
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadDocx}
                    disabled={downloadingDocx}
                    className="w-full rounded-xl border border-[#1b1e23]/12 bg-white px-4 py-2 text-[12.5px] font-medium text-[#1b1e23] transition hover:bg-[#f7faff] disabled:opacity-50"
                  >
                    {downloadingDocx ? 'Menyusun...' : 'Unduh Templat Kosong (.docx)'}
                  </button>
                </div>
              </div>
            </div>
          </aside>
        </div>
      )}

      {/* ========================================================================
          SCREEN 2: ISI NASKAH (Clean Full-Width Editorial Form)
         ======================================================================== */}
      {screen === 2 && (
        <div className="mx-auto flex max-w-5xl flex-col gap-5 lg:flex-row">
          {/* Left Quiet Section Outline */}
          <aside className="w-full shrink-0 lg:w-56">
            <div className="rounded-2xl border border-slate-200/80 bg-white p-3 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:sticky lg:top-20">
              <div className="mb-2.5 px-2.5 text-[11.5px] font-semibold text-slate-400">
                {isEn ? tpl.labelEn : tpl.labelId}
              </div>
              <nav className="flex flex-wrap gap-1 lg:flex-col">
                {sections.map((s) => {
                  const active = section === s.id;
                  return (
                    <button
                      key={s.id}
                      type="button"
                      onClick={() => setSection(s.id)}
                      className={`flex items-center justify-between rounded-xl px-3 py-2 text-left text-[13px] transition ${
                        active
                          ? 'bg-[#0B2545] font-semibold text-white'
                          : 'font-medium text-slate-600 hover:bg-slate-100/80 hover:text-slate-900'
                      }`}
                    >
                      <span>{s.label}</span>
                      {s.done && !active && <Check className="h-3.5 w-3.5 text-teal-600" />}
                    </button>
                  );
                })}
              </nav>

              <div className="mt-4 hidden space-y-2 border-t border-slate-100 pt-3 lg:block">
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={handleExportDraft}
                    className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-2.5 py-2 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
                    title="Simpan draf (.json)"
                  >
                    <FileDown className="h-3.5 w-3.5 text-slate-500" />
                    Simpan
                  </button>
                  <button
                    type="button"
                    onClick={() => jsonFileInputRef.current?.click()}
                    className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-2.5 py-2 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
                    title="Muat draf (.json)"
                  >
                    <FileUp className="h-3.5 w-3.5 text-slate-500" />
                    Muat
                  </button>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setData(getDefaultTemplateData());
                    setShowSup3(false);
                    flashStatus('Data contoh dimuat.');
                  }}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-100"
                >
                  Isi Data Contoh
                </button>
                <button
                  type="button"
                  onClick={() => setClearModalOpen(true)}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-xl border border-rose-200/80 bg-rose-50/40 px-3 py-2 text-[12px] font-semibold text-rose-700 transition hover:bg-rose-50"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  Kosongkan...
                </button>
              </div>
            </div>
          </aside>

          {/* Right Focused Writing Sheet */}
          <div className="min-w-0 flex-1 rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] sm:p-7">
            {/* SECTION 1: IDENTITAS & SAMPUL */}
            {section === 'identity' && (
              <div className="space-y-5">
                <div className="border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">Identitas &amp; Sampul</h2>
                </div>

                <div>
                  <div className="flex items-center justify-between">
                    <label htmlFor="tb-title-id" className="text-[12.5px] font-semibold text-slate-700">
                      Judul Bahasa Indonesia
                    </label>
                    <span
                      className={`text-[11.5px] font-semibold ${
                        titleWords <= 15 ? 'text-slate-500' : 'text-rose-700'
                      }`}
                    >
                      {titleWords} / 15 kata inti
                    </span>
                  </div>
                  <textarea
                    id="tb-title-id"
                    rows={2}
                    value={data.titleId}
                    onChange={(e) => setData({ ...data, titleId: e.target.value })}
                    placeholder="Masukkan judul tugas akhir dalam bahasa Indonesia"
                    className={INPUT_CLASS}
                  />
                </div>

                <div>
                  <label htmlFor="tb-title-en" className="block text-[12.5px] font-semibold text-slate-700">
                    Judul Bahasa Inggris
                  </label>
                  <textarea
                    id="tb-title-en"
                    rows={2}
                    value={data.titleEn}
                    onChange={(e) => setData({ ...data, titleEn: e.target.value })}
                    placeholder="Masukkan judul bahasa Inggris untuk Abstract / Summary"
                    className={INPUT_CLASS}
                  />
                </div>

                {tpl.isGroup ? (
                  <div className="space-y-2.5 border-t border-slate-100 pt-4">
                    <div className="flex items-center justify-between">
                      <span className="text-[12.5px] font-semibold text-slate-700">
                        Anggota Kelompok
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          setData((prev) => ({
                            ...prev,
                            groupMembers: [
                              ...prev.groupMembers,
                              { id: `gm-${Date.now()}`, name: '', nim: '' },
                            ],
                          }))
                        }
                        className="inline-flex items-center gap-1 text-[12px] font-semibold text-[#0B2545] hover:underline"
                      >
                        <Plus className="h-3.5 w-3.5" /> Tambah anggota
                      </button>
                    </div>
                    {data.groupMembers.map((gm, idx) => (
                      <div key={gm.id} className="grid grid-cols-12 gap-2.5">
                        <input
                          type="text"
                          aria-label={`Nama anggota ${idx + 1}`}
                          value={gm.name}
                          placeholder={`Nama anggota ${idx + 1}`}
                          onChange={(e) => {
                            const next = [...data.groupMembers];
                            next[idx] = { ...gm, name: e.target.value };
                            setData({
                              ...data,
                              groupMembers: next,
                              authorName: next[0]?.name || '',
                            });
                          }}
                          className="col-span-7 rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                        />
                        <input
                          type="text"
                          aria-label={`NIM anggota ${idx + 1}`}
                          value={gm.nim}
                          placeholder="NIM"
                          onChange={(e) => {
                            const next = [...data.groupMembers];
                            next[idx] = { ...gm, nim: e.target.value };
                            setData({ ...data, groupMembers: next, nim: next[0]?.nim || '' });
                          }}
                          className="col-span-4 rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] uppercase transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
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
                          title="Hapus anggota"
                        >
                          <Trash2 className="h-4 w-4" />
                        </button>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
                    <div className="sm:col-span-2">
                      <label htmlFor="tb-author-name" className="block text-[12.5px] font-semibold text-slate-700">
                        Nama Lengkap
                      </label>
                      <input
                        id="tb-author-name"
                        type="text"
                        value={data.authorName}
                        onChange={(e) => setData({ ...data, authorName: e.target.value })}
                        placeholder="Nama mahasiswa tanpa gelar"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-1" className="block text-[12.5px] font-semibold text-slate-700">
                        NIM
                      </label>
                      <input id="tb-field-1"
                        type="text"
                        value={data.nim}
                        onChange={(e) => setData({ ...data, nim: e.target.value })}
                        placeholder="Mis. G6401211045"
                        className={`${INPUT_CLASS} uppercase`}
                      />
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                  <div>
                    <label htmlFor="tb-field-2" className="block text-[12.5px] font-semibold text-slate-700">
                      Fakultas / Sekolah
                    </label>
                    <select id="tb-field-2"
                      value={data.facultyCode}
                      onChange={(e) => {
                        const f = IPB_FACULTIES.find((x) => x.code === e.target.value);
                        setData({
                          ...data,
                          facultyCode: e.target.value,
                          degreeName: f?.defaultDegree || data.degreeName,
                        });
                      }}
                      className={INPUT_CLASS}
                    >
                      {IPB_FACULTIES.map((f) => (
                        <option key={f.code} value={f.code}>
                          {f.code}: {f.name}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label htmlFor="tb-department" className="block text-[12.5px] font-semibold text-slate-700">
                      Departemen <span className="font-normal text-slate-400">(opsional)</span>
                    </label>
                    <input
                      id="tb-department"
                      type="text"
                      value={data.department}
                      onChange={(e) => setData({ ...data, department: e.target.value })}
                      placeholder="Kosongkan jika langsung di bawah Sekolah/Fakultas"
                      className={INPUT_CLASS}
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
                  <div>
                    <label htmlFor="tb-field-3" className="block text-[12.5px] font-semibold text-slate-700">
                      Program Studi
                    </label>
                    <input id="tb-field-3"
                      type="text"
                      value={data.studyProgram}
                      onChange={(e) => setData({ ...data, studyProgram: e.target.value })}
                      placeholder="Mis. Ilmu Komputer"
                      className={INPUT_CLASS}
                    />
                  </div>
                  <div>
                    <label htmlFor="tb-field-4" className="block text-[12.5px] font-semibold text-slate-700">
                      Gelar
                    </label>
                    <input id="tb-field-4"
                      type="text"
                      value={data.degreeName}
                      onChange={(e) => setData({ ...data, degreeName: e.target.value })}
                      placeholder="Mis. Sarjana Komputer (S.Kom.)"
                      className={INPUT_CLASS}
                    />
                  </div>
                  <div>
                    <label htmlFor="tb-field-5" className="block text-[12.5px] font-semibold text-slate-700">
                      Tahun
                    </label>
                    <input id="tb-field-5"
                      type="text"
                      value={data.year}
                      onChange={(e) => setData({ ...data, year: e.target.value })}
                      className={INPUT_CLASS}
                    />
                  </div>
                </div>

                {/* Collapsible Layout Options */}
                <div className="border-t border-slate-100 pt-4">
                  <button
                    type="button"
                    onClick={() => setShowAdvanced((v) => !v)}
                    className="text-[12.5px] font-semibold text-slate-600 hover:text-slate-950"
                  >
                    {showAdvanced ? 'Sembunyikan' : 'Ubah'} pengaturan sampul, spasi, dan margin
                  </button>
                  {showAdvanced && (
                    <div className="mt-3 grid grid-cols-1 gap-4 sm:grid-cols-3">
                      <div>
                        <label htmlFor="tb-field-6" className="block text-[12px] font-semibold text-slate-700">
                          Mode Sampul
                        </label>
                        <select id="tb-field-6"
                          value={data.presentationMode}
                          onChange={(e) =>
                            setData({
                              ...data,
                              presentationMode: e.target.value as PresentationMode,
                            })
                          }
                          className={INPUT_CLASS}
                        >
                          <option value="digital_watermark">Digital (Latar Putih)</option>
                          <option value="physical_cover">
                            Cetak Warna ({faculty.coverColorName})
                          </option>
                        </select>
                        {data.presentationMode === 'digital_watermark' && (
                          <p className="mt-1 text-[11px] leading-snug text-slate-500">
                            Watermark resmi IPB dipasang manual di header Word (aset resmi:{' '}
                            <span className="font-medium text-slate-700">
                              ipb.link/pengesahan-tugasakhir
                            </span>
                            ).
                          </p>
                        )}
                      </div>
                      <div>
                        <label htmlFor="tb-field-7" className="block text-[12px] font-semibold text-slate-700">
                          Spasi Baris
                        </label>
                        <select id="tb-field-7"
                          value={data.spacingMode}
                          onChange={(e) =>
                            setData({ ...data, spacingMode: e.target.value as SpacingMode })
                          }
                          className={INPUT_CLASS}
                        >
                          {(Object.keys(PPTA_SPECS.spacing) as SpacingMode[]).map((k) => (
                            <option key={k} value={k}>
                              {PPTA_SPECS.spacing[k].label}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label htmlFor="tb-margin-mode" className="block text-[12px] font-semibold text-slate-700">
                          Margin Halaman
                        </label>
                        <select
                          id="tb-margin-mode"
                          value={data.marginMode}
                          onChange={(e) =>
                            setData({ ...data, marginMode: e.target.value as MarginMode })
                          }
                          className={INPUT_CLASS}
                        >
                          {(Object.keys(PPTA_SPECS.margins) as MarginMode[]).map((k) => (
                            <option key={k} value={k}>
                              {PPTA_SPECS.margins[k].label}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* SECTION 2: PENGESAHAN & AI */}
            {section === 'approval' && (
              <div className="space-y-5">
                <div className="border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">Pengesahan &amp; AI</h2>
                </div>

                {/* AI Declaration */}
                <div className="space-y-3 rounded-xl border border-slate-200/80 bg-slate-50/70 p-4">
                  <label className="inline-flex cursor-pointer items-center gap-2.5 text-[13px] font-semibold text-slate-900">
                    <input
                      type="checkbox"
                      checked={data.usedAi}
                      onChange={(e) => setData({ ...data, usedAi: e.target.checked })}
                      className="h-4 w-4 rounded border-slate-300 text-[#0B2545]"
                    />
                    Saya menggunakan bantuan AI dalam penyusunan naskah
                  </label>
                  {data.usedAi && (
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                      <div>
                        <label htmlFor="tb-ai-tools" className="block text-[12px] font-semibold text-slate-700">
                          Nama Alat / Layanan AI
                        </label>
                        <input
                          id="tb-ai-tools"
                          type="text"
                          value={data.aiToolsUsed}
                          onChange={(e) => setData({ ...data, aiToolsUsed: e.target.value })}
                          placeholder="Mis. Grammarly, ChatGPT"
                          className={INPUT_CLASS}
                        />
                      </div>
                      <div>
                        <label htmlFor="tb-field-8" className="block text-[12px] font-semibold text-slate-700">
                          Tujuan Penggunaan
                        </label>
                        <input id="tb-field-8"
                          type="text"
                          value={data.aiUsageReason}
                          onChange={(e) => setData({ ...data, aiUsageReason: e.target.value })}
                          placeholder="Mis. penyuntingan bahasa dan cek ejaan"
                          className={INPUT_CLASS}
                        />
                      </div>
                    </div>
                  )}
                </div>

                {/* Examiners */}
                <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                  <div>
                    <label htmlFor="tb-field-9" className="block text-[12.5px] font-semibold text-slate-700">
                      Tim Penguji 1
                    </label>
                    <input id="tb-field-9"
                      type="text"
                      value={data.examiner1Name}
                      onChange={(e) => setData({ ...data, examiner1Name: e.target.value })}
                      placeholder="Nama dan gelar penguji 1"
                      className={INPUT_CLASS}
                    />
                  </div>
                  <div>
                    <label htmlFor="tb-field-10" className="block text-[12.5px] font-semibold text-slate-700">
                      Tim Penguji 2
                    </label>
                    <input id="tb-field-10"
                      type="text"
                      value={data.examiner2Name}
                      onChange={(e) => setData({ ...data, examiner2Name: e.target.value })}
                      placeholder="Nama dan gelar penguji 2"
                      className={INPUT_CLASS}
                    />
                  </div>
                </div>

                {/* Supervisors */}
                <div className="space-y-4 border-t border-slate-100 pt-4">
                  <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                    <div>
                      <label htmlFor="tb-field-11" className="block text-[12.5px] font-semibold text-slate-700">
                        Pembimbing 1
                      </label>
                      <input id="tb-field-11"
                        type="text"
                        value={data.supervisor1Name}
                        onChange={(e) => setData({ ...data, supervisor1Name: e.target.value })}
                        placeholder="Nama dan gelar pembimbing 1"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-12" className="block text-[12.5px] font-semibold text-slate-700">
                        NIP Pembimbing 1
                      </label>
                      <input id="tb-field-12"
                        type="text"
                        value={data.supervisor1Nip}
                        onChange={(e) => setData({ ...data, supervisor1Nip: e.target.value })}
                        placeholder="NIP pembimbing 1"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-13" className="block text-[12.5px] font-semibold text-slate-700">
                        Pembimbing 2 (opsional)
                      </label>
                      <input id="tb-field-13"
                        type="text"
                        value={data.supervisor2Name}
                        onChange={(e) => setData({ ...data, supervisor2Name: e.target.value })}
                        placeholder="Nama dan gelar pembimbing 2"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-14" className="block text-[12.5px] font-semibold text-slate-700">
                        NIP Pembimbing 2
                      </label>
                      <input id="tb-field-14"
                        type="text"
                        value={data.supervisor2Nip}
                        onChange={(e) => setData({ ...data, supervisor2Nip: e.target.value })}
                        placeholder="NIP pembimbing 2"
                        className={INPUT_CLASS}
                      />
                    </div>
                  </div>

                  {showSup3 ? (
                    <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                      <div>
                        <div className="flex items-center justify-between">
                          <label htmlFor="tb-sup3-name" className="text-[12.5px] font-semibold text-slate-700">
                            Pembimbing 3
                          </label>
                          <button
                            type="button"
                            onClick={() => {
                              setShowSup3(false);
                              setData({ ...data, supervisor3Name: '', supervisor3Nip: '' });
                            }}
                            className="text-[12px] font-medium text-rose-700 hover:underline"
                          >
                            Hapus
                          </button>
                        </div>
                        <input
                          id="tb-sup3-name"
                          type="text"
                          value={data.supervisor3Name || ''}
                          onChange={(e) => setData({ ...data, supervisor3Name: e.target.value })}
                          placeholder="Nama dan gelar pembimbing 3"
                          className={INPUT_CLASS}
                        />
                      </div>
                      <div>
                        <label htmlFor="tb-sup3-nip" className="block text-[12.5px] font-semibold text-slate-700">
                          NIP Pembimbing 3
                        </label>
                        <input
                          id="tb-sup3-nip"
                          type="text"
                          value={data.supervisor3Nip || ''}
                          onChange={(e) => setData({ ...data, supervisor3Nip: e.target.value })}
                          placeholder="NIP pembimbing 3"
                          className={INPUT_CLASS}
                        />
                      </div>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setShowSup3(true)}
                      className="inline-flex items-center gap-1 text-[12.5px] font-semibold text-[#0B2545] hover:underline"
                    >
                      <Plus className="h-3.5 w-3.5" /> Tambah Pembimbing 3
                    </button>
                  )}
                </div>

                {/* Officials & Dates */}
                <div className="space-y-4 border-t border-slate-100 pt-4">
                  <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                    <div>
                      <label htmlFor="tb-field-15" className="block text-[12.5px] font-semibold text-slate-700">
                        Ketua Program Studi
                      </label>
                      <input id="tb-field-15"
                        type="text"
                        value={data.headOfProdiName}
                        onChange={(e) => setData({ ...data, headOfProdiName: e.target.value })}
                        placeholder="Nama dan gelar Kaprodi"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-16" className="block text-[12.5px] font-semibold text-slate-700">
                        NIP Kaprodi
                      </label>
                      <input id="tb-field-16"
                        type="text"
                        value={data.headOfProdiNip}
                        onChange={(e) => setData({ ...data, headOfProdiNip: e.target.value })}
                        placeholder="NIP Kaprodi"
                        className={INPUT_CLASS}
                      />
                    </div>
                  </div>

                  <label className="inline-flex cursor-pointer items-center gap-2 text-[13px] font-medium text-slate-700">
                    <input
                      type="checkbox"
                      checked={data.showSecondOfficial === true}
                      onChange={(e) => setData({ ...data, showSecondOfficial: e.target.checked })}
                      className="h-4 w-4 rounded border-slate-300 text-[#0B2545]"
                    />
                    Tambahkan pejabat pengesah kedua (Ketua Departemen / Wakil Dekan / Dekan)
                  </label>

                  {data.showSecondOfficial === true && (
                    <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                      <div className="sm:col-span-2">
                        <label htmlFor="tb-dept-title" className="block text-[12.5px] font-semibold text-slate-700">
                          Jabatan Pejabat Kedua
                        </label>
                        <input
                          id="tb-dept-title"
                          type="text"
                          value={data.headOfDeptTitle}
                          onChange={(e) => setData({ ...data, headOfDeptTitle: e.target.value })}
                          placeholder="Mis. Ketua Departemen Ilmu Komputer"
                          className={INPUT_CLASS}
                        />
                      </div>
                      <div>
                        <label htmlFor="tb-field-17" className="block text-[12.5px] font-semibold text-slate-700">
                          Nama Pejabat Kedua
                        </label>
                        <input id="tb-field-17"
                          type="text"
                          value={data.headOfDeptName}
                          onChange={(e) => setData({ ...data, headOfDeptName: e.target.value })}
                          placeholder="Nama dan gelar pejabat"
                          className={INPUT_CLASS}
                        />
                      </div>
                      <div>
                        <label htmlFor="tb-field-18" className="block text-[12.5px] font-semibold text-slate-700">
                          NIP Pejabat Kedua
                        </label>
                        <input id="tb-field-18"
                          type="text"
                          value={data.headOfDeptNip}
                          onChange={(e) => setData({ ...data, headOfDeptNip: e.target.value })}
                          placeholder="NIP pejabat"
                          className={INPUT_CLASS}
                        />
                      </div>
                    </div>
                  )}

                  <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                    <div>
                      <label htmlFor="tb-field-19" className="block text-[12.5px] font-semibold text-slate-700">
                        Tanggal Ujian
                      </label>
                      <input id="tb-field-19"
                        type="text"
                        value={data.examDate}
                        onChange={(e) => setData({ ...data, examDate: e.target.value })}
                        placeholder="Mis. 14 Mei 2026"
                        className={INPUT_CLASS}
                      />
                    </div>
                    <div>
                      <label htmlFor="tb-field-20" className="block text-[12.5px] font-semibold text-slate-700">
                        Bulan &amp; Tahun Lulus
                      </label>
                      <input id="tb-field-20"
                        type="text"
                        value={data.graduationMonthYear}
                        onChange={(e) => setData({ ...data, graduationMonthYear: e.target.value })}
                        placeholder="Mis. Mei 2026"
                        className={INPUT_CLASS}
                      />
                    </div>
                  </div>
                </div>
              </div>
            )}

            {/* SECTION 3: ABSTRAK / RINGKASAN & SOROTAN */}
            {section === 'summary' && (
              <div className="space-y-5">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">
                    {tpl.usesGraphicalSummary ? 'Ringkasan & Sorotan' : 'Abstrak & Sorotan'}
                  </h2>
                  <button
                    type="button"
                    onClick={handleAutoTranslate}
                    disabled={translating}
                    className="rounded-xl border border-slate-200 bg-white px-3.5 py-1.5 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50 disabled:opacity-50"
                  >
                    {translating
                      ? 'Menerjemahkan...'
                      : isEn
                        ? 'Terjemahkan EN ke ID'
                        : 'Terjemahkan ID ke EN'}
                  </button>
                </div>

                {/* Optional Toggles for Sorotan & Abstrak Grafis */}
                <div className="flex flex-wrap gap-5 rounded-xl border border-slate-200/80 bg-slate-50/70 px-4 py-3">
                  <label className="inline-flex cursor-pointer items-center gap-2 text-[13px] font-medium text-slate-700">
                    <input
                      type="checkbox"
                      checked={data.includeHighlights !== false}
                      onChange={(e) => setData({ ...data, includeHighlights: e.target.checked })}
                      className="h-4 w-4 rounded border-slate-300 text-[#0B2545]"
                    />
                    Sertakan {isEn ? 'Highlights' : 'Sorotan'} (opsional)
                  </label>
                  <label className="inline-flex cursor-pointer items-center gap-2 text-[13px] font-medium text-slate-700">
                    <input
                      type="checkbox"
                      checked={data.includeGraphicalAbstract !== false}
                      onChange={(e) =>
                        setData({ ...data, includeGraphicalAbstract: e.target.checked })
                      }
                      className="h-4 w-4 rounded border-slate-300 text-[#0B2545]"
                    />
                    Sertakan {tpl.usesGraphicalSummary ? 'Ringkasan Visual' : 'Abstrak Grafis'} (opsional)
                  </label>
                </div>

                {/* Sorotan */}
                {data.includeHighlights !== false && (
                <div className="space-y-2.5">
                  <div className="flex items-center justify-between">
                    <span className="text-[12.5px] font-semibold text-slate-700">
                      {isEn
                        ? 'Highlights (3 sampai 5 poin, maks. 100 karakter)'
                        : 'Sorotan (3 sampai 5 poin, maks. 100 karakter)'}
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        const key = isEn ? 'highlightsEn' : 'highlightsId';
                        if (data[key].length < 5) {
                          setData({ ...data, [key]: [...data[key], ''] });
                        }
                      }}
                      className="text-[12px] font-semibold text-[#0B2545] hover:underline"
                    >
                      + Tambah poin
                    </button>
                  </div>
                  {(isEn ? data.highlightsEn : data.highlightsId).map((pt, i) => (
                    <div key={i} className="flex items-center gap-2">
                      <input
                        type="text"
                        aria-label={`Poin sorotan ${i + 1}`}
                        value={pt}
                        placeholder={`Poin sorotan ${i + 1}`}
                        onChange={(e) => {
                          const key = isEn ? 'highlightsEn' : 'highlightsId';
                          const next = [...data[key]];
                          next[i] = e.target.value;
                          setData({ ...data, [key]: next });
                        }}
                        className="flex-1 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                      />
                      <span
                        className={`w-14 text-right text-[11.5px] font-medium tabular-nums ${
                          pt.length <= 100 ? 'text-slate-500' : 'text-rose-700'
                        }`}
                      >
                        {pt.length}/100
                      </span>
                      {(isEn ? data.highlightsEn : data.highlightsId).length > 1 && (
                        <button
                          type="button"
                          onClick={() => {
                            const key = isEn ? 'highlightsEn' : 'highlightsId';
                            setData({ ...data, [key]: data[key].filter((_, idx) => idx !== i) });
                          }}
                          className="text-slate-400 hover:text-rose-600"
                          title="Hapus poin"
                        >
                          <Trash2 className="h-4 w-4" />
                        </button>
                      )}
                    </div>
                  ))}
                </div>
                )}

                {/* Graphical Title */}
                {data.includeGraphicalAbstract !== false && (
                <div>
                  <div className="flex items-center justify-between">
                    <label htmlFor="tb-ga-title" className="text-[12.5px] font-semibold text-slate-700">
                      Judul {tpl.usesGraphicalSummary ? 'Ringkasan Visual' : 'Abstrak Grafis'}
                    </label>
                    <span
                      className={`text-[11.5px] font-semibold ${
                        gaWords <= 6 ? 'text-slate-500' : 'text-rose-700'
                      }`}
                    >
                      {gaWords} / 6 kata inti
                    </span>
                  </div>
                  <input
                    id="tb-ga-title"
                    type="text"
                    value={gaTitle}
                    onChange={(e) =>
                      setData(
                        isEn
                          ? { ...data, graphicalAbstractTitleEn: e.target.value }
                          : { ...data, graphicalAbstractTitleId: e.target.value },
                      )
                    }
                    placeholder="Judul singkat maksimal 6 kata inti"
                    className={INPUT_CLASS}
                  />
                </div>
                )}

                {/* Abstract OR Ringkasan */}
                {tpl.usesGraphicalSummary ? (
                  <div className="space-y-4 border-t border-slate-100 pt-4">
                    <div>
                      <label htmlFor="tb-ringkasan-id" className="block text-[12.5px] font-semibold text-slate-700">
                        RINGKASAN (Bahasa Indonesia, maks. 2 halaman)
                      </label>
                      <textarea
                        id="tb-ringkasan-id"
                        rows={5}
                        value={data.ringkasanId || ''}
                        onChange={(e) => setData({ ...data, ringkasanId: e.target.value })}
                        placeholder="Tulis ringkasan bahasa Indonesia"
                        className={INPUT_CLASS}
                      />
                      <input
                        type="text"
                        value={data.keywordsId}
                        onChange={(e) => setData({ ...data, keywordsId: e.target.value })}
                        placeholder="Kata kunci (maks. 5, pisahkan koma)"
                        className={INPUT_CLASS}
                      />
                      {sortedKwId.length > 0 && (
                        <p className="mt-1 text-[11.5px] text-slate-500">
                          Urut abjad ({sortedKwId.length}/5): {sortedKwId.join(', ')}
                        </p>
                      )}
                    </div>
                    <div>
                      <label htmlFor="tb-field-21" className="block text-[12.5px] font-semibold text-slate-700">
                        SUMMARY (English, otomatis miring di dokumen)
                      </label>
                      <textarea id="tb-field-21"
                        rows={5}
                        value={data.ringkasanEn || ''}
                        onChange={(e) => setData({ ...data, ringkasanEn: e.target.value })}
                        placeholder="Write English summary"
                        className={`${INPUT_CLASS} italic`}
                      />
                      <input
                        type="text"
                        value={data.keywordsEn}
                        onChange={(e) => setData({ ...data, keywordsEn: e.target.value })}
                        placeholder="Keywords (max 5, comma-separated)"
                        className={`${INPUT_CLASS} italic`}
                      />
                    </div>
                  </div>
                ) : (
                  <div className="space-y-4 border-t border-slate-100 pt-4">
                    <div>
                      <div className="flex items-center justify-between">
                        <label htmlFor="tb-abstract-id" className="text-[12.5px] font-semibold text-slate-700">
                          ABSTRAK (Bahasa Indonesia)
                        </label>
                        <span
                          className={`text-[11.5px] font-semibold ${
                            absIdWords <= 200 ? 'text-slate-500' : 'text-rose-700'
                          }`}
                        >
                          {absIdWords} / 200 kata
                        </span>
                      </div>
                      <textarea
                        id="tb-abstract-id"
                        rows={5}
                        value={data.abstractId}
                        onChange={(e) => setData({ ...data, abstractId: e.target.value })}
                        placeholder="Tulis abstrak bahasa Indonesia dalam satu paragraf"
                        className={INPUT_CLASS}
                      />
                      <input
                        type="text"
                        value={data.keywordsId}
                        onChange={(e) => setData({ ...data, keywordsId: e.target.value })}
                        placeholder="Kata kunci (maks. 5, pisahkan koma)"
                        className={INPUT_CLASS}
                      />
                      {sortedKwId.length > 0 && (
                        <p className="mt-1 text-[11.5px] text-slate-500">
                          Urut abjad ({sortedKwId.length}/5): {sortedKwId.join(', ')}
                        </p>
                      )}
                    </div>

                    <div>
                      <div className="flex items-center justify-between">
                        <label htmlFor="tb-abstract-en" className="text-[12.5px] font-semibold text-slate-700">
                          ABSTRACT (English, otomatis miring di dokumen)
                        </label>
                        <span
                          className={`text-[11.5px] font-semibold ${
                            absEnWords <= 200 ? 'text-slate-500' : 'text-rose-700'
                          }`}
                        >
                          {absEnWords} / 200 kata
                        </span>
                      </div>
                      <textarea
                        id="tb-abstract-en"
                        rows={5}
                        value={data.abstractEn}
                        onChange={(e) => setData({ ...data, abstractEn: e.target.value })}
                        placeholder="Write English abstract in one paragraph"
                        className={`${INPUT_CLASS} italic`}
                      />
                      <input
                        type="text"
                        value={data.keywordsEn}
                        onChange={(e) => setData({ ...data, keywordsEn: e.target.value })}
                        placeholder="Keywords (max 5, comma-separated)"
                        className={`${INPUT_CLASS} italic`}
                      />
                    </div>
                  </div>
                )}

                <div className="border-t border-slate-100 pt-4">
                  <label htmlFor="tb-prakata" className="block text-[12.5px] font-semibold text-slate-700">
                    {isEn ? 'Preface' : 'Prakata'}
                  </label>
                  <textarea
                    id="tb-prakata"
                    rows={4}
                    value={data.prakata}
                    onChange={(e) => setData({ ...data, prakata: e.target.value })}
                    placeholder="Tulis prakata dan ucapan terima kasih"
                    className={INPUT_CLASS}
                  />
                </div>
              </div>
            )}

            {/* SECTION 4: BAB & TABEL */}
            {section === 'chapters' && (
              <div className="space-y-5">
                <div className="border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">Bab &amp; Tabel</h2>
                </div>

                {data.templateId === 'skripsi_saintek' && (
                  <label className="inline-flex cursor-pointer items-center gap-2 text-[13px] font-medium text-slate-800">
                    <input
                      type="checkbox"
                      checked={data.includeTinjauanPustaka}
                      onChange={(e) => handleToggleTinjauanPustaka(e.target.checked)}
                      className="h-4 w-4 rounded border-slate-300 text-[#0B2545]"
                    />
                    Sertakan Bab II Tinjauan Pustaka
                  </label>
                )}

                <div className="space-y-6">
                  {data.chapters.map((ch, chIdx) => (
                    <div key={ch.id} className="space-y-3 border-b border-slate-200 pb-5 last:border-b-0">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <h3 className="text-[14px] font-bold text-slate-900">
                          {ch.roman} {ch.title}
                        </h3>
                        <div className="flex items-center gap-3">
                          <button
                            type="button"
                            disabled={exportingChapterId === ch.id}
                            onClick={() => handleDownloadSingleChapter(ch.id, ch.roman, ch.title)}
                            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11.5px] font-medium text-slate-700 transition hover:border-slate-300 hover:bg-white disabled:opacity-50"
                            title="Unduh bab ini saja sebagai file .docx sesuai format PPTA 2026"
                          >
                            {exportingChapterId === ch.id ? (
                              <Loader2 className="h-3 w-3 animate-spin" />
                            ) : (
                              <FileDown className="h-3 w-3" />
                            )}
                            Unduh Bab (.docx)
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              setData((prev) => ({
                                ...prev,
                                chapters: prev.chapters.map((c, idx) =>
                                  c.id !== ch.id
                                    ? c
                                    : {
                                        ...c,
                                        subchapters: [
                                          ...c.subchapters,
                                          {
                                            id: `sub-${Date.now()}`,
                                            number: `${idx + 1}.${c.subchapters.length + 1}`,
                                            title: isEn ? 'New Subchapter' : 'Subbab Baru',
                                            body: '',
                                          },
                                        ],
                                      },
                                ),
                              }))
                            }
                            className="inline-flex items-center gap-1 text-[12px] font-semibold text-[#0B2545] hover:underline"
                          >
                            <Plus className="h-3.5 w-3.5" /> Tambah subbab
                          </button>
                        </div>
                      </div>

                      <div className="space-y-3">
                        {ch.subchapters.map((sub) => (
                          <div key={sub.id} className="rounded-xl border border-slate-200/80 bg-slate-50/40 p-3.5">
                            <div className="flex items-center gap-2.5">
                              <span className="text-[12.5px] font-bold text-slate-500">
                                {sub.number}
                              </span>
                              <input
                                type="text"
                                value={sub.title}
                                onChange={(e) =>
                                  setData((prev) => ({
                                    ...prev,
                                    chapters: prev.chapters.map((c) =>
                                      c.id !== ch.id
                                        ? c
                                        : {
                                            ...c,
                                            subchapters: c.subchapters.map((s) =>
                                              s.id !== sub.id ? s : { ...s, title: e.target.value },
                                            ),
                                          },
                                    ),
                                  }))
                                }
                                className="flex-1 border-b border-transparent pb-0.5 text-[13px] font-semibold text-slate-900 focus:border-slate-300 focus:outline-none"
                              />
                              {ch.subchapters.length > 1 && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setData((prev) => ({
                                      ...prev,
                                      chapters: prev.chapters.map((c) => {
                                        if (c.id !== ch.id) return c;
                                        const rest = c.subchapters.filter((s) => s.id !== sub.id);
                                        return {
                                          ...c,
                                          subchapters: rest.map((s, sIdx) => ({
                                            ...s,
                                            number: `${chIdx + 1}.${sIdx + 1}`,
                                          })),
                                        };
                                      }),
                                    }))
                                  }
                                  className="text-slate-400 hover:text-rose-600"
                                  title="Hapus subbab"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              )}
                            </div>
                            <textarea
                              rows={3}
                              value={sub.body}
                              placeholder="Tulis isi subbab atau biarkan kosong untuk diisi di Word"
                              onChange={(e) =>
                                setData((prev) => ({
                                  ...prev,
                                  chapters: prev.chapters.map((c) =>
                                    c.id !== ch.id
                                      ? c
                                      : {
                                          ...c,
                                          subchapters: c.subchapters.map((s) =>
                                            s.id !== sub.id ? s : { ...s, body: e.target.value },
                                          ),
                                        },
                                  ),
                                }))
                              }
                              className="mt-2 w-full resize-y rounded border border-slate-200 bg-slate-50/50 p-2.5 text-[12.5px] leading-relaxed text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>

                {data.tables && data.tables.length > 0 && (
                  <div className="space-y-2 border-t border-slate-200 pt-4">
                    <h3 className="text-[13px] font-bold text-slate-900">
                      Tabel Terlampir ({data.tables.length})
                    </h3>
                    {data.tables.map((t) => (
                      <div
                        key={t.id}
                        className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200/80 px-3.5 py-2.5 text-[12.5px]"
                      >
                        <span className="font-medium text-slate-800">
                          Tabel {t.tableNumber} {t.caption}
                        </span>
                        <div className="flex items-center gap-2">
                          <select
                            value={t.targetChapterHint}
                            onChange={(e) =>
                              setData((prev) => ({
                                ...prev,
                                tables: (prev.tables || []).map((x) =>
                                  x.id === t.id
                                    ? {
                                        ...x,
                                        targetChapterHint: e.target.value as
                                          | 'hasil'
                                          | 'metode'
                                          | 'pendahuluan',
                                      }
                                    : x,
                                ),
                              }))
                            }
                            className="rounded border border-slate-300 bg-white px-2 py-1 text-[12px]"
                          >
                            <option value="pendahuluan">Masuk Pendahuluan</option>
                            <option value="metode">Masuk Metode</option>
                            <option value="hasil">Masuk Hasil</option>
                          </select>
                          <button
                            type="button"
                            onClick={() =>
                              setData((prev) => ({
                                ...prev,
                                tables: (prev.tables || []).filter((x) => x.id !== t.id),
                              }))
                            }
                            className="text-slate-400 hover:text-rose-600"
                            title="Hapus tabel"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {/* SECTION 5: DAFTAR PUSTAKA */}
            {section === 'references' && (
              <div className="space-y-5">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">Daftar Pustaka</h2>
                  <div className="flex items-center gap-3 text-[12.5px] font-semibold">
                    <button
                      type="button"
                      onClick={() => bibFileInputRef.current?.click()}
                      className="text-[#0B2545] hover:underline"
                    >
                      Impor .bib
                    </button>
                    {data.references.length > 0 && (
                      <button
                        type="button"
                        onClick={handleExportBib}
                        className="text-slate-600 hover:text-slate-950 hover:underline"
                      >
                        Ekspor .bib
                      </button>
                    )}
                  </div>
                </div>

                {/* Search DOI / Title */}
                <div>
                  <label htmlFor="tb-cr-query" className="block text-[12.5px] font-semibold text-slate-700">
                    Cari lewat DOI atau judul artikel
                  </label>
                  <div className="mt-1.5 flex gap-2">
                    <input
                      id="tb-cr-query"
                      type="text"
                      value={crQuery}
                      onChange={(e) => setCrQuery(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleCrossrefSearch();
                        }
                      }}
                      placeholder="Tempel DOI (mis. 10.1038/...) atau ketik judul"
                      className="flex-1 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={handleCrossrefSearch}
                      disabled={crLoading || !crQuery.trim()}
                      className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white transition hover:bg-[#133866] disabled:opacity-50"
                    >
                      {crLoading ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Search className="h-3.5 w-3.5" />
                      )}
                      Cari
                    </button>
                  </div>
                  {crError && <p className="mt-1.5 text-[12px] text-rose-700">{crError}</p>}
                  {crResults.length > 0 && (
                    <div className="mt-3 divide-y divide-slate-100 rounded-xl border border-slate-200/80">
                      {crResults.map((res) => {
                        const fmt = formatBibliographyCSE(res, data.language, true);
                        const added = Boolean(crAddedIds[res.id]);
                        return (
                          <div
                            key={res.id}
                            className="flex items-start justify-between gap-3 p-3 text-[13px]"
                          >
                            <p className="font-ppta leading-snug text-slate-800">
                              {fmt.segments.map((seg, i) =>
                                seg.italic ? (
                                  <em key={i}>{seg.text}</em>
                                ) : (
                                  <span key={i}>{seg.text}</span>
                                ),
                              )}
                            </p>
                            <button
                              type="button"
                              onClick={() => {
                                setData((prev) => ({
                                  ...prev,
                                  references: [
                                    ...prev.references,
                                    {
                                      ...res,
                                      id: `ref-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                                    },
                                  ],
                                }));
                                setCrAddedIds((prev) => ({ ...prev, [res.id]: true }));
                              }}
                              className={`shrink-0 rounded-xl px-3 py-1.5 text-[12px] font-semibold transition ${
                                added
                                  ? 'bg-teal-50 text-teal-800'
                                  : 'border border-slate-200 text-slate-800 hover:bg-slate-50'
                              }`}
                            >
                              {added ? 'Ditambah' : 'Tambah'}
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>

                {/* Manual Add */}
                <div className="space-y-3 border-t border-slate-100 pt-4">
                  <div className="text-[12.5px] font-semibold text-slate-700">Tambah manual</div>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                    <select
                      value={newRef.type}
                      onChange={(e) =>
                        setNewRef({ ...newRef, type: e.target.value as ReferenceType })
                      }
                      className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                    >
                      <option value="journal">Artikel Jurnal</option>
                      <option value="book">Buku</option>
                      <option value="proceeding">Prosiding</option>
                      <option value="thesis">Skripsi / Tesis / Disertasi</option>
                      <option value="website">Sumber Internet</option>
                    </select>
                    <input
                      type="text"
                      placeholder="Penulis (mis. Sunarti E, Purwani R)"
                      value={newRef.authors}
                      onChange={(e) => setNewRef({ ...newRef, authors: e.target.value })}
                      className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none sm:col-span-2"
                    />
                    <input
                      type="text"
                      placeholder="Tahun"
                      value={newRef.year}
                      onChange={(e) => setNewRef({ ...newRef, year: e.target.value })}
                      className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Judul karya"
                      value={newRef.title}
                      onChange={(e) => setNewRef({ ...newRef, title: e.target.value })}
                      className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none sm:col-span-2"
                    />
                    <input
                      type="text"
                      placeholder={
                        newRef.type === 'book'
                          ? 'Penerbit (otomatis disingkat sesuai PPTA)'
                          : newRef.type === 'thesis'
                            ? 'Institusi (mis. Institut Pertanian Bogor)'
                            : 'Nama Jurnal / Prosiding / Situs'
                      }
                      value={newRef.source}
                      onChange={(e) => setNewRef({ ...newRef, source: e.target.value })}
                      className={`rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none ${
                        newRef.type === 'book' ? 'sm:col-span-3' : 'sm:col-span-2'
                      }`}
                    />
                    {newRef.type === 'journal' && (
                      <input
                        type="text"
                        placeholder="Vol(No):Hal"
                        value={newRef.volume || ''}
                        onChange={(e) => setNewRef({ ...newRef, volume: e.target.value })}
                        className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                      />
                    )}
                    {(newRef.type === 'thesis' || newRef.type === 'proceeding') && (
                      <input
                        type="text"
                        placeholder="Kota (mis. Bogor)"
                        value={newRef.city || ''}
                        onChange={(e) => setNewRef({ ...newRef, city: e.target.value })}
                        className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                      />
                    )}
                    {newRef.type === 'website' && (
                      <input
                        type="text"
                        placeholder="Tautan URL"
                        value={newRef.doiOrUrl || ''}
                        onChange={(e) => setNewRef({ ...newRef, doiOrUrl: e.target.value })}
                        className="rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] transition focus:border-[#0B2545] focus:bg-white focus:outline-none"
                      />
                    )}
                  </div>
                  {newRef.type === 'book' && newRef.source.trim() && (
                    <p className="text-[12px] text-slate-600">
                      Singkatan penerbit:{' '}
                      <strong>{abbreviatePublisherSupplement9(newRef.source)}</strong>
                    </p>
                  )}
                  {refError && (
                    <p
                      role="alert"
                      className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-1.5 text-[12px] font-medium text-rose-800"
                    >
                      {refError}
                    </p>
                  )}
                  <button
                    type="button"
                    onClick={handleAddManualRef}
                    className="rounded-xl border border-slate-200 bg-white px-4 py-2 text-[12.5px] font-semibold text-slate-800 transition hover:bg-slate-50"
                  >
                    + Tambah ke daftar
                  </button>
                </div>

                {/* Saved References */}
                <div className="border-t border-slate-100 pt-4">
                  {sortedRefs.length === 0 ? (
                    <p className="text-[13px] text-slate-400">
                      Belum ada referensi. Cari lewat DOI, impor file .bib, atau tambah manual di atas.
                    </p>
                  ) : (
                    <div className="divide-y divide-slate-100">
                      {sortedRefs.map((ref) => {
                        const fmt = formatBibliographyCSE(ref, data.language, true);
                        const inText = formatInTextCitationCSE(
                          ref.authors,
                          ref.year,
                          data.language,
                        );
                        return (
                          <div
                            key={ref.id}
                            className="flex items-start justify-between gap-3 py-3 text-[13px]"
                          >
                            <div className="min-w-0 flex-1">
                              <p className="font-ppta leading-snug text-slate-900">
                                {fmt.segments.map((seg, i) =>
                                  seg.italic ? (
                                    <em key={i}>{seg.text}</em>
                                  ) : (
                                    <span key={i}>{seg.text}</span>
                                  ),
                                )}
                              </p>
                              <div className="mt-1 flex items-center gap-3 text-[11.5px] text-slate-500">
                                <span>{inText}</span>
                                <button
                                  type="button"
                                  onClick={() => {
                                    navigator.clipboard?.writeText(inText);
                                    setCopiedId(ref.id);
                                    setTimeout(() => setCopiedId(null), 1500);
                                  }}
                                  className="inline-flex items-center gap-1 font-semibold text-[#0B2545] hover:underline"
                                >
                                  <Copy className="h-3 w-3" />
                                  {copiedId === ref.id ? 'Disalin' : 'Salin sitasi'}
                                </button>
                              </div>
                            </div>
                            <button
                              type="button"
                              onClick={() =>
                                setData({
                                  ...data,
                                  references: data.references.filter((r) => r.id !== ref.id),
                                })
                              }
                              className="text-slate-400 hover:text-rose-600"
                              title="Hapus referensi"
                            >
                              <Trash2 className="h-4 w-4" />
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* SECTION 6: RIWAYAT HIDUP */}
            {section === 'biography' && (
              <div className="space-y-4">
                <div className="border-b border-slate-100 pb-3">
                  <h2 className="text-[17px] font-bold text-slate-900">Riwayat Hidup</h2>
                </div>
                <textarea
                  rows={8}
                  value={data.biography}
                  onChange={(e) => setData({ ...data, biography: e.target.value })}
                  placeholder="Tulis riwayat hidup singkat (tempat dan tanggal lahir, riwayat pendidikan, aktivitas atau prestasi)"
                  className={INPUT_CLASS}
                />
              </div>
            )}

            {/* Clean Bottom Section Footer */}
            <div className="mt-8 flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 pt-4">
              {prevSection ? (
                <button
                  type="button"
                  onClick={() => setSection(prevSection.id)}
                  className="text-[13px] font-semibold text-slate-600 hover:text-slate-950"
                >
                  ← {prevSection.label}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => setScreen(1)}
                  className="text-[13px] font-semibold text-slate-600 hover:text-slate-950"
                >
                  ← Ganti templat
                </button>
              )}

              <div className="flex items-center gap-3">
                {nextSection ? (
                  <>
                      <button
                        type="button"
                        onClick={() => setScreen(3)}
                        className="rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[13px] font-semibold text-slate-700 transition hover:bg-slate-50"
                      >
                        Langsung pratinjau
                      </button>
                      <button
                        type="button"
                        onClick={() => setSection(nextSection.id)}
                        className="rounded-xl bg-[#0B2545] px-4 py-2 text-[13px] font-semibold text-white transition hover:bg-[#133866]"
                      >
                        Lanjut: {nextSection.label}
                      </button>
                    </>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setScreen(3)}
                      className="rounded-xl bg-[#0B2545] px-5 py-2 text-[13px] font-semibold text-white transition hover:bg-[#133866]"
                    >
                      Lanjut ke Pratinjau &amp; Unduh
                    </button>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ========================================================================
          SCREEN 3: PRATINJAU WORD UTUH & UNDUH
         ======================================================================== */}
      {screen === 3 && (
        <GeneratedDocxPreview
          data={data}
          templateLabel={isEn ? tpl.labelEn : tpl.labelId}
          onBackToEdit={() => setScreen(2)}
          onDownloadDocx={handleDownloadDocx}
          onDownloadLatex={handleDownloadLatex}
          downloadingDocx={downloadingDocx}
          downloadingLatex={downloadingLatex}
        />
      )}
      {clearModalOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4 backdrop-blur-[2px]"
            onClick={() => setClearModalOpen(false)}
          >
            <div
              role="dialog"
              aria-modal="true"
              aria-labelledby="clear-draft-title"
              className="w-full max-w-md rounded-2xl border border-slate-200/80 bg-white p-6 shadow-xl"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h3 id="clear-draft-title" className="text-[16px] font-bold text-slate-900">
                    Kosongkan Isian?
                  </h3>
                  <p className="mt-1 text-[13px] leading-relaxed text-slate-600">
                    Pilih apakah ingin mengosongkan bagian{' '}
                    <strong className="text-slate-900">{activeSectionLabel}</strong> saja atau
                    seluruh draf naskah.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setClearModalOpen(false)}
                  className="rounded-lg p-1 text-slate-400 transition hover:bg-slate-100 hover:text-slate-700"
                  aria-label="Tutup"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>

              <div className="mt-5 space-y-2">
                <button
                  type="button"
                  onClick={handleClearCurrentSection}
                  className="w-full rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-[13px] font-semibold text-slate-800 transition hover:bg-slate-50"
                >
                  Kosongkan Bagian Ini Saja ({activeSectionLabel})
                </button>
                <button
                  type="button"
                  onClick={handleClearAll}
                  className="w-full rounded-xl bg-rose-600 px-4 py-2.5 text-[13px] font-semibold text-white transition hover:bg-rose-700"
                >
                  Kosongkan Semua Bagian
                </button>
                <button
                  type="button"
                  onClick={() => setClearModalOpen(false)}
                  className="w-full rounded-xl px-4 py-2 text-[12.5px] font-medium text-slate-500 transition hover:bg-slate-100 hover:text-slate-800"
                >
                  Batal
                </button>
              </div>
            </div>
          </div>,
          document.body,
        )}
    </div>
  );
};
