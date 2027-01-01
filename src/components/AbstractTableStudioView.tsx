import type React from 'react';
import { useMemo, useRef, useState } from 'react';
import { saveAs } from 'file-saver';
import {
  AlertCircle,
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowRight,
  Check,
  ClipboardPaste,
  Copy,
  Download,
  FileText,
  FileUp,
  Languages,
  Loader2,
  Plus,
  Table2,
  Trash2,
} from 'lucide-react';
import {
  type AbstractBuilderFields,
  type ColumnAlign,
  PPTA_TABLE_PRESETS,
  type PptaTableSpec,
  type TableInsertPosition,
  composeAbstract2026,
  generateAbstractOnlyDocx,
  generatePptaTableDocx,
  injectPptaTableIntoExistingDocx,
  normalizeTableCaptionPpta,
  parseSpreadsheetPaste,
} from '../engine/abstractAndTableGen';
import { type DocumentLanguage, countWords, sortKeywordsAlphabetically } from '../engine/pptaRules';
import { translateAbstractBundle } from '../engine/translator';

interface AbstractTableStudioViewProps {
  forcedMode?: 'abstract' | 'table';
  onApplyAbstractToTemplate?: (payload: {
    titleId?: string;
    titleEn?: string;
    abstractId?: string;
    keywordsId?: string;
    highlightsId?: string[];
    abstractEn?: string;
    keywordsEn?: string;
    highlightsEn?: string[];
  }) => void;
}

const BLANK_ABSTRACT_FIELDS: AbstractBuilderFields = {
  language: 'id',
  authorName: '',
  title: '',
  supervisors: '',
  background: '',
  objective: '',
  method: '',
  results: '',
  implication: '',
};

const MAX_DOCX_BYTES = 35 * 1024 * 1024;

const SAMPLE_ABSTRACT_FIELDS: AbstractBuilderFields = {
  language: 'id',
  authorName: 'Nadia Kusuma Wardani',
  title: 'Pengaruh Dosis Pupuk Organik Cair Limbah Ikan terhadap Pertumbuhan Selada Hidroponik',
  supervisors: 'Prof. Dr. Ir. Sandra Arifin Aziz, M.S. dan Dr. Ir. Ahmad Junaedi, M.Si.',
  background:
    'Ketergantungan budi daya selada hidroponik terhadap nutrisi sintetis AB-mix meningkatkan biaya produksi usaha skala kecil',
  objective:
    'Penelitian ini bertujuan menganalisis pengaruh penambahan pupuk organik cair limbah ikan terhadap pertumbuhan vegetatif dan bobot panen selada hidroponik',
  method:
    'Percobaan menggunakan rancangan acak lengkap lima taraf dosis dengan empat ulangan pada sistem hidroponik rakit apung selama 35 hari',
  results:
    'Penambahan dosis 15 mL/L meningkatkan indeks klorofil daun dan menghasilkan bobot segar tertinggi sekaligus menurunkan biaya nutrisi sebesar 27%',
  implication:
    'Pemanfaatan limbah ikan sebagai pupuk organik cair berpotensi menjadi alternatif nutrisi hidroponik yang ekonomis dan berkelanjutan',
};

export const AbstractTableStudioView: React.FC<AbstractTableStudioViewProps> = ({
  forcedMode,
  onApplyAbstractToTemplate,
}) => {
  const [internalMode, setInternalMode] = useState<'abstract' | 'table'>(forcedMode || 'abstract');
  const mode = forcedMode || internalMode;

  // ================= ABSTRACT & KEYWORD GENERATOR STATE =================
  const [absFields, setAbsFields] = useState<AbstractBuilderFields>(BLANK_ABSTRACT_FIELDS);
  const [customKeywords, setCustomKeywords] = useState<string>('');
  const [translatedTitle, setTranslatedTitle] = useState<string>('');
  const [translatedAbstract, setTranslatedAbstract] = useState<string>('');
  const [translatedKeywords, setTranslatedKeywords] = useState<string[]>([]);
  const [translatedHighlights, setTranslatedHighlights] = useState<string[]>([]);
  const [translating, setTranslating] = useState(false);
  const [translateError, setTranslateError] = useState<string | null>(null);

  const [copiedAbs, setCopiedAbs] = useState(false);
  const [appliedToTpl, setAppliedToTpl] = useState(false);
  const [downloadingAbs, setDownloadingAbs] = useState(false);

  const generatedAbs = useMemo(() => composeAbstract2026(absFields), [absFields]);
  const activeKeywords = useMemo(() => {
    if (customKeywords.trim()) return sortKeywordsAlphabetically(customKeywords);
    return generatedAbs.suggestedKeywords;
  }, [customKeywords, generatedAbs.suggestedKeywords]);

  const targetLang: DocumentLanguage = absFields.language === 'id' ? 'en' : 'id';

  const handleAutoTranslate = async () => {
    setTranslating(true);
    setTranslateError(null);
    try {
      const res = await translateAbstractBundle({
        from: absFields.language,
        to: targetLang,
        title: absFields.title,
        abstractText: generatedAbs.paragraph,
        keywords: activeKeywords,
        highlights: generatedAbs.highlights,
      });
      setTranslatedTitle(res.title);
      setTranslatedAbstract(res.abstractText);
      setTranslatedKeywords(res.keywords);
      setTranslatedHighlights(res.highlights);
    } catch (err) {
      setTranslateError(
        err instanceof Error
          ? `Gagal menerjemahkan otomatis (${err.message}). Pastikan koneksi internet aktif.`
          : 'Gagal menerjemahkan otomatis.',
      );
    } finally {
      setTranslating(false);
    }
  };

  // ================= TABLE GENERATOR STATE =================
  const [tableSpec, setTableSpec] = useState<PptaTableSpec>({
    language: 'id',
    tableNumber: '1',
    caption: '',
    headers: ['Kolom 1', 'Kolom 2', 'Kolom 3'],
    alignments: ['left', 'right', 'right'],
    rows: [
      ['', '', ''],
      ['', '', ''],
    ],
    sourceNote: '',
    footnotes: [''],
    fontSizePt: 10,
  });
  const [copiedTable, setCopiedTable] = useState(false);

  const [pasteBoxOpen, setPasteBoxOpen] = useState(false);
  const [pasteInput, setPasteInput] = useState('');
  const [pasteError, setPasteError] = useState<string | null>(null);
  const [downloadingTbl, setDownloadingTbl] = useState(false);
  const [injectPos, setInjectPos] = useState<TableInsertPosition>('after_hasil');
  const [injectingTbl, setInjectingTbl] = useState(false);
  const [injectFeedback, setInjectFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(
    null,
  );
  const injectInputRef = useRef<HTMLInputElement>(null);

  const handleDownloadAbstractDocx = async () => {
    setDownloadingAbs(true);
    try {
      const isIdSource = absFields.language === 'id';
      const blob = await generateAbstractOnlyDocx({
        authorName: absFields.authorName,
        titleId: isIdSource ? absFields.title : translatedTitle || absFields.title,
        titleEn: isIdSource ? translatedTitle || absFields.title : absFields.title,
        supervisorsId: absFields.supervisors,
        supervisorsEn: absFields.supervisors,
        abstractId: isIdSource ? generatedAbs.paragraph : translatedAbstract || generatedAbs.paragraph,
        keywordsId: isIdSource
          ? activeKeywords.join(', ')
          : translatedKeywords.join(', ') || activeKeywords.join(', '),
        abstractEn: isIdSource ? translatedAbstract : generatedAbs.paragraph,
        keywordsEn: isIdSource
          ? translatedKeywords.join(', ') || activeKeywords.join(', ')
          : activeKeywords.join(', '),
        highlightsId: isIdSource ? generatedAbs.highlights : translatedHighlights,
      });
      saveAs(blob, 'Abstrak_Bilingual_Sorotan_PPTA_IPB_2026.docx');
    } catch (err) {
      setTranslateError(
        err instanceof Error ? `Gagal membuat berkas .docx abstrak (${err.message}).` : 'Gagal membuat berkas .docx abstrak.',
      );
    } finally {
      setDownloadingAbs(false);
    }
  };

  const handleCopyAbstract = async () => {
    const primaryBlock = `${generatedAbs.paragraph}\n\n${absFields.language === 'en' ? 'Keywords' : 'Kata kunci'}: ${activeKeywords.join(', ')}`;
    const translatedBlock = translatedAbstract.trim()
      ? `\n\n---\n\n${translatedAbstract}\n\n${targetLang === 'en' ? 'Keywords' : 'Kata kunci'}: ${translatedKeywords.join(', ')}`
      : '';
    if (!navigator.clipboard?.writeText) {
      setTranslateError('Clipboard tidak tersedia di peramban ini. Silakan salin manual.');
      return;
    }
    try {
      await navigator.clipboard.writeText(primaryBlock + translatedBlock);
      setCopiedAbs(true);
      setTimeout(() => setCopiedAbs(false), 1600);
    } catch {
      setTranslateError('Izin clipboard ditolak. Silakan salin teks abstrak secara manual.');
    }
  };

  const handleApplyToTemplate = () => {
    if (onApplyAbstractToTemplate) {
      if (absFields.language === 'id') {
        onApplyAbstractToTemplate({
          titleId: absFields.title.toUpperCase(),
          abstractId: generatedAbs.paragraph,
          keywordsId: activeKeywords.join(', '),
          highlightsId: generatedAbs.highlights,
          ...(translatedAbstract.trim()
            ? {
                titleEn: (translatedTitle || absFields.title).toUpperCase(),
                abstractEn: translatedAbstract,
                keywordsEn: translatedKeywords.join(', '),
                highlightsEn: translatedHighlights,
              }
            : {}),
        });
      } else {
        onApplyAbstractToTemplate({
          titleEn: absFields.title.toUpperCase(),
          abstractEn: generatedAbs.paragraph,
          keywordsEn: activeKeywords.join(', '),
          highlightsEn: generatedAbs.highlights,
          ...(translatedAbstract.trim()
            ? {
                titleId: (translatedTitle || absFields.title).toUpperCase(),
                abstractId: translatedAbstract,
                keywordsId: translatedKeywords.join(', '),
                highlightsId: translatedHighlights,
              }
            : {}),
        });
      }
    }
    setAppliedToTpl(true);
    setTimeout(() => setAppliedToTpl(false), 2500);
  };

  // Table mutations
  const updateHeader = (ci: number, val: string) => {
    const next = [...tableSpec.headers];
    next[ci] = val;
    setTableSpec({ ...tableSpec, headers: next });
  };

  const updateCell = (ri: number, ci: number, val: string) => {
    const next = tableSpec.rows.map((r, i) => (i === ri ? r.map((c, j) => (j === ci ? val : c)) : r));
    setTableSpec({ ...tableSpec, rows: next });
  };

  const cycleAlign = (ci: number) => {
    const order: ColumnAlign[] = ['left', 'center', 'right'];
    const curr = tableSpec.alignments[ci] || 'left';
    const nextAlign = order[(order.indexOf(curr) + 1) % order.length];
    const next = [...tableSpec.alignments];
    next[ci] = nextAlign;
    setTableSpec({ ...tableSpec, alignments: next });
  };

  const addColumn = () => {
    setTableSpec({
      ...tableSpec,
      headers: [...tableSpec.headers, `Kolom ${tableSpec.headers.length + 1}`],
      alignments: [...tableSpec.alignments, 'right'],
      rows: tableSpec.rows.map((r) => [...r, '0,00']),
    });
  };

  const removeColumn = (ci: number) => {
    if (tableSpec.headers.length <= 2) return;
    setTableSpec({
      ...tableSpec,
      headers: tableSpec.headers.filter((_, i) => i !== ci),
      alignments: tableSpec.alignments.filter((_, i) => i !== ci),
      rows: tableSpec.rows.map((r) => r.filter((_, i) => i !== ci)),
    });
  };

  const addRow = () => {
    setTableSpec({
      ...tableSpec,
      rows: [...tableSpec.rows, tableSpec.headers.map((_, i) => (i === 0 ? 'Baris baru' : '0,00'))],
    });
  };

  const removeRow = (ri: number) => {
    if (tableSpec.rows.length <= 1) return;
    setTableSpec({ ...tableSpec, rows: tableSpec.rows.filter((_, i) => i !== ri) });
  };

  const handleImportSpreadsheet = () => {
    setPasteError(null);
    const parsed = parseSpreadsheetPaste(pasteInput);
    if (!parsed) {
      setPasteError('Pastikan minimal ada 2 baris & 2 kolom (copy langsung dari Excel/Google Sheets atau format CSV).');
      return;
    }
    setTableSpec({
      ...tableSpec,
      headers: parsed.headers,
      rows: parsed.rows,
      alignments: parsed.alignments,
    });
    setPasteBoxOpen(false);
    setPasteInput('');
  };

  const handleCopyTableRich = async () => {
    const prefix = tableSpec.language === 'en' ? 'Table' : 'Tabel';
    const num = tableSpec.tableNumber.replace(/[.:]+$/, '') || '1';
    const cap = normalizeTableCaptionPpta(tableSpec.caption);
    const escHtml = (s: string) =>
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

    // Compute smart column widths based on max text length so headers & species names don't wrap awkwardly
    const colWeights = tableSpec.headers.map((h, ci) => {
      const maxLen = Math.max(
        h.length,
        ...tableSpec.rows.map((r) => (r[ci] || '').length),
        8,
      );
      return ci === 0 ? Math.max(maxLen * 1.15, 18) : Math.max(maxLen, 10);
    });
    const totalWeight = colWeights.reduce((a, b) => a + b, 0);
    const colWidthsPct = colWeights.map((w) => `${((w / totalWeight) * 100).toFixed(1)}%`);

    // Explicit margin:0cm; text-indent:0cm; line-height:normal overrides Word's PPTA 1cm Normal indent!
    const pReset = (align: string, sizePt: number, bold = false, marginCss = '0cm') =>
      `margin:${marginCss};padding:0;text-indent:0cm;mso-para-margin:0cm;line-height:normal;text-align:${align};font-family:'Times New Roman',Times,serif;font-size:${sizePt}pt;color:#000000;${bold ? 'font-weight:bold;' : 'font-weight:normal;'}`;

    const headerCells = tableSpec.headers
      .map((h, ci) => {
        const align = tableSpec.alignments[ci] || 'left';
        return `<th width="${colWidthsPct[ci]}" valign="middle" style="width:${colWidthsPct[ci]};vertical-align:middle;padding:3.5pt 6pt;border-top:1pt solid #000000;mso-border-top-alt:solid #000000 1.0pt;border-bottom:0.5pt solid #000000;mso-border-bottom-alt:solid #000000 0.5pt;border-left:none;border-right:none;background:transparent;"><p style="${pReset(align, tableSpec.fontSizePt, true)}">${escHtml(h)}</p></th>`;
      })
      .join('');

    const bodyRowsHtml = tableSpec.rows
      .map((row, ri) => {
        const isLast = ri === tableSpec.rows.length - 1;
        const bottomBorder = isLast
          ? 'border-bottom:1pt solid #000000;mso-border-bottom-alt:solid #000000 1.0pt;'
          : 'border-bottom:none;';
        const cells = tableSpec.headers
          .map((_, ci) => {
            const align = tableSpec.alignments[ci] || 'left';
            return `<td width="${colWidthsPct[ci]}" valign="middle" style="width:${colWidthsPct[ci]};vertical-align:middle;padding:2.5pt 6pt ${isLast ? '3.5pt' : '2.5pt'} 6pt;border-top:none;border-left:none;border-right:none;${bottomBorder}"><p style="${pReset(align, tableSpec.fontSizePt, false)}">${escHtml(row[ci] || '')}</p></td>`;
          })
          .join('');
        return `<tr>${cells}</tr>`;
      })
      .join('');

    const notesHtml: string[] = [];
    const notesPlain: string[] = [];
    let noteIdx = 0;
    const letters = 'abcdefghij';
    if (tableSpec.sourceNote.trim()) {
      const m = letters[noteIdx++];
      const lbl = tableSpec.language === 'en' ? 'Source' : 'Sumber';
      notesHtml.push(
        `<p style="${pReset('left', 10, false, '3pt 0cm 0cm 0cm')}"><sup style="font-size:7.5pt;">${m}</sup> ${lbl}: ${escHtml(tableSpec.sourceNote.trim())}</p>`,
      );
      notesPlain.push(`${m} ${lbl}: ${tableSpec.sourceNote.trim()}`);
    }
    for (const fn of tableSpec.footnotes.filter((f) => f.trim())) {
      const m = letters[noteIdx++] || '*';
      notesHtml.push(
        `<p style="${pReset('left', 10, false, notesHtml.length === 0 ? '3pt 0cm 0cm 0cm' : '1pt 0cm 0cm 0cm')}"><sup style="font-size:7.5pt;">${m}</sup> ${escHtml(fn.trim())}</p>`,
      );
      notesPlain.push(`${m} ${fn.trim()}`);
    }

    const html = `<html><head><meta charset="utf-8"></head><body><!--StartFragment-->
<p style="${pReset('center', 12, false, '0cm 0cm 4pt 0cm')}">${prefix} ${escHtml(num)} ${escHtml(cap)}</p>
<table cellspacing="0" cellpadding="0" border="0" width="100%" style="width:100%;border-collapse:collapse;mso-table-lspace:0pt;mso-table-rspace:0pt;border-left:none;border-right:none;border-top:1pt solid #000000;border-bottom:1pt solid #000000;">
<thead><tr>${headerCells}</tr></thead>
<tbody>${bodyRowsHtml}</tbody>
</table>
${notesHtml.join('\n')}
<!--EndFragment--></body></html>`;

    const plain = [
      `${prefix} ${num} ${cap}`,
      tableSpec.headers.join('\t'),
      ...tableSpec.rows.map((r) => tableSpec.headers.map((_, ci) => r[ci] || '').join('\t')),
      ...notesPlain,
    ].join('\n');

    try {
      if (navigator.clipboard && typeof ClipboardItem !== 'undefined') {
        await navigator.clipboard.write([
          new ClipboardItem({
            'text/html': new Blob([html], { type: 'text/html' }),
            'text/plain': new Blob([plain], { type: 'text/plain' }),
          }),
        ]);
      } else {
        await navigator.clipboard.writeText(plain);
      }
      setCopiedTable(true);
      setTimeout(() => setCopiedTable(false), 2000);
    } catch {
      if (!navigator.clipboard?.writeText) {
        setInjectFeedback({
          type: 'err',
          text: 'Clipboard tidak tersedia di peramban ini. Gunakan Unduh Word (.docx).',
        });
        return;
      }
      try {
        await navigator.clipboard.writeText(plain);
        setCopiedTable(true);
        setTimeout(() => setCopiedTable(false), 2000);
      } catch {
        setInjectFeedback({
          type: 'err',
          text: 'Izin clipboard ditolak. Gunakan Unduh Word (.docx) sebagai alternatif.',
        });
      }
    }
  };

  const handleDownloadTableDocx = async () => {
    setDownloadingTbl(true);
    setInjectFeedback(null);
    try {
      const blob = await generatePptaTableDocx(tableSpec);
      saveAs(blob, `Tabel_${tableSpec.tableNumber.replace(/[^0-9.]/g, '') || '1'}_PPTA_IPB_2026.docx`);
    } catch (err) {
      setInjectFeedback({
        type: 'err',
        text: err instanceof Error ? err.message : 'Gagal membuat berkas .docx tabel.',
      });
    } finally {
      setDownloadingTbl(false);
    }
  };

  const handleInjectTableToDocx = async (file: File | undefined) => {
    if (!file) return;
    if (file.size > MAX_DOCX_BYTES) {
      setInjectFeedback({
        type: 'err',
        text: 'Ukuran berkas .docx melebihi batas aman 35 MB. Kompres gambar di dalam Word terlebih dahulu.',
      });
      if (injectInputRef.current) injectInputRef.current.value = '';
      return;
    }
    setInjectingTbl(true);
    setInjectFeedback(null);
    try {
      const buf = await file.arrayBuffer();
      const { blob, outputFileName, insertedNear } = await injectPptaTableIntoExistingDocx(
        buf,
        tableSpec,
        injectPos,
        file.name,
      );
      saveAs(blob, outputFileName);
      setInjectFeedback({
        type: 'ok',
        text: `Tabel berhasil disisipkan (${insertedNear}) dan diunduh sebagai ${outputFileName}.`,
      });
    } catch (err) {
      setInjectFeedback({
        type: 'err',
        text: err instanceof Error ? err.message : 'Gagal menyisipkan tabel ke file .docx.',
      });
    } finally {
      setInjectingTbl(false);
      if (injectInputRef.current) injectInputRef.current.value = '';
    }
  };

  const cleanCaptionPreview = normalizeTableCaptionPpta(tableSpec.caption);
  const labelPrefix = tableSpec.language === 'en' ? 'Table' : 'Tabel';

  return (
    <div className="space-y-5">
      {/* Compact Segmented Mode Bar (hidden when embedded in ToolsHubView) */}
      {!forcedMode && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200/80 bg-white px-5 py-3.5 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
          <div className="inline-flex rounded-xl bg-slate-100/90 p-1">
            <button
              type="button"
              onClick={() => setInternalMode('abstract')}
              className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-[12.5px] font-semibold transition ${
                mode === 'abstract'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-500 hover:text-slate-800'
              }`}
            >
              <FileText className="h-3.5 w-3.5" />
              Penyusun Abstrak
            </button>
            <button
              type="button"
              onClick={() => setInternalMode('table')}
              className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-[12.5px] font-semibold transition ${
                mode === 'table'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-500 hover:text-slate-800'
              }`}
            >
              <Table2 className="h-3.5 w-3.5" />
              Penyusun Tabel
            </button>
          </div>
          {mode === 'abstract' && (
            <button
              type="button"
              onClick={() => setAbsFields(SAMPLE_ABSTRACT_FIELDS)}
              className="rounded-xl border border-slate-200 bg-white px-3.5 py-1.5 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
            >
              Isi Contoh
            </button>
          )}
        </div>
      )}

      {/* ================= MODE 1: ABSTRACT & TRANSLATE ================= */}
      {mode === 'abstract' && (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
          {/* Left: 5-Component Guided Builder */}
          <div className="space-y-3.5 rounded-2xl border border-[#1b1e23]/10 bg-white p-6 lg:col-span-6">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-[15px] font-bold text-slate-900">
                Komponen Abstrak
              </h3>
              <div className="flex items-center gap-2">
                <select
                  value={absFields.language}
                  onChange={(e) =>
                    setAbsFields({ ...absFields, language: e.target.value as DocumentLanguage })
                  }
                  className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs font-semibold"
                >
                  <option value="id">Sumber: Bahasa Indonesia</option>
                  <option value="en">Source: English</option>
                </select>
                {forcedMode && (
                  <>
                    <button
                      type="button"
                      onClick={() => setAbsFields(SAMPLE_ABSTRACT_FIELDS)}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
                    >
                      Isi Contoh
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setAbsFields(BLANK_ABSTRACT_FIELDS);
                        setCustomKeywords('');
                        setTranslatedTitle('');
                        setTranslatedAbstract('');
                        setTranslatedKeywords([]);
                        setTranslatedHighlights([]);
                      }}
                      className="rounded-lg border border-rose-200/80 bg-rose-50/40 p-1.5 text-rose-700 transition hover:bg-rose-50"
                      title="Kosongkan semua"
                      aria-label="Kosongkan semua"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </>
                )}
              </div>
            </div>

            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              <div>
                <label htmlFor="at-field-1" className="text-[11px] font-semibold text-slate-600">Nama Penulis</label>
                <input id="at-field-1"
                  type="text"
                  value={absFields.authorName}
                  onChange={(e) => setAbsFields({ ...absFields, authorName: e.target.value })}
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
                />
              </div>
              <div>
                <label htmlFor="at-field-2" className="text-[11px] font-semibold text-slate-600">Pembimbing</label>
                <input id="at-field-2"
                  type="text"
                  value={absFields.supervisors}
                  onChange={(e) => setAbsFields({ ...absFields, supervisors: e.target.value })}
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
                />
              </div>
            </div>

            <div>
              <label htmlFor="at-field-3" className="text-[11px] font-semibold text-slate-600">Judul Tugas Akhir</label>
              <input id="at-field-3"
                type="text"
                value={absFields.title}
                onChange={(e) => setAbsFields({ ...absFields, title: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold"
              />
            </div>

            <div>
              <label htmlFor="at-field-4" className="text-[11px] font-semibold text-slate-700">
                1. Latar Belakang Singkat (1 kalimat)
              </label>
              <textarea id="at-field-4"
                rows={2}
                value={absFields.background}
                onChange={(e) => setAbsFields({ ...absFields, background: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed"
              />
            </div>

            <div>
              <label htmlFor="at-field-5" className="text-[11px] font-semibold text-slate-700">
                2. Tujuan Tugas Akhir (Kata kerja terukur)
              </label>
              <textarea id="at-field-5"
                rows={2}
                value={absFields.objective}
                onChange={(e) => setAbsFields({ ...absFields, objective: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed"
              />
            </div>

            <div>
              <label htmlFor="at-field-6" className="text-[11px] font-semibold text-slate-700">
                3. Metode / Pendekatan
              </label>
              <textarea id="at-field-6"
                rows={2}
                value={absFields.method}
                onChange={(e) => setAbsFields({ ...absFields, method: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed"
              />
            </div>

            <div>
              <label htmlFor="at-field-7" className="text-[11px] font-semibold text-slate-700">
                4. Hasil &amp; Temuan Baru (Penekanan Utama + Angka Kunci)
              </label>
              <textarea id="at-field-7"
                rows={2}
                value={absFields.results}
                onChange={(e) => setAbsFields({ ...absFields, results: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed"
              />
            </div>

            <div>
              <label htmlFor="at-field-8" className="text-[11px] font-semibold text-slate-700">
                5. Implikasi / Manfaat Temuan
              </label>
              <textarea id="at-field-8"
                rows={2}
                value={absFields.implication}
                onChange={(e) => setAbsFields({ ...absFields, implication: e.target.value })}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed"
              />
            </div>

            <div className="border-t border-slate-100 pt-3">
              <label htmlFor="at-field-9" className="text-[11px] font-semibold text-slate-700">
                Kata Kunci Kustom (kosongkan untuk auto-ekstrak &amp; urut abjad otomatis)
              </label>
              <input id="at-field-9"
                type="text"
                value={customKeywords}
                onChange={(e) => setCustomKeywords(e.target.value)}
                placeholder={generatedAbs.suggestedKeywords.join(', ')}
                className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
              />
            </div>
          </div>

          {/* Right: Live Bilingual Abstract + Translate + Highlights */}
          <div className="space-y-4 rounded-2xl border border-[#1b1e23]/10 bg-white p-6 lg:col-span-6">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-[15px] font-bold text-slate-900">
                Pratinjau &amp; Terjemahan
              </h3>
              <span
                className={`rounded-lg px-2.5 py-1 text-[11.5px] font-bold tabular-nums ${
                  generatedAbs.wordCount === 0
                    ? 'bg-slate-100 text-slate-500'
                    : generatedAbs.isWithin200Limit
                      ? 'bg-teal-50 text-teal-800'
                      : 'bg-rose-50 text-rose-700'
                }`}
              >
                {generatedAbs.wordCount} / 200 kata
              </span>
            </div>

            {generatedAbs.warnings.length > 0 && (
              <div className="space-y-1 rounded-xl border border-rose-200 bg-rose-50 p-3 text-xs text-rose-800">
                {generatedAbs.warnings.map((w, i) => (
                  <div key={i} className="flex items-start gap-2">
                    <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                    <span>{w}</span>
                  </div>
                ))}
              </div>
            )}

            {/* Primary Language Abstract Box */}
            {generatedAbs.wordCount > 0 ? (
              <div className="rounded-xl bg-[#ebf0f7] p-4">
                <div className="folio-sheet font-ppta rounded-lg p-5 text-[13.5px] leading-snug text-[#1b1e23]">
                  <div className="text-center text-[14px] font-bold uppercase">
                    {absFields.language === 'en' ? 'ABSTRACT' : 'ABSTRAK'}
                  </div>
                  {(absFields.authorName.trim() || absFields.title.trim()) && (
                    <p className="mt-2.5 text-justify">
                      {absFields.authorName.trim() && (
                        <strong>{absFields.authorName.toUpperCase()}. </strong>
                      )}
                      {absFields.title.trim() && <>{absFields.title}. </>}
                      {absFields.supervisors.trim() && (
                        <>
                          {absFields.language === 'en' ? 'Supervised by' : 'Dibimbing oleh'}{' '}
                          {absFields.supervisors.replace(/\.+$/, '')}.
                        </>
                      )}
                    </p>
                  )}
                  <p className="mt-2.5 indent-8 text-justify">{generatedAbs.paragraph}</p>
                  {activeKeywords.length > 0 && (
                    <p className="mt-2.5 text-left">
                      <strong>{absFields.language === 'en' ? 'Keywords:' : 'Kata kunci:'}</strong>{' '}
                      {activeKeywords.join(', ')}
                    </p>
                  )}
                </div>
              </div>
            ) : (
              <div className="rounded-xl border border-dashed border-slate-200 bg-slate-50/60 px-5 py-10 text-center text-[13px] text-slate-500">
                Isi komponen di sebelah kiri atau klik <strong>Isi Contoh</strong> untuk melihat pratinjau abstrak.
              </div>
            )}

            {/* Translate Panel */}
            <div className="rounded-xl border border-slate-200/80 bg-slate-50/70 p-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="inline-flex items-center gap-2 text-[12.5px] font-semibold text-slate-800">
                  <Languages className="h-4 w-4 text-[#0B2545]" />
                  Terjemahan {absFields.language === 'id' ? 'Indonesia ke Inggris' : 'Inggris ke Indonesia'}
                </div>
                <button
                  type="button"
                  onClick={handleAutoTranslate}
                  disabled={translating || generatedAbs.wordCount === 0}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-[#0F766E] px-3.5 py-2 text-[12px] font-semibold text-white transition hover:bg-[#0B5D56] disabled:opacity-40"
                >
                  {translating ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <Languages className="h-3.5 w-3.5" />
                  )}
                  {translating
                    ? 'Menerjemahkan...'
                    : `Terjemahkan ke ${targetLang === 'en' ? 'Inggris' : 'Indonesia'}`}
                </button>
              </div>

              {translateError && (
                <p className="mt-2 text-xs font-medium text-rose-700">{translateError}</p>
              )}

              {translatedAbstract && (
                <div className="font-ppta mt-3 rounded-xl border border-slate-200 bg-white p-4 text-[13px] italic leading-snug text-slate-900">
                  <div className="flex items-center justify-between not-italic">
                    <span className="font-sans text-[11px] font-bold uppercase text-slate-500">
                      {targetLang === 'en' ? 'ABSTRACT' : 'ABSTRAK'}
                    </span>
                    <span className="font-sans text-[11px] font-semibold text-teal-800 tabular-nums">
                      {countWords(translatedAbstract)} / 200 {targetLang === 'en' ? 'kata' : 'kata'}
                    </span>
                  </div>
                  <textarea
                    rows={4}
                    value={translatedAbstract}
                    onChange={(e) => setTranslatedAbstract(e.target.value)}
                    className="mt-2 w-full rounded-lg border border-slate-200 bg-slate-50/40 p-2.5 text-[13px] italic leading-snug text-slate-900 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                  />
                  {translatedKeywords.length > 0 && (
                    <p className="mt-2 text-left">
                      <strong>{targetLang === 'en' ? 'Keywords:' : 'Kata kunci:'}</strong>{' '}
                      {translatedKeywords.join(', ')}
                    </p>
                  )}
                </div>
              )}
            </div>

            {/* Auto-Generated Sorotan */}
            {generatedAbs.highlights.length > 0 && (
              <div className="rounded-xl border border-slate-200/80 bg-slate-50/60 p-4">
                <div className="text-[12px] font-bold text-slate-800">
                  Ringkasan Poin Sorotan (Opsional)
                </div>
                <ul className="mt-2 space-y-1.5 text-[12.5px] text-slate-700">
                  {generatedAbs.highlights.map((h, i) => (
                    <li key={i} className="flex items-start justify-between gap-2">
                      <span>• {h}</span>
                      <span className="shrink-0 text-[11px] font-semibold text-slate-400 tabular-nums">
                        {h.length}/100
                      </span>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {appliedToTpl && (
              <div className="flex items-center gap-2 rounded-xl border border-teal-200 bg-teal-50 px-3.5 py-2 text-xs font-semibold text-teal-800">
                <Check className="h-4 w-4 shrink-0" />
                Sudah dikirim ke menu Buat Baru.
              </div>
            )}

            {/* Actions */}
            <div className="flex flex-wrap gap-2 pt-1">
              <button
                type="button"
                onClick={handleCopyAbstract}
                disabled={generatedAbs.wordCount === 0}
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-[12.5px] font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-40"
              >
                {copiedAbs ? <Check className="h-3.5 w-3.5 text-teal-600" /> : <Copy className="h-3.5 w-3.5" />}
                {copiedAbs ? 'Tersalin' : 'Salin Teks'}
              </button>
              <button
                type="button"
                onClick={handleApplyToTemplate}
                disabled={generatedAbs.wordCount === 0}
                className="inline-flex items-center gap-1.5 rounded-xl bg-[#0F766E] px-4 py-2.5 text-[12.5px] font-semibold text-white hover:bg-[#0B5D56] disabled:opacity-40"
              >
                {appliedToTpl ? <Check className="h-3.5 w-3.5" /> : <ArrowRight className="h-3.5 w-3.5" />}
                Kirim ke Buat Baru
              </button>
              <button
                type="button"
                onClick={handleDownloadAbstractDocx}
                disabled={downloadingAbs || generatedAbs.wordCount === 0}
                className="ts-button px-4 py-2.5 text-[12.5px]"
              >
                {downloadingAbs ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}
                Unduh Word (.docx)
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ================= MODE 2: TABLE EDITOR & PREVIEW ================= */}
      {mode === 'table' && (
        <div className="grid grid-cols-1 gap-5 xl:grid-cols-12">
          {/* Left: Table Editor */}
          <div className="min-w-0 space-y-4 rounded-2xl border border-[#1b1e23]/10 bg-white p-6 xl:col-span-7">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-[15px] font-bold text-slate-900">
                Data Tabel
              </h3>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => setPasteBoxOpen(!pasteBoxOpen)}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-semibold text-slate-700 hover:bg-slate-50"
                >
                  <ClipboardPaste className="h-3.5 w-3.5" />
                  Tempel dari Excel / CSV
                </button>
                <select
                  onChange={(e) => {
                    const preset = PPTA_TABLE_PRESETS[e.target.value];
                    if (preset) setTableSpec(preset);
                    e.target.value = '';
                  }}
                  defaultValue=""
                  className="rounded-xl border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-[12px] font-semibold text-slate-700"
                >
                  <option value="" disabled>
                    Isi Contoh...
                  </option>
                  <option value="statistik">Contoh: Statistik</option>
                  <option value="evaluasi_sistem">Contoh: Evaluasi Model</option>
                  <option value="ekonomi">Contoh: Data Ekonomi</option>
                </select>
                <button
                  type="button"
                  onClick={() =>
                    setTableSpec({
                      language: 'id',
                      tableNumber: '1',
                      caption: '',
                      headers: ['Kolom 1', 'Kolom 2', 'Kolom 3'],
                      alignments: ['left', 'right', 'right'],
                      rows: [
                        ['', '', ''],
                        ['', '', ''],
                      ],
                      sourceNote: '',
                      footnotes: [''],
                      fontSizePt: 10,
                    })
                  }
                  className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-2 text-rose-700 transition hover:bg-rose-50"
                  title="Kosongkan semua"
                  aria-label="Kosongkan semua"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>

            {pasteBoxOpen && (
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-4">
                <label htmlFor="at-field-10" className="text-xs font-bold text-emerald-950">
                  Copy tabel dari Microsoft Excel / Google Sheets / SPSS lalu Paste di sini:
                </label>
                <textarea id="at-field-10"
                  rows={5}
                  value={pasteInput}
                  onChange={(e) => {
                    setPasteInput(e.target.value);
                    if (pasteError) setPasteError(null);
                  }}
                  placeholder={"Perlakuan\tTinggi (cm)\tBobot (g)\nKontrol\t42,5\t18,2\nPupuk A\t51,3\t24,8"}
                  className="mt-2 w-full rounded-lg border border-emerald-200 bg-white p-2.5 font-mono text-xs"
                />
                {pasteError && (
                  <p
                    role="alert"
                    className="mt-2 rounded-lg border border-rose-200 bg-rose-50 px-2.5 py-1.5 text-xs font-medium text-rose-800"
                  >
                    {pasteError}
                  </p>
                )}
                <div className="mt-2 flex gap-2">
                  <button
                    type="button"
                    onClick={handleImportSpreadsheet}
                    className="rounded-lg bg-emerald-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-emerald-800"
                  >
                    Terapkan ke Tabel
                  </button>
                  <button
                    type="button"
                    onClick={() => setPasteBoxOpen(false)}
                    className="rounded-lg bg-white px-3 py-1.5 text-xs font-semibold text-slate-600 ring-1 ring-slate-200"
                  >
                    Batal
                  </button>
                </div>
              </div>
            )}

            {/* Caption & Table Settings */}
            <div className="grid grid-cols-1 items-end gap-3 sm:grid-cols-12">
              <div className="sm:col-span-2">
                <label htmlFor="at-field-11" className="block text-[11.5px] font-semibold text-slate-600">Bahasa</label>
                <select id="at-field-11"
                  value={tableSpec.language}
                  onChange={(e) =>
                    setTableSpec({ ...tableSpec, language: e.target.value as DocumentLanguage })
                  }
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-2 py-2 text-xs font-semibold"
                >
                  <option value="id">Tabel</option>
                  <option value="en">Table</option>
                </select>
              </div>
              <div className="sm:col-span-2">
                <label htmlFor="at-field-12" className="block text-[11.5px] font-semibold text-slate-600">Nomor</label>
                <input id="at-field-12"
                  type="text"
                  value={tableSpec.tableNumber}
                  onChange={(e) => setTableSpec({ ...tableSpec, tableNumber: e.target.value })}
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-2.5 py-2 text-xs font-semibold"
                />
              </div>
              <div className="sm:col-span-5">
                <label htmlFor="at-field-13" className="block text-[11.5px] font-semibold text-slate-600">
                  Judul Tabel
                </label>
                <input id="at-field-13"
                  type="text"
                  value={tableSpec.caption}
                  onChange={(e) => setTableSpec({ ...tableSpec, caption: e.target.value })}
                  placeholder="Frasa ringkas tanpa titik di akhir"
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                />
              </div>
              <div className="sm:col-span-3">
                <label htmlFor="at-field-14" className="block text-[11.5px] font-semibold text-slate-600">Font Isi</label>
                <select id="at-field-14"
                  value={tableSpec.fontSizePt}
                  onChange={(e) =>
                    setTableSpec({ ...tableSpec, fontSizePt: Number(e.target.value) as 10 | 11 | 12 })
                  }
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-2 py-2 text-xs font-semibold"
                >
                  <option value={10}>10 pt</option>
                  <option value={11}>11 pt</option>
                  <option value={12}>12 pt</option>
                </select>
              </div>
            </div>

            {/* Editable Grid */}
            <div className="overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full text-xs">
                <thead className="bg-slate-50">
                  <tr>
                    {tableSpec.headers.map((h, ci) => {
                      const al = tableSpec.alignments[ci] || 'left';
                      return (
                        <th key={ci} className="border-b border-slate-200 p-2 align-top">
                          <div className="flex items-center gap-1">
                            <input
                              type="text"
                              value={h}
                              onChange={(e) => updateHeader(ci, e.target.value)}
                              className="w-full min-w-[85px] rounded border border-slate-200 bg-white px-2 py-1 text-xs font-bold text-slate-900"
                            />
                            <button
                              type="button"
                              onClick={() => cycleAlign(ci)}
                              title={`Perataan kolom: ${al}`}
                              className="rounded border border-slate-200 bg-white p-1 text-slate-600 hover:bg-slate-100"
                            >
                              {al === 'left' && <AlignLeft className="h-3 w-3" />}
                              {al === 'center' && <AlignCenter className="h-3 w-3" />}
                              {al === 'right' && <AlignRight className="h-3 w-3" />}
                            </button>
                            {tableSpec.headers.length > 2 && (
                              <button
                                type="button"
                                onClick={() => removeColumn(ci)}
                                aria-label={`Hapus kolom ${h || ci + 1}`}
                                title={`Hapus kolom ${h || ci + 1}`}
                                className="rounded p-1 text-slate-400 hover:text-rose-600"
                              >
                                <Trash2 className="h-3 w-3" />
                              </button>
                            )}
                          </div>
                        </th>
                      );
                    })}
                    <th className="w-8 border-b border-slate-200 p-2" />
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {tableSpec.rows.map((row, ri) => (
                    <tr key={ri}>
                      {tableSpec.headers.map((_, ci) => (
                        <td key={ci} className="p-1.5">
                          <input
                            type="text"
                            value={row[ci] || ''}
                            onChange={(e) => updateCell(ri, ci, e.target.value)}
                            className="w-full min-w-[80px] rounded border border-slate-200 px-2 py-1 text-xs text-slate-800 focus:border-[#0F2B5B] focus:outline-none"
                          />
                        </td>
                      ))}
                      <td className="p-1.5 text-center">
                        <button
                          type="button"
                          onClick={() => removeRow(ri)}
                          aria-label={`Hapus baris ${ri + 1}`}
                          title={`Hapus baris ${ri + 1}`}
                          className="text-slate-400 hover:text-rose-600"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                onClick={addRow}
                className="inline-flex items-center gap-1 rounded-lg bg-slate-100 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-200"
              >
                <Plus className="h-3.5 w-3.5" /> Tambah Baris
              </button>
              <button
                type="button"
                onClick={addColumn}
                className="inline-flex items-center gap-1 rounded-lg bg-slate-100 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-200"
              >
                <Plus className="h-3.5 w-3.5" /> Tambah Kolom
              </button>
            </div>

            <div className="space-y-3 border-t border-slate-100 pt-3">
              <div>
                <label htmlFor="at-field-15" className="block text-[11.5px] font-semibold text-slate-700">
                  Sumber Tabel
                </label>
                <input id="at-field-15"
                  type="text"
                  value={tableSpec.sourceNote}
                  onChange={(e) => setTableSpec({ ...tableSpec, sourceNote: e.target.value })}
                  placeholder="Contoh: Data primer (2026)"
                  className="mt-1 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
                />
              </div>
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <span className="block text-[11.5px] font-semibold text-slate-700">
                    Catatan Kaki
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setTableSpec({ ...tableSpec, footnotes: [...tableSpec.footnotes, ''] })
                    }
                    className="inline-flex items-center gap-1 text-[11.5px] font-semibold text-[#0B2545] hover:underline"
                  >
                    <Plus className="h-3 w-3" /> Tambah catatan
                  </button>
                </div>
                {tableSpec.footnotes.map((fn, fi) => (
                  <div key={fi} className="flex items-center gap-2">
                    <input
                      type="text"
                      aria-label={`Catatan kaki ${fi + 1}`}
                      value={fn}
                      onChange={(e) => {
                        const next = [...tableSpec.footnotes];
                        next[fi] = e.target.value;
                        setTableSpec({ ...tableSpec, footnotes: next });
                      }}
                      placeholder={`Keterangan catatan kaki ${fi + 1}`}
                      className="flex-1 rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs"
                    />
                    {tableSpec.footnotes.length > 1 && (
                      <button
                        type="button"
                        onClick={() =>
                          setTableSpec({
                            ...tableSpec,
                            footnotes: tableSpec.footnotes.filter((_, idx) => idx !== fi),
                          })
                        }
                        className="rounded-lg p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                        title="Hapus catatan"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Right: Open-Table Preview + Direct Copy to Word/Docs + Download .docx */}
          <div className="flex min-w-0 flex-col justify-between rounded-2xl border border-[#1b1e23]/10 bg-white p-6 xl:col-span-5">
            <div>
              <h3 className="text-[15px] font-semibold tracking-[-0.01em] text-[#1b1e23]">
                Pratinjau Tabel
              </h3>

              <div className="mt-4 rounded-xl bg-[#ebf0f7] p-4">
                <div className="font-ppta select-text rounded-lg border border-[#1b1e23]/10 bg-white p-5 text-[#1b1e23] shadow-[0_1px_3px_rgba(11,37,69,0.06)]">
                <p className="mb-2 text-center text-[13px] leading-snug">
                  {labelPrefix} {tableSpec.tableNumber.replace(/[.:]+$/, '') || '1'}&nbsp;&nbsp;
                  {cleanCaptionPreview}
                </p>

                <div className="overflow-x-auto">
                  <table
                    className="w-full border-collapse"
                    style={{ fontSize: `${tableSpec.fontSizePt + 1}px` }}
                  >
                    <thead>
                      <tr className="border-y border-black">
                        {tableSpec.headers.map((h, ci) => (
                          <th
                            key={ci}
                            className="px-2 py-1.5 font-bold"
                            style={{ textAlign: tableSpec.alignments[ci] || 'left' }}
                          >
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="border-b-2 border-black">
                      {tableSpec.rows.map((row, ri) => (
                        <tr key={ri}>
                          {tableSpec.headers.map((_, ci) => (
                            <td
                              key={ci}
                              className="px-2 py-1"
                              style={{ textAlign: tableSpec.alignments[ci] || 'left' }}
                            >
                              {row[ci]}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="mt-1.5 space-y-0.5 text-[11px] leading-tight text-slate-800">
                  {tableSpec.sourceNote.trim() && (
                    <p>
                      <sup>a</sup> {tableSpec.language === 'en' ? 'Source' : 'Sumber'}:{' '}
                      {tableSpec.sourceNote}
                    </p>
                  )}
                  {tableSpec.footnotes
                    .filter((f) => f.trim())
                    .map((fn, idx) => {
                      const letter = 'abcdefghij'[idx + (tableSpec.sourceNote.trim() ? 1 : 0)] || '*';
                      return (
                        <p key={idx}>
                          <sup>{letter}</sup> {fn}
                        </p>
                      );
                    })}
                </div>
                </div>
              </div>
            </div>

            <div className="mt-5 flex flex-col gap-2">
              <button
                type="button"
                onClick={handleCopyTableRich}
                className="ts-button ts-button-teal w-full px-5 py-2.5 text-[13px]"
              >
                {copiedTable ? (
                  <>
                    <Check className="h-4 w-4" />
                    Tersalin
                  </>
                ) : (
                  <>
                    <Copy className="h-4 w-4" />
                    Salin Tabel
                  </>
                )}
              </button>
              <button
                type="button"
                onClick={handleDownloadTableDocx}
                disabled={downloadingTbl}
                className="ts-button w-full px-5 py-2.5 text-[13px]"
              >
                {downloadingTbl ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Download className="h-4 w-4" />
                )}
                Unduh Word (.docx)
              </button>

              <div className="mt-2 rounded-xl border border-slate-200 bg-slate-50/80 p-3">
                <div className="text-[11.5px] font-semibold text-slate-700">
                  Sisipkan Langsung ke Naskah (.docx)
                </div>
                <select
                  value={injectPos}
                  onChange={(e) => setInjectPos(e.target.value as TableInsertPosition)}
                  className="mt-1.5 w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[12px] text-slate-700 focus:border-[#0B2545] focus:outline-none"
                >
                  <option value="after_hasil">Setelah Bab Hasil &amp; Pembahasan</option>
                  <option value="after_metode">Setelah Bab Metode</option>
                  <option value="before_daftar_pustaka">Sebelum Daftar Pustaka</option>
                </select>
                <input
                  ref={injectInputRef}
                  type="file"
                  accept=".docx"
                  className="hidden"
                  onChange={(e) => {
                    handleInjectTableToDocx(e.target.files?.[0]);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  disabled={injectingTbl}
                  onClick={() => injectInputRef.current?.click()}
                  className="mt-2 inline-flex w-full items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-[12px] font-semibold text-slate-800 transition hover:border-[#0B2545] hover:text-[#0B2545] disabled:opacity-50"
                >
                  {injectingTbl ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <FileUp className="h-3.5 w-3.5" />
                  )}
                  Pilih .docx &amp; Sisipkan Tabel
                </button>
                {injectFeedback && (
                  <p
                    className={`mt-2 text-[11.5px] leading-snug ${
                      injectFeedback.type === 'ok' ? 'text-emerald-700' : 'text-rose-600'
                    }`}
                  >
                    {injectFeedback.text}
                  </p>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
