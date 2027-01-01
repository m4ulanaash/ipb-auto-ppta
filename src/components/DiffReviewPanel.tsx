import React, { useMemo, useState } from 'react';
import { saveAs } from 'file-saver';
import {
  AlertCircle,
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Columns2,
  Download,
  FileDiff,
  FileText,
  GitCompareArrows,
  LayoutTemplate,
  ListChecks,
  Printer,
  RotateCcw,
  Search,
} from 'lucide-react';
import { computeWordDiff } from '../engine/diffUtils';
import type { CheckStatus } from '../engine/pptaChecker';
import type { DiffTag, FormatResult, ParagraphTextDiff } from '../engine/pptaFormatter';
import { DocxVisualCompareView } from './DocxVisualCompareView';

interface DiffReviewPanelProps {
  result: FormatResult;
  originalFileName?: string;
  originalBuffer?: ArrayBuffer | null;
  originalRawText?: string;
  onRestoreOriginal?: () => void;
}

type ReviewTab = 'print' | 'text' | 'layout' | 'checks';
type TextDiffViewMode = 'inline' | 'split';

const TAG_META: Record<DiffTag, { label: string; badgeClass: string }> = {
  chapter: {
    label: 'Judul Bab',
    badgeClass: 'bg-indigo-50 text-indigo-800 border-indigo-200/80',
  },
  citation: {
    label: 'Sitasi CSE',
    badgeClass: 'bg-sky-50 text-sky-800 border-sky-200/80',
  },
  supplement4: {
    label: 'Suplemen 4 (SI)',
    badgeClass: 'bg-teal-50 text-teal-800 border-teal-200/80',
  },
  eyd: {
    label: 'EYD V',
    badgeClass: 'bg-amber-50 text-amber-900 border-amber-200/80',
  },
  caption: {
    label: 'Caption',
    badgeClass: 'bg-purple-50 text-purple-800 border-purple-200/80',
  },
  spacing: {
    label: 'Spasi Ganda',
    badgeClass: 'bg-slate-100 text-slate-700 border-slate-200',
  },
  format: {
    label: 'Font & Tata Letak',
    badgeClass: 'bg-violet-50 text-violet-800 border-violet-200/80',
  },
};

function statusBadge(status: CheckStatus) {
  if (status === 'pass') {
    return (
      <span className="inline-flex items-center gap-1 rounded-md bg-teal-50 px-2 py-0.5 text-[11px] font-semibold text-teal-800 ring-1 ring-teal-200/80">
        <CheckCircle2 className="h-3 w-3" />
        Lulus
      </span>
    );
  }
  if (status === 'warning') {
    return (
      <span className="inline-flex items-center gap-1 rounded-md bg-amber-50 px-2 py-0.5 text-[11px] font-semibold text-amber-800 ring-1 ring-amber-200/80">
        <AlertTriangle className="h-3 w-3" />
        Peringatan
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1 rounded-md bg-rose-50 px-2 py-0.5 text-[11px] font-semibold text-rose-800 ring-1 ring-rose-200/80">
      <AlertCircle className="h-3 w-3" />
      Gagal
    </span>
  );
}

const InlineDiffText: React.FC<{ before: string; after: string }> = ({ before, after }) => {
  const chunks = useMemo(() => computeWordDiff(before, after), [before, after]);
  return (
    <p className="font-ppta text-[14.5px] leading-relaxed text-slate-800 break-words">
      {chunks.map((ch, idx) => {
        if (ch.type === 'remove') {
          return (
            <del
              key={idx}
              className="mx-0.5 rounded bg-rose-100/90 px-1 py-0.5 text-rose-900 line-through decoration-rose-500/80"
            >
              {ch.text}
            </del>
          );
        }
        if (ch.type === 'add') {
          return (
            <ins
              key={idx}
              className="mx-0.5 rounded bg-emerald-100/90 px-1 py-0.5 font-semibold text-emerald-950 no-underline ring-1 ring-emerald-300/60"
            >
              {ch.text}
            </ins>
          );
        }
        return <React.Fragment key={idx}>{ch.text}</React.Fragment>;
      })}
    </p>
  );
};

const SideBySideDiffText: React.FC<{ before: string; after: string }> = ({ before, after }) => {
  const chunks = useMemo(() => computeWordDiff(before, after), [before, after]);
  return (
    <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
      <div className="rounded-xl border border-rose-200/75 bg-rose-50/35 p-3.5">
        <div className="mb-1.5 flex items-center gap-1.5 text-[10.5px] font-bold uppercase tracking-wider text-rose-700">
          <span className="h-1.5 w-1.5 rounded-full bg-rose-500" />
          Sebelum (File Asli)
        </div>
        <p className="font-ppta text-[14px] leading-relaxed text-slate-800 break-words">
          {chunks
            .filter((c) => c.type !== 'add')
            .map((ch, idx) =>
              ch.type === 'remove' ? (
                <span
                  key={idx}
                  className="rounded bg-rose-200/80 px-0.5 text-rose-950 line-through decoration-rose-600/80"
                >
                  {ch.text}
                </span>
              ) : (
                <React.Fragment key={idx}>{ch.text}</React.Fragment>
              ),
            )}
        </p>
      </div>
      <div className="rounded-xl border border-emerald-200/75 bg-emerald-50/35 p-3.5">
        <div className="mb-1.5 flex items-center gap-1.5 text-[10.5px] font-bold uppercase tracking-wider text-teal-700">
          <span className="h-1.5 w-1.5 rounded-full bg-teal-600" />
          Sesudah (Hasil Auto-Fix)
        </div>
        <p className="font-ppta text-[14px] leading-relaxed text-slate-900 break-words">
          {chunks
            .filter((c) => c.type !== 'remove')
            .map((ch, idx) =>
              ch.type === 'add' ? (
                <span
                  key={idx}
                  className="rounded bg-emerald-200/80 px-0.5 font-semibold text-emerald-950"
                >
                  {ch.text}
                </span>
              ) : (
                <React.Fragment key={idx}>{ch.text}</React.Fragment>
              ),
            )}
        </p>
      </div>
    </div>
  );
};

function buildPlainTextDiffReport(result: FormatResult, originalFileName?: string): string {
  const lines: string[] = [];
  const beforeScore = result.beforeReport?.overallScore;
  const afterScore = result.afterReport.overallScore;

  lines.push('====================================================================');
  lines.push('LAPORAN PERUBAHAN NASKAH (PPTA PILOT 2026)');
  lines.push('====================================================================');
  if (originalFileName) lines.push(`File Asli     : ${originalFileName}`);
  lines.push(`File Hasil    : ${result.outputFileName}`);
  if (beforeScore !== undefined) {
    lines.push(`Skor Kepatuhan: ${beforeScore}% -> ${afterScore}% (+${afterScore - beforeScore} poin)`);
  } else {
    lines.push(`Skor Kepatuhan: ${afterScore}%`);
  }
  lines.push('');

  lines.push('--- 1. PERUBAHAN LAYOUT & FORMAT DOKUMEN ---');
  for (const item of result.diff.layoutDiffs) {
    const marker = item.changed ? '[DIUBAH]' : '[TETAP] ';
    lines.push(`${marker} ${item.label}`);
    lines.push(`         Sebelum: ${item.before}`);
    lines.push(`         Sesudah: ${item.after}`);
  }
  lines.push('');

  lines.push(`--- 2. PERUBAHAN TEKS PARAGRAF (${result.diff.textDiffs.length} paragraf diubah) ---`);
  if (result.diff.textDiffs.length === 0) {
    lines.push('Tidak ada perubahan isi teks (hanya penyesuaian layout/margin/font/spasi).');
  } else {
    for (const td of result.diff.textDiffs) {
      lines.push(`[Paragraf #${td.paragraphIndex} | ${td.sectionContext} | ${td.roleLabel}]`);
      if (td.fixDetails.length > 0) {
        lines.push(`Perbaikan: ${td.fixDetails.join('; ')}`);
      }
      lines.push(`- SEBELUM: ${td.before}`);
      lines.push(`+ SESUDAH: ${td.after}`);
      lines.push('');
    }
  }

  lines.push('--- 3. PERBANDINGAN STATUS 18 PARAMETER ---');
  for (const ch of result.diff.checkDiffs) {
    lines.push(`[${ch.beforeStatus.toUpperCase()} -> ${ch.afterStatus.toUpperCase()}] ${ch.title}`);
    if (ch.afterStatus !== 'pass') {
      lines.push(`   Tindak lanjut manual: ${ch.recommendation}`);
    }
  }
  return lines.join('\n');
}

export const DiffReviewPanel: React.FC<DiffReviewPanelProps> = ({
  result,
  originalFileName,
  originalBuffer,
  originalRawText,
  onRestoreOriginal,
}) => {
  const { diff, changes, beforeReport, afterReport } = result;
  const changedLayoutCount = diff.layoutDiffs.filter((l) => l.changed).length;
  const hasVisualPrintCompare = Boolean(originalBuffer || originalRawText);

  const [activeTab, setActiveTab] = useState<ReviewTab>(
    hasVisualPrintCompare ? 'print' : diff.textDiffs.length > 0 ? 'text' : 'layout',
  );
  const effectiveTab: ReviewTab =
    activeTab === 'print' && !hasVisualPrintCompare
      ? diff.textDiffs.length > 0
        ? 'text'
        : 'layout'
      : activeTab;
  const [viewMode, setViewMode] = useState<TextDiffViewMode>('inline');
  const [tagFilter, setTagFilter] = useState<'all' | DiffTag>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [onlyInterestingChecks, setOnlyInterestingChecks] = useState(true);

  const availableTags = useMemo(() => {
    const counts = new Map<DiffTag, number>();
    for (const td of diff.textDiffs) {
      for (const tag of td.tags) {
        counts.set(tag, (counts.get(tag) || 0) + 1);
      }
    }
    return Array.from(counts.entries());
  }, [diff.textDiffs]);

  const filteredTextDiffs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return diff.textDiffs.filter((td: ParagraphTextDiff) => {
      if (tagFilter !== 'all' && !td.tags.includes(tagFilter)) return false;
      if (!q) return true;
      return (
        td.before.toLowerCase().includes(q) ||
        td.after.toLowerCase().includes(q) ||
        td.sectionContext.toLowerCase().includes(q) ||
        td.roleLabel.toLowerCase().includes(q)
      );
    });
  }, [diff.textDiffs, tagFilter, searchQuery]);

  const visibleChecks = useMemo(() => {
    if (!onlyInterestingChecks) return diff.checkDiffs;
    return diff.checkDiffs.filter(
      (c) => c.beforeStatus !== c.afterStatus || c.afterStatus !== 'pass',
    );
  }, [diff.checkDiffs, onlyInterestingChecks]);

  const scoreBefore = beforeReport?.overallScore;
  const scoreAfter = afterReport.overallScore;
  const scoreDelta = scoreBefore !== undefined ? scoreAfter - scoreBefore : null;

  const handleDownloadDiffLog = () => {
    const txt = buildPlainTextDiffReport(result, originalFileName);
    const blob = new Blob([txt], { type: 'text/plain;charset=utf-8' });
    const base = result.outputFileName.replace(/\.docx$/i, '');
    saveAs(blob, `${base}_Review_Perubahan.txt`);
  };

  return (
    <div className="overflow-hidden rounded-2xl border border-slate-200/90 bg-white">
      {/* Compact Summary & Action Header */}
      <div className="border-b border-slate-100 bg-slate-50/60 px-4 py-3.5">
        <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#0F766E] text-white">
              <GitCompareArrows className="h-4 w-4" />
            </div>
            <h3 className="text-[14.5px] font-bold text-slate-900">Hasil Perapihan</h3>
            {scoreBefore !== undefined && (
              <span className="inline-flex items-center gap-1.5 rounded-full bg-teal-50 px-2.5 py-0.5 text-[12px] font-bold text-teal-800 ring-1 ring-teal-200/80">
                <span className="text-slate-400 line-through">{scoreBefore}%</span>
                <ArrowRight className="h-3 w-3 text-teal-600" />
                <span>{scoreAfter}%</span>
                {scoreDelta !== null && scoreDelta > 0 && (
                  <span className="text-emerald-700">(+{scoreDelta})</span>
                )}
              </span>
            )}
            <span className="text-[12px] text-slate-500">
              {diff.textDiffs.length} teks diubah · {changedLayoutCount} format diperbarui
              {changes.tablesFormattedOpen > 0 ? ` · ${changes.tablesFormattedOpen} tabel terbuka` : ''}
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {onRestoreOriginal && (
              <button
                type="button"
                onClick={onRestoreOriginal}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 transition hover:bg-slate-50"
              >
                <RotateCcw className="h-3.5 w-3.5 text-slate-500" />
                Kembali ke Asli
              </button>
            )}
            <button
              type="button"
              onClick={handleDownloadDiffLog}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-medium text-slate-700 transition hover:bg-slate-50"
            >
              <FileText className="h-3.5 w-3.5 text-[#0B2545]" />
              Catatan Perubahan (.txt)
            </button>
            <button
              type="button"
              onClick={() => saveAs(result.blob, result.outputFileName)}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-1.5 text-[12.5px] font-semibold text-white transition hover:bg-[#0B5D56]"
            >
              <Download className="h-3.5 w-3.5" />
              Unduh Word (.docx)
            </button>
          </div>
        </div>

        {/* Honest Post-Download Reminder for In-Place .docx Formatting */}
        {originalBuffer && (
          <div className="mt-2.5 rounded-lg border border-slate-200/80 bg-white/80 px-3 py-1.5 text-[11.5px] leading-relaxed text-slate-600">
            <span className="font-semibold text-slate-700">Catatan akhir di Word:</span> periksa
            ulang penomoran halaman bolak-balik (Romawi ke Arab) serta paritas Lembar Pengesahan.
            Sitasi hidup Zotero/Mendeley dan rumus persamaan matematika dipertahankan utuh.
          </div>
        )}

        {/* Sub-Tabs Navigation */}
        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200/70 pt-3">
          <div className="inline-flex flex-wrap gap-1 rounded-lg bg-slate-200/60 p-1">
            {hasVisualPrintCompare && (
              <button
                type="button"
                onClick={() => setActiveTab('print')}
                className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-[12px] font-semibold transition ${
                  effectiveTab === 'print'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Printer className="h-3.5 w-3.5 text-[#0B2545]" />
                Preview Cetak
              </button>
            )}
            <button
              type="button"
              onClick={() => setActiveTab('text')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-[12px] font-semibold transition ${
                effectiveTab === 'text'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <FileDiff className="h-3.5 w-3.5 text-[#0F766E]" />
              Perubahan Teks
              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10.5px] font-bold tabular-nums text-slate-700">
                {diff.textDiffs.length}
              </span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('layout')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-[12px] font-semibold transition ${
                effectiveTab === 'layout'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <LayoutTemplate className="h-3.5 w-3.5 text-[#0B2545]" />
              Tata Letak
              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10.5px] font-bold tabular-nums text-slate-700">
                {changedLayoutCount}
              </span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('checks')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-[12px] font-semibold transition ${
                effectiveTab === 'checks'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <ListChecks className="h-3.5 w-3.5 text-teal-700" />
              Hasil Pemeriksaan
              <span className="rounded bg-teal-50 px-1.5 py-0.5 text-[10.5px] font-bold tabular-nums text-teal-800">
                +{diff.improvedChecksCount}
              </span>
            </button>
          </div>

          {effectiveTab === 'text' && diff.textDiffs.length > 0 && (
            <div className="inline-flex rounded-lg border border-slate-200 bg-white p-0.5 text-[11.5px] font-semibold">
              <button
                type="button"
                onClick={() => setViewMode('inline')}
                className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1 transition ${
                  viewMode === 'inline'
                    ? 'bg-[#0B2545] text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <FileDiff className="h-3.5 w-3.5" />
                Gabung
              </button>
              <button
                type="button"
                onClick={() => setViewMode('split')}
                className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1 transition ${
                  viewMode === 'split'
                    ? 'bg-[#0B2545] text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Columns2 className="h-3.5 w-3.5" />
                Berdampingan
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Body Content */}
      <div className="p-4">
        {diff.isPdfConvertedDocx && (
          <div className="mb-3.5 flex items-start gap-2 rounded-xl border border-amber-200/80 bg-amber-50/70 px-3.5 py-2.5 text-[12px] text-amber-950">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
            <span>
              File ini terdeteksi hasil konversi dari PDF, sehingga penyesuaian margin dan daftar sudah dilakukan otomatis. Untuk hasil paling rapi, gunakan file Word (.docx) asli sebelum diubah ke PDF.
            </span>
          </div>
        )}

        {/* ================= TAB 0: VISUAL SIDE-BY-SIDE DOCX PRINT PREVIEW ================= */}
        {effectiveTab === 'print' && hasVisualPrintCompare && (
          <DocxVisualCompareView
            beforeBuffer={originalBuffer}
            beforeRawText={originalRawText}
            afterBlob={result.blob}
            beforeLabel={originalFileName || 'dokumen-asli.docx'}
            afterLabel={result.outputFileName}
            beforeMeta={
              beforeReport
                ? `${beforeReport.stats.detectedPaper} · ${beforeReport.stats.detectedFonts[0] || '-'} ${beforeReport.stats.detectedBodySizePt} · ${beforeReport.stats.detectedSpacing}`
                : 'Teks mentah'
            }
            afterMeta={`${afterReport.stats.detectedPaper} · ${afterReport.stats.detectedFonts[0] || 'Times New Roman'} ${afterReport.stats.detectedBodySizePt} · ${afterReport.stats.detectedSpacing}`}
            textDiffs={diff.textDiffs}
          />
        )}

        {/* ================= TAB 1: PARAGRAPH TEXT DIFFS ================= */}
        {effectiveTab === 'text' && (
          <div className="space-y-4">
            {diff.textDiffs.length === 0 ? (
              <div className="rounded-xl border border-slate-200/80 bg-slate-50/60 p-6 text-center">
                <p className="text-[13.5px] font-semibold text-slate-800">
                  Tidak ada perubahan isi teks pada dokumen ini.
                </p>
                <p className="mt-1 text-[12px] text-slate-500">
                  Auto-Fix hanya memperbarui tata letak halaman, margin, font, atau spasi. Cek tab{' '}
                  <button
                    type="button"
                    onClick={() => setActiveTab('layout')}
                    className="font-semibold text-[#0B2545] underline"
                  >
                    Layout &amp; Format
                  </button>{' '}
                  untuk melihat detail perubahannya.
                </p>
              </div>
            ) : (
              <>
                {/* Filter & Legend Bar */}
                <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setTagFilter('all')}
                      className={`rounded-lg px-2.5 py-1 text-[11.5px] font-semibold transition ${
                        tagFilter === 'all'
                          ? 'bg-[#0B2545] text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      Semua ({diff.textDiffs.length})
                    </button>
                    {availableTags.map(([tag, count]) => (
                      <button
                        key={tag}
                        type="button"
                        onClick={() => setTagFilter(tag)}
                        className={`rounded-lg border px-2.5 py-1 text-[11.5px] font-semibold transition ${
                          tagFilter === tag
                            ? 'border-[#0B2545] bg-[#0B2545] text-white'
                            : `${TAG_META[tag].badgeClass} hover:opacity-85`
                        }`}
                      >
                        {TAG_META[tag].label} ({count})
                      </button>
                    ))}
                  </div>

                  {diff.textDiffs.length > 3 && (
                    <div className="relative w-full sm:w-60">
                      <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                      <input
                        type="text"
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        placeholder="Cari kata yang diubah..."
                        className="w-full rounded-lg border border-slate-200 bg-slate-50/70 py-1.5 pl-8 pr-3 text-[12px] text-slate-800 focus:border-[#0B2545] focus:bg-white focus:outline-none"
                      />
                    </div>
                  )}
                </div>

                {/* Color Legend */}
                <div className="flex flex-wrap items-center gap-4 text-[11.5px] text-slate-500">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="rounded bg-rose-100 px-1.5 py-0.5 text-rose-900 line-through">
                      teks asli
                    </span>
                    dihapus / diganti
                  </span>
                  <span className="inline-flex items-center gap-1.5">
                    <span className="rounded bg-emerald-100 px-1.5 py-0.5 font-semibold text-emerald-950 ring-1 ring-emerald-300/60">
                      teks hasil fix
                    </span>
                    ditambahkan sesuai PPTA 2026
                  </span>
                </div>

                {/* Diff Cards */}
                <div className="max-h-[560px] space-y-3 overflow-y-auto pr-1">
                  {filteredTextDiffs.length === 0 ? (
                    <div className="rounded-xl border border-slate-200 bg-slate-50 p-5 text-center text-[12.5px] text-slate-500">
                      Tidak ada perubahan yang cocok dengan filter pencarian.
                    </div>
                  ) : (
                    filteredTextDiffs.map((td) => (
                      <div
                        key={td.id}
                        className="rounded-xl border border-slate-200/85 bg-white p-4 shadow-[0_1px_2px_rgba(15,23,42,0.02)]"
                      >
                        <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2">
                          <div className="flex flex-wrap items-center gap-1.5 text-[11.5px]">
                            <span className="rounded-md bg-slate-100 px-2 py-0.5 font-mono font-bold text-slate-700">
                              Paragraf #{td.paragraphIndex}
                            </span>
                            <span className="font-semibold text-slate-800">
                              {td.sectionContext}
                            </span>
                            <span className="text-slate-300">•</span>
                            <span className="text-slate-500">{td.roleLabel}</span>
                          </div>
                          <div className="flex flex-wrap gap-1">
                            {td.tags.map((tag) => (
                              <span
                                key={tag}
                                className={`rounded-md border px-2 py-0.5 text-[10.5px] font-semibold ${TAG_META[tag].badgeClass}`}
                              >
                                {TAG_META[tag].label}
                              </span>
                            ))}
                          </div>
                        </div>

                        {viewMode === 'inline' ? (
                          <InlineDiffText before={td.before} after={td.after} />
                        ) : (
                          <SideBySideDiffText before={td.before} after={td.after} />
                        )}

                        {td.fixDetails.length > 0 && (
                          <div className="mt-2.5 flex flex-wrap items-center gap-x-3 gap-y-1 border-t border-slate-100 pt-2 text-[11px] text-slate-500">
                            {td.fixDetails.map((det, idx) => (
                              <span key={idx} className="inline-flex items-center gap-1">
                                <CheckCircle2 className="h-3 w-3 text-teal-600" />
                                {det}
                              </span>
                            ))}
                          </div>
                        )}
                      </div>
                    ))
                  )}
                </div>
              </>
            )}
          </div>
        )}

        {/* ================= TAB 2: LAYOUT & FORMAT DIFFS ================= */}
        {effectiveTab === 'layout' && (
          <div className="overflow-x-auto rounded-xl border border-slate-200/80">
            <table className="w-full text-left text-[12.5px]">
              <thead className="bg-slate-50 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                <tr>
                  <th className="px-4 py-3">Properti Dokumen</th>
                  <th className="px-4 py-3">Sebelum (File Asli)</th>
                  <th className="px-4 py-3">Sesudah (Hasil Auto-Fix)</th>
                  <th className="px-4 py-3 text-right">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {diff.layoutDiffs.map((item) => (
                  <tr
                    key={item.id}
                    className={item.changed ? 'bg-teal-50/20' : 'bg-white'}
                  >
                    <td className="px-4 py-3 font-semibold text-slate-900">{item.label}</td>
                    <td className="px-4 py-3 text-slate-600">
                      <span
                        className={
                          item.changed
                            ? 'rounded bg-rose-50 px-1.5 py-0.5 text-rose-800 line-through decoration-rose-400'
                            : ''
                        }
                      >
                        {item.before}
                      </span>
                    </td>
                    <td className="px-4 py-3 font-medium text-slate-900">
                      <span
                        className={
                          item.changed
                            ? 'rounded bg-emerald-50 px-1.5 py-0.5 font-semibold text-emerald-900 ring-1 ring-emerald-200/70'
                            : ''
                        }
                      >
                        {item.after}
                      </span>
                    </td>
                    <td className="px-4 py-3 text-right">
                      {item.changed ? (
                        <span className="inline-flex items-center gap-1 rounded-md bg-teal-50 px-2 py-0.5 text-[11px] font-semibold text-teal-800 ring-1 ring-teal-200/80">
                          Diperbarui
                        </span>
                      ) : (
                        <span className="inline-flex items-center rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-500">
                          Sudah Sesuai
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        {/* ================= TAB 3: 18-PARAMETER STATUS TRANSITIONS ================= */}
        {effectiveTab === 'checks' && (
          <div className="space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-[12px] text-slate-500">
                <strong className="text-teal-800">{diff.improvedChecksCount} parameter</strong> naik
                status otomatis •{' '}
                <strong className="text-amber-700">{diff.remainingManualCount} parameter</strong>{' '}
                masih perlu dilengkapi/dicek manual di Word.
              </p>
              <label className="inline-flex cursor-pointer items-center gap-2 text-[12px] font-medium text-slate-600">
                <input
                  type="checkbox"
                  checked={onlyInterestingChecks}
                  onChange={(e) => setOnlyInterestingChecks(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 text-[#0B2545]"
                />
                Sembunyikan yang sudah lulus sejak awal
              </label>
            </div>

            <div className="divide-y divide-slate-100 rounded-xl border border-slate-200/80">
              {visibleChecks.map((ch) => {
                const changed = ch.beforeStatus !== ch.afterStatus;
                return (
                  <div
                    key={ch.id}
                    className={`flex flex-col gap-2.5 p-3.5 sm:flex-row sm:items-start sm:justify-between ${
                      changed ? 'bg-teal-50/25' : 'bg-white'
                    }`}
                  >
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-center gap-2">
                        <span className="text-[13px] font-semibold text-slate-900">{ch.title}</span>
                        <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10.5px] font-medium text-slate-500">
                          {ch.category}
                        </span>
                        {ch.afterStatus !== 'pass' && !ch.autoFixable && (
                          <span className="rounded bg-amber-50 px-1.5 py-0.5 text-[10.5px] font-semibold text-amber-800 ring-1 ring-amber-200/70">
                            Perlu Edit Manual
                          </span>
                        )}
                      </div>
                      {changed ? (
                        <div className="mt-1.5 flex flex-wrap items-center gap-2 text-[11.5px] text-slate-600">
                          <span className="rounded bg-rose-50 px-1.5 py-0.5 text-rose-800 line-through">
                            {ch.beforeActual}
                          </span>
                          <ArrowRight className="h-3 w-3 shrink-0 text-teal-600" />
                          <span className="rounded bg-emerald-50 px-1.5 py-0.5 font-medium text-emerald-900">
                            {ch.afterActual}
                          </span>
                        </div>
                      ) : (
                        <p className="mt-1 text-[11.5px] text-slate-500">
                          Terdeteksi: {ch.afterActual}
                        </p>
                      )}
                      {ch.afterStatus !== 'pass' && (
                        <p className="mt-1 text-[11.5px] text-slate-600">
                          <span className="font-semibold text-slate-800">Tindak lanjut:</span>{' '}
                          {ch.recommendation}
                        </p>
                      )}
                    </div>

                    <div className="flex shrink-0 items-center gap-1.5">
                      {statusBadge(ch.beforeStatus)}
                      <ArrowRight className="h-3.5 w-3.5 text-slate-400" />
                      {statusBadge(ch.afterStatus)}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
