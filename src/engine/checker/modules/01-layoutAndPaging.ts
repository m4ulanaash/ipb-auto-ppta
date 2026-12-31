import { PPTA_SPECS } from '../../pptaRules';
import { getBlocksByKind } from '../sectionSegmenter';
import type { CheckItem, IssueLocation, ParsedDocxContext } from '../types';

export interface LayoutCheckOutput {
  checks: CheckItem[];
  detectedPaper: string;
  detectedMargins: string;
}

export function runLayoutAndPagingChecks(ctx: ParsedDocxContext): LayoutCheckOutput {
  const checks: CheckItem[] = [];
  const marginSpec = PPTA_SPECS.margins[ctx.options.marginMode];

  // 1. PAPER SIZE (A4 21.0 x 29.7 cm)
  let paperPassCount = 0;
  let paperChecked = 0;
  let lastPaperText = 'Tidak terbaca';
  const paperFindings: IssueLocation[] = [];

  for (const sec of ctx.sections) {
    if (sec.widthCm !== null && sec.heightCm !== null) {
      paperChecked++;
      lastPaperText = `${sec.widthCm} × ${sec.heightCm} cm`;
      const isPortraitA4 =
        Math.abs(sec.widthCm - PPTA_SPECS.paper.widthCm) <= PPTA_SPECS.paper.toleranceCm &&
        Math.abs(sec.heightCm - PPTA_SPECS.paper.heightCm) <= PPTA_SPECS.paper.toleranceCm;
      const isLandscapeA4 =
        Math.abs(sec.widthCm - PPTA_SPECS.paper.heightCm) <= PPTA_SPECS.paper.toleranceCm &&
        Math.abs(sec.heightCm - PPTA_SPECS.paper.widthCm) <= PPTA_SPECS.paper.toleranceCm;
      if (isPortraitA4 || isLandscapeA4) {
        paperPassCount++;
      } else if (paperFindings.length < 10) {
        paperFindings.push({
          checkId: 'paper-size',
          sectionIndex: sec.index,
          label: `Bagian ${sec.index + 1} memakai ukuran ${sec.widthCm} × ${sec.heightCm} cm (seharusnya A4)`,
          textSnippet: '',
        });
      }
    }
  }

  checks.push({
    id: 'paper-size',
    category: 'Halaman & Margin',
    title: 'Ukuran Kertas A4',
    status: paperChecked > 0 && paperPassCount === paperChecked ? 'pass' : 'fail',
    weight: 8,
    expected: 'Kertas A4 (21,0 × 29,7 cm) di seluruh halaman.',
    actual: paperChecked > 0 ? lastPaperText : 'Ukuran kertas tidak terdeteksi',
    recommendation: 'Ubah ukuran kertas seluruh dokumen menjadi A4 (21,0 × 29,7 cm).',
    autoFixable: true,
    findings: paperFindings.length > 0 ? paperFindings : undefined,
  });

  // 2. MARGINS & MIRROR MARGINS
  let marginPassCount = 0;
  let marginChecked = 0;
  let lastMarginText = 'Tidak terbaca';
  const marginIssues: string[] = [];
  const marginFindings: IssueLocation[] = [];

  for (const sec of ctx.sections) {
    if (
      sec.topCm !== null &&
      sec.bottomCm !== null &&
      sec.effectiveLeftCm !== null &&
      sec.rightCm !== null
    ) {
      marginChecked++;
      lastMarginText = `Dalam ${sec.effectiveLeftCm} cm · Luar ${sec.rightCm} cm · Atas ${sec.topCm} cm · Bawah ${sec.bottomCm} cm`;

      const tol = 0.2;
      const ok =
        Math.abs(sec.topCm - marginSpec.topCm) <= tol &&
        Math.abs(sec.bottomCm - marginSpec.bottomCm) <= tol &&
        Math.abs(sec.effectiveLeftCm - marginSpec.leftCm) <= tol &&
        Math.abs(sec.rightCm - marginSpec.rightCm) <= tol;
      if (ok) {
        marginPassCount++;
      } else {
        marginIssues.push(
          `Bagian ${sec.index + 1}: Dalam ${sec.effectiveLeftCm} cm, Luar ${sec.rightCm} cm, Atas ${sec.topCm} cm, Bawah ${sec.bottomCm} cm`,
        );
        if (marginFindings.length < 15) {
          marginFindings.push({
            checkId: 'margins',
            sectionIndex: sec.index,
            label: `Margin bagian ${sec.index + 1}: ${sec.effectiveLeftCm}-${sec.rightCm}-${sec.topCm}-${sec.bottomCm} cm`,
            textSnippet: '',
          });
        }
      }
    }
  }

  const mirrorOk = !marginSpec.mirror || ctx.mirrorMarginsEnabled;
  checks.push({
    id: 'margins',
    category: 'Halaman & Margin',
    title: marginSpec.mirror ? 'Margin Bolak-Balik (4-3-3-3 cm)' : `Margin Halaman (${marginSpec.leftCm}-${marginSpec.rightCm}-${marginSpec.topCm}-${marginSpec.bottomCm} cm)`,
    status:
      marginChecked > 0 && marginPassCount === marginChecked && mirrorOk
        ? 'pass'
        : marginPassCount > 0 && mirrorOk
          ? 'warning'
          : 'fail',
    weight: 10,
    expected: `Dalam ${marginSpec.leftCm} cm, Luar ${marginSpec.rightCm} cm, Atas ${marginSpec.topCm} cm, Bawah ${marginSpec.bottomCm} cm${marginSpec.mirror ? ' dengan mode cetak bolak-balik (Mirror Margins)' : ''}.`,
    actual: `${lastMarginText}${ctx.mirrorMarginsEnabled ? ' · Bolak-balik aktif' : ' · Bolak-balik mati'}`,
    recommendation:
      marginSpec.mirror && !ctx.mirrorMarginsEnabled
        ? 'Aktifkan Mirror Margins di Page Setup dan atur pias Dalam 4 cm, Luar/Atas/Bawah 3 cm.'
        : 'Sesuaikan pias halaman menjadi Dalam 4 cm serta Luar, Atas, dan Bawah 3 cm.',
    autoFixable: true,
    samples: [
      ...marginIssues.slice(0, 4),
      ...(marginSpec.mirror && !ctx.mirrorMarginsEnabled
        ? ['Mode cetak bolak-balik (Mirror Margins) belum aktif']
        : []),
    ],
    findings: marginFindings.length > 0 ? marginFindings : undefined,
  });

  // 3. PAGE NUMBERING
  const pageNumIssues: string[] = [];
  const pageNumFindings: IssueLocation[] = [];
  const hasRomanSec = ctx.sections.some((s) => s.pgNumFmt === 'lowerRoman');
  const hasArabicSec = ctx.sections.some(
    (s) => s.pgNumFmt === 'decimal' || (!s.pgNumFmt && s.hasAnyPageNum),
  );
  const footerOnlySections = ctx.sections.filter(
    (s) => s.hasPageNumInFooter && !s.hasPageNumInHeader,
  );

  // Check if cover section actually prints a visible page number on page 1
  const coverBlocks = getBlocksByKind(ctx, 'cover');
  if (coverBlocks.length > 0) {
    const coverSec = ctx.sections[coverBlocks[0].sectionIndex];
    if (coverSec && coverSec.hasAnyPageNum) {
      const firstHasPage =
        coverSec.headers.some((h) => h.type === 'first' && h.hasPageField) ||
        coverSec.footers.some((f) => f.type === 'first' && f.hasPageField);
      const defaultHasPage =
        coverSec.headers.some((h) => h.type === 'default' && h.hasPageField) ||
        coverSec.footers.some((f) => f.type === 'default' && f.hasPageField);
      // When Different First Page (titlePg) is enabled, page 1 uses 'first' header/footer; otherwise page 1 uses 'default' (unused 'first' headers are ignored by Word!)
      const coverVisiblyNumbered = coverSec.titlePg ? firstHasPage : defaultHasPage;
      if (coverVisiblyNumbered) {
        pageNumIssues.push(
          'Halaman Sampul menampilkan nomor halaman (Sampul harus tanpa nomor)',
        );
        pageNumFindings.push({
          checkId: 'page-numbering',
          sectionIndex: coverSec.index,
          label: 'Sembunyikan nomor halaman pada Sampul (aktifkan Different First Page)',
          textSnippet: coverBlocks[0].headingText.slice(0, 80),
        });
      }
    }
  }

  const frontNumberedBlocks = getBlocksByKind(
    ctx,
    'highlights',
    'abstract_id',
    'abstract_en',
    'summary',
    'preface',
    'toc',
  );
  if (frontNumberedBlocks.length > 0 && ctx.sections.length >= 2 && !hasRomanSec) {
    pageNumIssues.push(
      'Penomoran Romawi kecil (i, ii, iii) pada Bagian Awal belum aktif',
    );
  }

  const chapters = getBlocksByKind(ctx, 'chapter');
  if (chapters.length > 0) {
    const firstChSec = ctx.sections[chapters[0].sectionIndex];
    if (firstChSec && firstChSec.pgNumFmt === 'lowerRoman') {
      pageNumIssues.push(
        'Bab I masih memakai angka Romawi (seharusnya angka Arab mulai 1)',
      );
      pageNumFindings.push({
        checkId: 'page-numbering',
        sectionIndex: firstChSec.index,
        paragraphIndex: chapters[0].startParagraphIdx,
        label: 'Ubah nomor halaman Bab I menjadi angka Arab (1, 2, 3)',
        textSnippet: chapters[0].headingText.slice(0, 80),
      });
    }
  }

  if (footerOnlySections.length > 0) {
    pageNumIssues.push(
      'Nomor halaman berada di bawah (seharusnya di pojok luar atas, 2 cm dari tepi atas)',
    );
  }

  const pageNumStatus = !ctx.hasAnyPageField
    ? 'fail'
    : pageNumIssues.length === 0 && ctx.sections.length >= 2
      ? 'pass'
      : pageNumIssues.length <= 1
        ? 'warning'
        : 'fail';

  checks.push({
    id: 'page-numbering',
    category: 'Halaman & Margin',
    title: 'Penomoran Halaman',
    status: pageNumStatus,
    weight: 6,
    expected:
      'Sampul tanpa nomor; Bagian Awal memakai Romawi kecil (i, ii); Bab I s.d. akhir memakai angka Arab (1, 2) di kanan/luar atas.',
    actual: ctx.hasAnyPageField
      ? `${hasRomanSec ? 'Romawi aktif' : 'Tanpa Romawi'} · ${hasArabicSec ? 'Arab aktif' : 'Tanpa Arab'}${footerOnlySections.length > 0 ? ' · Posisi di bawah' : ' · Posisi di atas'}`
      : 'Nomor halaman otomatis belum ditemukan',
    recommendation:
      pageNumIssues[0] ||
      'Pisahkan Bagian Awal (Romawi) dan Bagian Isi (Arab) dengan Section Break di posisi header atas.',
    autoFixable: false,
    samples: pageNumIssues.length > 0 ? pageNumIssues : undefined,
    findings: pageNumFindings.length > 0 ? pageNumFindings : undefined,
  });

  // 4. PAGE BREAKS, EMPTY ENTERS & FACING PAGES
  const breakIssues: string[] = [];
  const breakFindings: IssueLocation[] = [];
  let missingPageBreakCount = 0;

  const mustStartNewPageKinds = new Set([
    'statement',
    'examiners',
    'approval',
    'highlights',
    'graphical_abstract',
    'abstract_id',
    'abstract_en',
    'summary',
    'preface',
    'toc',
    'list_tables',
    'list_figures',
    'list_appendices',
    'chapter',
    'bibliography',
    'appendices',
    'biography',
  ]);
  for (let i = 1; i < ctx.blocks.length; i++) {
    const b = ctx.blocks[i];
    const prev = ctx.blocks[i - 1];
    if (!mustStartNewPageKinds.has(b.kind)) continue;
    // Official PPTA 2026 paired blocks allowed on the same page
    if (b.kind === 'highlights' && prev.kind === 'highlights') continue;
    if (b.kind === 'graphical_abstract' && prev.kind === 'graphical_abstract') continue;
    if (
      (b.kind === 'abstract_en' && prev.kind === 'abstract_id') ||
      (b.kind === 'abstract_id' && prev.kind === 'abstract_en')
    ) {
      continue;
    }
    if (
      (b.kind === 'list_figures' || b.kind === 'list_appendices') &&
      (prev.kind === 'list_tables' || prev.kind === 'list_figures')
    ) {
      continue;
    }
    if (!b.startsOnNewPage) {
      missingPageBreakCount++;
      breakIssues.push(
        `"${b.label}" belum diawali Page Break / Section Break`,
      );
      if (breakFindings.length < 15) {
        breakFindings.push({
          checkId: 'breaks-and-facing-pages',
          paragraphIndex: b.startParagraphIdx,
          sectionIndex: b.sectionIndex,
          label: `Tambahkan Page Break sebelum "${b.label}"`,
          textSnippet: b.headingText.slice(0, 90),
        });
      }
    }
  }

  // Consecutive empty Enter lines (>= 4 outside cover/approval, >= 6 inside cover/approval)
  let emptyRunLen = 0;
  let fakeEnterBreakCount = 0;
  for (let i = 0; i < ctx.paragraphs.length; i++) {
    const p = ctx.paragraphs[i];
    const blk = ctx.paragraphBlockMap.get(i);
    // Skip empty-Enter check on cover, front-matter signature/frame pages, and appendices
    // (official IPB 2026 .dotx templates legitimately use blank Enter lines for vertical layout there)
    if (
      blk &&
      (blk.kind === 'cover' ||
        blk.kind === 'statement' ||
        blk.kind === 'examiners' ||
        blk.kind === 'approval' ||
        blk.kind === 'graphical_abstract' ||
        blk.kind === 'appendices')
    ) {
      emptyRunLen = 0;
      continue;
    }
    const threshold = 4;
    if (!p.inTable && p.isEmpty && !p.hasInlinePageBreak && !p.hasSectionBreakAfter) {
      emptyRunLen++;
    } else {
      if (emptyRunLen >= threshold) {
        fakeEnterBreakCount++;
        const nextText = p.trimmed.slice(0, 65) || '(bagian berikutnya)';
        breakIssues.push(
          `${emptyRunLen} baris kosong beruntun sebelum "${nextText}"`,
        );
        if (breakFindings.length < 15) {
          breakFindings.push({
            checkId: 'breaks-and-facing-pages',
            paragraphIndex: i,
            sectionIndex: p.sectionIndex,
            label: `Hapus ${emptyRunLen} Enter kosong beruntun, ganti dengan Page Break`,
            textSnippet: nextText,
          });
        }
      }
      emptyRunLen = 0;
    }
  }

  // Facing-page rule: Tim Penguji = evenPage, Lembar Pengesahan = oddPage
  const examBlocks = getBlocksByKind(ctx, 'examiners');
  const apprBlocks = getBlocksByKind(ctx, 'approval');
  if (examBlocks.length > 0 && apprBlocks.length > 0) {
    const examSec = ctx.sections[examBlocks[0].sectionIndex];
    const apprSec = ctx.sections[apprBlocks[0].sectionIndex];
    if (examSec && examSec.sectionType !== 'evenPage') {
      breakIssues.push('Tim Penguji belum diatur pada halaman genap (Even Page)');
    }
    if (apprSec && apprSec.sectionType !== 'oddPage') {
      breakIssues.push('Lembar Pengesahan belum diatur pada halaman gasal (Odd Page)');
    }
  }

  checks.push({
    id: 'breaks-and-facing-pages',
    category: 'Halaman & Margin',
    title: 'Pemisahan Halaman Antarbagian',
    status:
      breakIssues.length === 0
        ? 'pass'
        : breakIssues.some((s) => s.includes('belum diawali Page Break'))
          ? 'fail'
          : 'warning',
    weight: 5,
    expected:
      'Setiap bab dan bagian utama dimulai di halaman baru memakai Page/Section Break, tanpa tumpukan Enter kosong.',
    actual:
      breakIssues.length === 0
        ? 'Pemisahan antarhalaman sudah rapi'
        : `${breakIssues.length} temuan pemisahan halaman${fakeEnterBreakCount > 0 ? ` (${fakeEnterBreakCount} tumpukan Enter kosong)` : ''}`,
    recommendation:
      'Gunakan Page Break atau Section Break untuk pindah halaman dan hapus baris Enter kosong berlebih.',
    autoFixable: missingPageBreakCount > 0,
    samples: breakIssues.slice(0, 5),
    findings: breakFindings.length > 0 ? breakFindings : undefined,
  });

  return { checks, detectedPaper: lastPaperText, detectedMargins: lastMarginText };
}
