import { PPTA_SPECS } from '../../pptaRules';
import type { CheckItem, IssueLocation, ParsedDocxContext, ParsedParagraph } from '../types';

export interface TypographyCheckOutput {
  checks: CheckItem[];
  detectedFonts: string[];
  detectedBodySizePt: string;
  detectedSpacing: string;
  bodyParagraphCount: number;
}

const ALLOWED_FONT_RE = /(times\s+new\s+roman|courier\s+new|cambria\s+math|symbol)/i;
const SUBHEADING_NUM_RE = /^(\d+\.\d+(?:\.\d+){0,2})([\.\:]?)\s+\S.{1,105}$/;

function isNearBlackCharcoal(hex: string): boolean {
  const upper = hex.toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(upper)) return false;
  const r = parseInt(upper.slice(0, 2), 16);
  const g = parseInt(upper.slice(2, 4), 16);
  const b = parseInt(upper.slice(4, 6), 16);
  const maxC = Math.max(r, g, b);
  const minC = Math.min(r, g, b);
  return maxC <= 0x35 && maxC - minC <= 0x0c;
}

function isNonBlackColor(hex: string): boolean {
  if (!hex || hex === 'auto') return false;
  const upper = hex.toUpperCase();
  if (upper === '000000' || upper === '000001' || upper === '0D0D0D' || upper === '111111') {
    return false;
  }
  return /^[0-9A-F]{6}$/.test(upper);
}

function getSubheadingLevel(p: ParsedParagraph): 2 | 3 | 4 | null {
  if (/^\d+\.\d+\.\d+\.\d+/.test(p.trimmed)) return 4;
  const subM = p.trimmed.match(SUBHEADING_NUM_RE);
  if (subM) {
    const parts = subM[1].split('.').length;
    if (parts === 2) return 2;
    if (parts === 3) return 3;
    return 4;
  }
  const st = p.styleId.toLowerCase().replace(/\s+/g, '');
  if (st === 'judul2' || st.includes('heading2') || st === '2') return 2;
  if (st === 'judul3' || st.includes('heading3') || st === '3') return 3;
  return null;
}

function isBodyCandidate(p: ParsedParagraph, ctx: ParsedDocxContext): boolean {
  if (p.inTable || p.isEmpty || p.isList || p.isTableFootnote) return false;
  const blk = ctx.paragraphBlockMap.get(p.index);
  if (!blk) return false;
  if (
    blk.kind !== 'chapter' &&
    blk.kind !== 'preface' &&
    blk.kind !== 'biography' &&
    blk.kind !== 'summary'
  ) {
    return false;
  }
  if (p.index === blk.startParagraphIdx) return false;
  if (getSubheadingLevel(p) !== null) return false;
  if (/^(?:Tabel|Table|Gambar|Figure|Lampiran|Appendix)\s+\d+/i.test(p.trimmed)) return false;
  const st = p.styleId.toLowerCase().replace(/\s+/g, '');
  if (st.includes('heading') || st.includes('caption') || /^judul[1-6]$/.test(st)) {
    return false;
  }
  return p.trimmed.length >= 60;
}

export function runTypographyAndHeadingsChecks(
  ctx: ParsedDocxContext,
): TypographyCheckOutput {
  const checks: CheckItem[] = [];
  const spacingSpec = PPTA_SPECS.spacing[ctx.options.spacingMode];

  const fontCounts = new Map<string, number>();
  const bodySizeCounts = new Map<number, number>();
  const lineSpacingValues: number[] = [];

  const fontFindings: IssueLocation[] = [];
  const sizeFindings: IssueLocation[] = [];
  const colorFindings: IssueLocation[] = [];
  const colorSamples = new Set<string>();
  const spacingFindings: IssueLocation[] = [];
  const indentJustifyFindings: IssueLocation[] = [];

  let bodyParagraphCount = 0;
  let justifiedBodyCount = 0;
  let indentedBodyCount = 0;
  let totalCheckedColorRuns = 0;
  let nonBlackColorRuns = 0;
  let vividNonBlackRuns = 0;

  for (const p of ctx.paragraphs) {
    if (p.isEmpty) continue;
    const blk = ctx.paragraphBlockMap.get(p.index);
    const inToc =
      blk?.kind === 'toc' ||
      blk?.kind === 'list_tables' ||
      blk?.kind === 'list_figures' ||
      blk?.kind === 'list_appendices';

    let paraForeignFont: string | null = null;
    let paraWrongBodySize: number | null = null;
    let paraBadColor: string | null = null;
    const bodyCand = isBodyCandidate(p, ctx);

    for (const r of p.runs) {
      const rt = r.text.trim();
      if (!rt) continue;

      fontCounts.set(r.font, (fontCounts.get(r.font) || 0) + 1);
      if (!paraForeignFont && !ALLOWED_FONT_RE.test(r.font)) {
        paraForeignFont = r.font;
      }

      if (bodyCand && r.sizePt > 10.5) {
        bodySizeCounts.set(r.sizePt, (bodySizeCounts.get(r.sizePt) || 0) + 1);
        if (paraWrongBodySize === null && Math.abs(r.sizePt - 12) > 0.5) {
          paraWrongBodySize = r.sizePt;
        }
      }

      if (!p.inTable && !inToc && !/^https?:\/\/|^doi:/i.test(rt)) {
        totalCheckedColorRuns++;
        if (isNonBlackColor(r.colorHex)) {
          nonBlackColorRuns++;
          if (!isNearBlackCharcoal(r.colorHex)) {
            vividNonBlackRuns++;
          }
          if (!paraBadColor) paraBadColor = `#${r.colorHex}`;
        }
      }
    }

    if (paraForeignFont && !p.inTable && p.trimmed.length >= 8 && fontFindings.length < 25) {
      fontFindings.push({
        checkId: 'font-family',
        paragraphIndex: p.index,
        sectionIndex: p.sectionIndex,
        label: `Memakai huruf ${paraForeignFont}, ubah ke Times New Roman`,
        textSnippet: p.trimmed.slice(0, 90),
      });
    }

    if (paraWrongBodySize !== null && sizeFindings.length < 25) {
      sizeFindings.push({
        checkId: 'body-font-size',
        paragraphIndex: p.index,
        sectionIndex: p.sectionIndex,
        label: `Ukuran ${paraWrongBodySize} pt, ubah ke 12 pt`,
        textSnippet: p.trimmed.slice(0, 90),
      });
    }

    if (paraBadColor && p.trimmed.length >= 4) {
      colorSamples.add(`Teks berwarna ${paraBadColor}: "${p.trimmed.slice(0, 48)}"`);
      if (colorFindings.length < 25) {
        colorFindings.push({
          checkId: 'text-color-black',
          paragraphIndex: p.index,
          sectionIndex: p.sectionIndex,
          label: `Warna teks ${paraBadColor}, ubah menjadi hitam`,
          textSnippet: p.trimmed.slice(0, 90),
        });
      }
    }

    if (bodyCand) {
      bodyParagraphCount++;
      if (p.jc === 'both') {
        justifiedBodyCount++;
      } else if (indentJustifyFindings.length < 25) {
        indentJustifyFindings.push({
          checkId: 'paragraph-indent-justify',
          paragraphIndex: p.index,
          sectionIndex: p.sectionIndex,
          label: 'Paragraf belum rata kiri-kanan (Justify)',
          textSnippet: p.trimmed.slice(0, 90),
        });
      }

      if (p.firstLineTwips >= 400 && p.firstLineTwips <= 750) {
        indentedBodyCount++;
      } else if (p.jc === 'both' && indentJustifyFindings.length < 25) {
        indentJustifyFindings.push({
          checkId: 'paragraph-indent-justify',
          paragraphIndex: p.index,
          sectionIndex: p.sectionIndex,
          label: `Indentasi awal ${(p.firstLineTwips / 567).toFixed(2)} cm (seharusnya 1 cm)`,
          textSnippet: p.trimmed.slice(0, 90),
        });
      }

      lineSpacingValues.push(p.lineVal);
      if (Math.abs(p.lineVal - spacingSpec.lineValue) > 25 && spacingFindings.length < 25) {
        spacingFindings.push({
          checkId: 'line-spacing',
          paragraphIndex: p.index,
          sectionIndex: p.sectionIndex,
          label: `Spasi ${(p.lineVal / 240).toFixed(2)} (seharusnya ${spacingSpec.multiplier})`,
          textSnippet: p.trimmed.slice(0, 90),
        });
      }
    }
  }

  // 1. FONT FAMILY
  const totalRuns = Array.from(fontCounts.values()).reduce((a, b) => a + b, 0);
  const validFontRuns = Array.from(fontCounts.entries())
    .filter(([name]) => ALLOWED_FONT_RE.test(name))
    .reduce((acc, [, count]) => acc + count, 0);
  const tnrRatio = totalRuns > 0 ? validFontRuns / totalRuns : 0;
  const detectedFonts = Array.from(fontCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([name]) => name);
  const foreignFonts = detectedFonts.filter((f) => !ALLOWED_FONT_RE.test(f));

  checks.push({
    id: 'font-family',
    category: 'Tipografi & Spasi',
    title: 'Jenis Huruf Times New Roman',
    status: tnrRatio >= 0.96 ? 'pass' : tnrRatio >= 0.75 ? 'warning' : 'fail',
    weight: 9,
    expected: 'Seluruh naskah memakai Times New Roman (Courier New khusus untuk kode program).',
    actual:
      totalRuns > 0
        ? `${Math.round(tnrRatio * 100)}% Times New Roman${foreignFonts.length > 0 ? ` · Ditemukan ${foreignFonts.slice(0, 2).join(', ')}` : ''}`
        : 'Teks belum terbaca',
    recommendation:
      foreignFonts.length > 0
        ? `Ubah seluruh huruf ${foreignFonts.slice(0, 3).join(', ')} menjadi Times New Roman.`
        : 'Jenis huruf sudah konsisten.',
    autoFixable: true,
    samples: foreignFonts.length > 0 ? [`Huruf lain ditemukan: ${foreignFonts.join(', ')}`] : undefined,
    findings: fontFindings.length > 0 ? fontFindings : undefined,
  });

  // 2. BODY FONT SIZE
  const totalBodyRuns = Array.from(bodySizeCounts.values()).reduce((a, b) => a + b, 0);
  const body12Runs = bodySizeCounts.get(12) || 0;
  const body12Ratio = totalBodyRuns > 0 ? body12Runs / totalBodyRuns : 0;
  const dominantBodySize =
    Array.from(bodySizeCounts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] ||
    ctx.defaultSizePt;

  checks.push({
    id: 'body-font-size',
    category: 'Tipografi & Spasi',
    title: 'Ukuran Huruf Badan Teks (12 pt)',
    status:
      totalBodyRuns === 0
        ? 'warning'
        : body12Ratio >= 0.9
          ? 'pass'
          : body12Ratio >= 0.7
            ? 'warning'
            : 'fail',
    weight: 7,
    expected: 'Seluruh paragraf isi memakai ukuran 12 pt.',
    actual:
      totalBodyRuns > 0
        ? `${Math.round(body12Ratio * 100)}% berukuran 12 pt (terbanyak ${dominantBodySize} pt)`
        : `Paragraf isi belum cukup panjang (default ${dominantBodySize} pt)`,
    recommendation: 'Ubah ukuran huruf seluruh paragraf isi menjadi 12 pt.',
    autoFixable: true,
    findings: sizeFindings.length > 0 ? sizeFindings : undefined,
  });

  // 3. TEXT COLOR BLACK
  const blackRatio =
    totalCheckedColorRuns > 0
      ? (totalCheckedColorRuns - nonBlackColorRuns) / totalCheckedColorRuns
      : 1;
  checks.push({
    id: 'text-color-black',
    category: 'Tipografi & Spasi',
    title: 'Warna Teks Hitam',
    status:
      nonBlackColorRuns === 0
        ? 'pass'
        : vividNonBlackRuns === 0 || blackRatio >= 0.95
          ? 'warning'
          : 'fail',
    weight: 5,
    expected: 'Seluruh judul dan teks isi berwarna hitam pekat (#000000).',
    actual:
      nonBlackColorRuns === 0
        ? 'Seluruh teks sudah berwarna hitam'
        : `${nonBlackColorRuns} bagian teks masih berwarna selain hitam`,
    recommendation:
      'Ubah warna teks dan judul yang masih biru atau abu-abu menjadi hitam pekat.',
    autoFixable: true,
    samples: Array.from(colorSamples).slice(0, 5),
    findings: colorFindings.length > 0 ? colorFindings : undefined,
  });

  // 4. LINE SPACING
  const avgLineVal =
    lineSpacingValues.length > 0
      ? Math.round(lineSpacingValues.reduce((a, b) => a + b, 0) / lineSpacingValues.length)
      : ctx.defaultLineVal;
  const avgMultiplier = Number((avgLineVal / 240).toFixed(2));
  const spacingDiff = Math.abs(avgLineVal - spacingSpec.lineValue);

  checks.push({
    id: 'line-spacing',
    category: 'Tipografi & Spasi',
    title: `Jarak Baris (${spacingSpec.multiplier} Spasi)`,
    status: spacingDiff <= 25 ? 'pass' : spacingDiff <= 60 ? 'warning' : 'fail',
    weight: 8,
    expected: `Paragraf isi memakai ${spacingSpec.multiplier} spasi tanpa jarak kosong antarparagraf.`,
    actual: `Rata-rata ${avgMultiplier} spasi pada paragraf isi`,
    recommendation: `Setel jarak baris paragraf isi ke ${spacingSpec.multiplier} spasi dengan before/after 0 pt.`,
    autoFixable: true,
    findings: spacingFindings.length > 0 ? spacingFindings : undefined,
  });

  // 5. PARAGRAPH JUSTIFY & INDENT
  const justifyRatio = bodyParagraphCount > 0 ? justifiedBodyCount / bodyParagraphCount : 0;
  const indentRatio = bodyParagraphCount > 0 ? indentedBodyCount / bodyParagraphCount : 0;

  checks.push({
    id: 'paragraph-indent-justify',
    category: 'Tipografi & Spasi',
    title: 'Perataan & Indentasi Paragraf',
    status:
      bodyParagraphCount === 0
        ? 'warning'
        : justifyRatio >= 0.85 && indentRatio >= 0.75
          ? 'pass'
          : justifyRatio >= 0.5 || indentRatio >= 0.5
            ? 'warning'
            : 'fail',
    weight: 7,
    expected: 'Paragraf isi rata kanan-kiri (Justify) dengan baris pertama menjorok 1 cm.',
    actual:
      bodyParagraphCount > 0
        ? `${Math.round(justifyRatio * 100)}% rata kanan-kiri · ${Math.round(indentRatio * 100)}% menjorok 1 cm`
        : 'Belum ada paragraf isi panjang',
    recommendation:
      'Atur seluruh paragraf isi menjadi rata kanan-kiri (Justify) dan indentasi baris pertama 1 cm.',
    autoFixable: true,
    findings: indentJustifyFindings.length > 0 ? indentJustifyFindings : undefined,
  });

  // 6. HIERARCHICAL CHAPTER & SUBHEADING FORMAT
  const chapterBlocks = ctx.blocks.filter((b) => b.kind === 'chapter');
  let validChapters = 0;
  const headingFatal: string[] = [];
  const headingWarnings: string[] = [];
  const headingFindings: IssueLocation[] = [];
  let hasAutoFixableHeadingIssue = false;

  for (const ch of chapterBlocks) {
    const p = ctx.paragraphs[ch.startParagraphIdx];
    if (!p) continue;
    let chOk = true;

    if (/^(?:BAB|CHAPTER)\s+/i.test(p.trimmed)) {
      chOk = false;
      hasAutoFixableHeadingIssue = true;
      headingFatal.push(`Hapus awalan BAB/CHAPTER pada "${p.trimmed}"`);
      headingFindings.push({
        checkId: 'chapter-format',
        paragraphIndex: p.index,
        label: 'Hapus kata "BAB" di depan judul bab',
        textSnippet: p.trimmed.slice(0, 90),
        matchTerm: p.trimmed.match(/^(?:BAB|CHAPTER)\b/i)?.[0],
      });
    }
    if (p.trimmed !== p.trimmed.toUpperCase()) {
      chOk = false;
      hasAutoFixableHeadingIssue = true;
      headingWarnings.push(`Judul bab belum huruf kapital: "${p.trimmed}"`);
      headingFindings.push({
        checkId: 'chapter-format',
        paragraphIndex: p.index,
        label: 'Ubah judul bab menjadi huruf kapital penuh',
        textSnippet: p.trimmed.slice(0, 90),
      });
    }
    if (Math.abs(p.dominantSizePt - 14) > 0.5) {
      chOk = false;
      hasAutoFixableHeadingIssue = true;
      headingWarnings.push(`Ukuran judul bab "${p.trimmed}" ${p.dominantSizePt} pt (seharusnya 14 pt)`);
      headingFindings.push({
        checkId: 'chapter-format',
        paragraphIndex: p.index,
        label: `Ubah ukuran judul bab ke 14 pt Bold`,
        textSnippet: p.trimmed.slice(0, 90),
      });
    }
    if (!p.isAllBold) {
      chOk = false;
      hasAutoFixableHeadingIssue = true;
      headingWarnings.push(`Judul bab "${p.trimmed}" belum tebal (Bold)`);
      headingFindings.push({
        checkId: 'chapter-format',
        paragraphIndex: p.index,
        label: 'Cetak tebal (Bold) judul bab',
        textSnippet: p.trimmed.slice(0, 90),
      });
    }
    if (chOk) validChapters++;

    for (let i = ch.startParagraphIdx + 1; i <= ch.endParagraphIdx; i++) {
      const sp = ctx.paragraphs[i];
      if (sp.inTable || sp.isEmpty) continue;

      const level = getSubheadingLevel(sp);
      if (level === null) continue;

      if (level === 4) {
        headingFatal.push(`Subjudul melebihi 3 tingkat: "${sp.trimmed.slice(0, 55)}"`);
        if (headingFindings.length < 25) {
          headingFindings.push({
            checkId: 'chapter-format',
            paragraphIndex: sp.index,
            label: 'Batas pengebaban 3 tingkat (dilarang 1.1.1.1)',
            textSnippet: sp.trimmed.slice(0, 90),
            matchTerm: sp.trimmed.match(/^\d+\.\d+\.\d+\.\d+/)?.[0],
          });
        }
        continue;
      }

      const subM = sp.trimmed.match(SUBHEADING_NUM_RE);
      if (subM && (subM[2] === '.' || subM[2] === ':')) {
        hasAutoFixableHeadingIssue = true;
        headingWarnings.push(`Hapus tanda "${subM[2]}" setelah nomor "${subM[1]}"`);
        if (headingFindings.length < 25) {
          headingFindings.push({
            checkId: 'chapter-format',
            paragraphIndex: sp.index,
            label: 'Hapus titik di belakang nomor subbab',
            textSnippet: sp.trimmed.slice(0, 90),
            matchTerm: `${subM[1]}${subM[2]}`,
          });
        }
      }

      if (level === 2 && !sp.isAllBold) {
        hasAutoFixableHeadingIssue = true;
        headingWarnings.push(`Subbab "${sp.trimmed.slice(0, 50)}" belum dicetak tebal (12 pt Bold)`);
        if (headingFindings.length < 25) {
          headingFindings.push({
            checkId: 'chapter-format',
            paragraphIndex: sp.index,
            label: 'Cetak tebal (Bold) subbab tingkat 2',
            textSnippet: sp.trimmed.slice(0, 90),
          });
        }
      } else if (level === 3 && sp.isAllBold) {
        hasAutoFixableHeadingIssue = true;
        headingWarnings.push(
          `Sub-subbab "${sp.trimmed.slice(0, 50)}" dicetak tebal (tingkat 3 wajib TIDAK Bold)`,
        );
        if (headingFindings.length < 25) {
          headingFindings.push({
            checkId: 'chapter-format',
            paragraphIndex: sp.index,
            label: 'Hilangkan cetak tebal pada sub-subbab tingkat 3 (1.1.1)',
            textSnippet: sp.trimmed.slice(0, 90),
          });
        }
      }
    }
  }

  checks.push({
    id: 'chapter-format',
    category: 'Struktur PPTA 2026',
    title: 'Format Judul Bab & Subbab',
    status:
      chapterBlocks.length === 0
        ? 'warning'
        : headingFatal.length > 0
          ? 'fail'
          : headingWarnings.length > 0
            ? 'warning'
            : 'pass',
    weight: 7,
    expected:
      'Bab: 14 pt Bold kapital tanpa kata "BAB"; Subbab (1.1): 12 pt Bold; Sub-subbab (1.1.1): 12 pt tidak Bold; maks. 3 tingkat tanpa titik setelah nomor.',
    actual:
      chapterBlocks.length === 0
        ? 'Judul bab standar belum ditemukan'
        : `${validChapters}/${chapterBlocks.length} bab sesuai${headingFatal.length + headingWarnings.length > 0 ? ` · ${headingFatal.length + headingWarnings.length} catatan subbab` : ''}`,
    recommendation:
      'Gunakan format "I PENDAHULUAN" (14 pt Bold), "1.1 Subbab" (12 pt Bold), dan "1.1.1 Sub-subbab" (12 pt biasa).',
    autoFixable: hasAutoFixableHeadingIssue,
    samples: [...headingFatal, ...headingWarnings].slice(0, 6),
    findings: headingFindings.length > 0 ? headingFindings : undefined,
  });

  return {
    checks,
    detectedFonts: detectedFonts.slice(0, 5),
    detectedBodySizePt: `${dominantBodySize} pt`,
    detectedSpacing: `${avgMultiplier} spasi`,
    bodyParagraphCount,
  };
}
