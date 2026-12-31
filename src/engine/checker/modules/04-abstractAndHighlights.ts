import {
  PPTA_SPECS,
  countContentWordsExcludingPrepositions,
  countWords,
} from '../../pptaRules';
import { getBlocksByKind, getParagraphsInBlock } from '../sectionSegmenter';
import type { CheckItem, IssueLocation, ParsedDocxContext, ParsedParagraph } from '../types';

function isAbstractMetaLine(p: ParsedParagraph): boolean {
  const t = p.trimmed;
  if (!t) return true;
  if (/^(?:ABSTRAK|ABSTRACT|RINGKASAN|SUMMARY)$/i.test(t)) return true;
  if (/^(?:kata\s+kunci|keywords)\s*[:：]/i.test(t)) return true;
  if (/dibimbing\s+oleh|supervised\s+by/i.test(t)) return true;
  if (p.jc === 'center' && t.length < 180) return true;
  if (t.length < 90 && t === t.toUpperCase() && !/[.!?]$/.test(t)) return true;
  return false;
}

export function runAbstractAndHighlightsChecks(ctx: ParsedDocxContext): CheckItem[] {
  const checks: CheckItem[] = [];
  const isIdPrimary = ctx.options.language === 'id';

  // ==================== 1. ABSTRACT & KEYWORDS ====================
  const primaryBlocks = getBlocksByKind(
    ctx,
    isIdPrimary ? 'abstract_id' : 'abstract_en',
    'summary',
  );
  const foreignBlocks = getBlocksByKind(
    ctx,
    isIdPrimary ? 'abstract_en' : 'abstract_id',
  );

  const fatalIssues: string[] = [];
  const warningIssues: string[] = [];
  const findings: IssueLocation[] = [];

  let abstractWordCount = 0;
  let abstractBodyParaCount = 0;
  let foreignItalicPct: number | null = null;
  let hasUnsortedKeywords = false;

  if (primaryBlocks.length === 0) {
    fatalIssues.push('Bagian Abstrak belum ditemukan di dokumen.');
  } else {
    const primaryBlock = primaryBlocks[0];
    const isRingkasan = primaryBlock.kind === 'summary';
    const paras = getParagraphsInBlock(ctx, primaryBlock).filter(
      (p) => !p.inTable && !p.isEmpty,
    );

    const bodyParas: ParsedParagraph[] = [];
    let keywordsPara: ParsedParagraph | null = null;
    let keywordsExtraLine = '';

    for (let i = 0; i < paras.length; i++) {
      const p = paras[i];
      if (p.index === primaryBlock.startParagraphIdx) continue;
      if (/^(?:kata\s+kunci|keywords)\s*[:：]/i.test(p.trimmed)) {
        keywordsPara = p;
        // Include continuation line right after Kata kunci if the author pressed Enter mid-list
        const nextP = paras[i + 1];
        if (nextP && nextP.trimmed.length < 100 && !/[?!]/.test(nextP.trimmed)) {
          keywordsExtraLine = ' ' + nextP.trimmed;
        }
        break;
      }
      if (!isAbstractMetaLine(p)) {
        bodyParas.push(p);
      }
    }

    abstractBodyParaCount = bodyParas.length;
    const abstractBodyText = bodyParas.map((p) => p.trimmed).join(' ');
    abstractWordCount = countWords(abstractBodyText);

    if (!isRingkasan) {
      if (abstractBodyParaCount > 1) {
        fatalIssues.push(
          `Abstrak terpecah menjadi ${abstractBodyParaCount} paragraf (wajib tepat 1 paragraf)`,
        );
        findings.push({
          checkId: 'abstract-keywords-2026',
          paragraphIndex: bodyParas[1].index,
          label: `Gabungkan isi Abstrak menjadi 1 paragraf utuh`,
          textSnippet: bodyParas[1].trimmed.slice(0, 90),
        });
      }

      if (abstractWordCount > PPTA_SPECS.limits2026.abstractMaxWords) {
        fatalIssues.push(
          `Abstrak berjumlah ${abstractWordCount} kata (maksimal 200 kata)`,
        );
        if (bodyParas[0]) {
          findings.push({
            checkId: 'abstract-keywords-2026',
            paragraphIndex: bodyParas[0].index,
            label: `Ringkas Abstrak hingga maksimal 200 kata (saat ini ${abstractWordCount} kata)`,
            textSnippet: bodyParas[0].trimmed.slice(0, 90),
          });
        }
      } else if (abstractWordCount === 0) {
        fatalIssues.push('Isi paragraf Abstrak belum terbaca.');
      }
    }

    const citeInAbs = abstractBodyText.match(
      /\([A-Z][A-Za-zÀ-ÿ\-]+[^)]*(?:19|20)\d{2}[a-z]?\)/,
    );
    if (citeInAbs) {
      fatalIssues.push(`Hapus sitasi "${citeInAbs[0]}" dari dalam Abstrak`);
      const citePara = bodyParas.find((p) => p.trimmed.includes(citeInAbs[0]));
      if (citePara) {
        findings.push({
          checkId: 'abstract-keywords-2026',
          paragraphIndex: citePara.index,
          label: `Abstrak tidak boleh memuat sitasi "${citeInAbs[0]}"`,
          textSnippet: citePara.trimmed.slice(0, 90),
          matchTerm: citeInAbs[0],
        });
      }
    }

    if (keywordsPara) {
      const combinedKw = `${keywordsPara.trimmed}${keywordsExtraLine}`;
      const afterColon = combinedKw
        .replace(/^(?:kata\s+kunci|keywords)\s*[:：]\s*/i, '')
        .replace(/\.$/, '');
      const kwList = afterColon
        .split(/[,;]/)
        .map((k) => k.trim())
        .filter(Boolean);
      if (kwList.length < 3 || kwList.length > PPTA_SPECS.limits2026.keywordsMaxCount) {
        warningIssues.push(`Jumlah kata kunci ${kwList.length} (seharusnya 3–5 kata/frasa)`);
        findings.push({
          checkId: 'abstract-keywords-2026',
          paragraphIndex: keywordsPara.index,
          label: `Gunakan 3–5 kata kunci (saat ini ${kwList.length})`,
          textSnippet: keywordsPara.trimmed.slice(0, 90),
        });
      }
      const sorted = [...kwList].sort((a, b) =>
        a.localeCompare(b, 'id', { sensitivity: 'base' }),
      );
      const isAlpha = kwList.every((k, i) => k.toLowerCase() === sorted[i].toLowerCase());
      if (kwList.length >= 2 && !isAlpha) {
        hasUnsortedKeywords = true;
        warningIssues.push(`Urutkan kata kunci A–Z: ${sorted.join(', ')}`);
        findings.push({
          checkId: 'abstract-keywords-2026',
          paragraphIndex: keywordsPara.index,
          label: `Urutkan kata kunci A–Z: ${sorted.join(', ')}`,
          textSnippet: keywordsPara.trimmed.slice(0, 90),
        });
      }
    } else if (!isRingkasan) {
      warningIssues.push('Baris "Kata kunci:" belum ada di akhir Abstrak');
    }
  }

  // Foreign language abstract italic check
  if (foreignBlocks.length > 0) {
    const fBlock = foreignBlocks[0];
    const fParas = getParagraphsInBlock(ctx, fBlock).filter(
      (p) =>
        !p.inTable &&
        !p.isEmpty &&
        p.index !== fBlock.startParagraphIdx &&
        !isAbstractMetaLine(p),
    );
    let totalRuns = 0;
    let italicRuns = 0;
    for (const p of fParas) {
      for (const r of p.runs) {
        if (!r.text.trim()) continue;
        totalRuns++;
        if (r.italic) italicRuns++;
      }
    }
    if (totalRuns > 0) {
      foreignItalicPct = Math.round((italicRuns / totalRuns) * 100);
      if (foreignItalicPct < 75) {
        warningIssues.push(
          isIdPrimary
            ? `Abstract bahasa Inggris belum dicetak miring penuh (${foreignItalicPct}%)`
            : `Abstrak bahasa Indonesia belum dicetak miring penuh (${foreignItalicPct}%)`,
        );
        if (fParas[0]) {
          findings.push({
            checkId: 'abstract-keywords-2026',
            paragraphIndex: fParas[0].index,
            label: 'Cetak miring (italic) seluruh paragraf abstrak bahasa asing',
            textSnippet: fParas[0].trimmed.slice(0, 90),
          });
        }
      }
    }
  }

  const allAbsIssues = [...fatalIssues, ...warningIssues];
  checks.push({
    id: 'abstract-keywords-2026',
    category: 'AI, Sorotan & Abstrak',
    title: 'Abstrak & Kata Kunci',
    status:
      fatalIssues.length > 0
        ? 'fail'
        : warningIssues.length > 0
          ? 'warning'
          : 'pass',
    weight: 7,
    expected:
      'Satu paragraf maksimal 200 kata tanpa sitasi, abstrak bahasa asing dicetak miring, dan 3–5 kata kunci urut abjad A–Z.',
    actual:
      abstractWordCount > 0
        ? `${abstractBodyParaCount} paragraf · ${abstractWordCount} kata${foreignItalicPct !== null ? ` · Asing miring ${foreignItalicPct}%` : ''}`
        : 'Abstrak belum ditemukan',
    recommendation:
      allAbsIssues[0] || 'Abstrak dan kata kunci sudah sesuai.',
    autoFixable: hasUnsortedKeywords,
    samples: allAbsIssues.length > 0 ? allAbsIssues : undefined,
    findings: findings.length > 0 ? findings : undefined,
  });

  // ==================== 2. SOROTAN & ABSTRAK GRAFIS (OPTIONAL NEUTRAL) ====================
  const hlBlocks = getBlocksByKind(ctx, 'highlights');
  const gaBlocks = getBlocksByKind(ctx, 'graphical_abstract');

  if (hlBlocks.length === 0 && gaBlocks.length === 0) {
    checks.push({
      id: 'highlights-graphical-abstract',
      category: 'AI, Sorotan & Abstrak',
      title: 'Sorotan & Abstrak Grafis (Opsional)',
      status: 'pass',
      isOptionalNeutral: true,
      weight: 3,
      expected:
        'Opsional sesuai ketentuan prodi. Jika disertakan: 3–5 poin Sorotan (≤100 kar./poin) dan judul Abstrak Grafis ≤6 kata inti.',
      actual: 'Tidak disertakan (opsional)',
      recommendation: 'Tambahkan hanya jika diminta oleh program studi atau pembimbing.',
      autoFixable: false,
    });
  } else {
    const optIssues: string[] = [];
    const optFindings: IssueLocation[] = [];
    let hlCount = 0;
    let gaWords = 0;

    if (hlBlocks.length > 0) {
      const points: ParsedParagraph[] = [];
      for (const hb of hlBlocks) {
        const ps = getParagraphsInBlock(ctx, hb).filter(
          (p) =>
            !p.inTable &&
            !p.isEmpty &&
            p.index !== hb.startParagraphIdx &&
            !/dibimbing\s+oleh|supervised\s+by/i.test(p.trimmed) &&
            p.trimmed.length >= 15,
        );
        points.push(...ps);
      }
      hlCount = points.length;
      const maxAllowed = hlBlocks.length >= 2 ? 10 : 5;
      if (hlCount < 3 || hlCount > maxAllowed) {
        optIssues.push(`Jumlah poin Sorotan ${hlCount} (seharusnya 3–5 poin per bahasa)`);
      }
      for (const pt of points) {
        if (pt.trimmed.length > PPTA_SPECS.limits2026.highlightsMaxCharsPerPoint) {
          optIssues.push(
            `Poin Sorotan terlalu panjang (${pt.trimmed.length}/100 karakter): "${pt.trimmed.slice(0, 50)}..."`,
          );
          optFindings.push({
            checkId: 'highlights-graphical-abstract',
            paragraphIndex: pt.index,
            label: `Persingkat poin Sorotan ke maksimal 100 karakter (saat ini ${pt.trimmed.length})`,
            textSnippet: pt.trimmed.slice(0, 90),
          });
        }
      }
    }

    if (gaBlocks.length > 0) {
      const gb = gaBlocks[0];
      const gParas = getParagraphsInBlock(ctx, gb);
      const gaImages = gParas.flatMap((p) => p.images);
      if (gaImages.length === 0) {
        optIssues.push('Halaman Abstrak Grafis belum berisi gambar visual');
      }
      const titleCand = gParas.find(
        (p) =>
          !p.inTable &&
          !p.isEmpty &&
          p.index !== gb.startParagraphIdx &&
          !p.trimmed.startsWith('[') &&
          p.trimmed.length >= 6 &&
          p.trimmed.length <= 120,
      );
      if (titleCand) {
        gaWords = countContentWordsExcludingPrepositions(titleCand.trimmed);
        if (gaWords > PPTA_SPECS.limits2026.graphicalAbstractMaxTitleWords) {
          optIssues.push(`Judul Abstrak Grafis ${gaWords} kata inti (maks. 6 kata inti)`);
          optFindings.push({
            checkId: 'highlights-graphical-abstract',
            paragraphIndex: titleCand.index,
            label: `Ringkas judul Abstrak Grafis ke maksimal 6 kata inti`,
            textSnippet: titleCand.trimmed.slice(0, 90),
          });
        }
      }
    }

    checks.push({
      id: 'highlights-graphical-abstract',
      category: 'AI, Sorotan & Abstrak',
      title: 'Sorotan & Abstrak Grafis',
      status: optIssues.length === 0 ? 'pass' : 'warning',
      weight: 3,
      expected:
        '3–5 poin Sorotan (≤100 karakter/poin) dan Abstrak Grafis bergambar dengan judul ≤6 kata inti.',
      actual: `${hlCount > 0 ? `${hlCount} poin Sorotan` : 'Tanpa Sorotan'}${gaBlocks.length > 0 ? ` · Judul grafis ${gaWords} kata inti` : ''}`,
      recommendation:
        optIssues[0] || 'Format Sorotan dan Abstrak Grafis sudah sesuai.',
      autoFixable: false,
      samples: optIssues.length > 0 ? optIssues.slice(0, 5) : undefined,
      findings: optFindings.length > 0 ? optFindings : undefined,
    });
  }

  return checks;
}
