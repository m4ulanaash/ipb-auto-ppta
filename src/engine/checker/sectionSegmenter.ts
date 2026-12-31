import type {
  DetectedBlockSummary,
  DocumentBlock,
  DocumentBlockKind,
  ParsedDocxContext,
  ParsedParagraph,
} from './types';

interface HeadingMatch {
  kind: DocumentBlockKind;
  label: string;
  chapterNumber?: string;
}

const CHAPTER_RE =
  /^(?:(?:BAB|CHAPTER)\s+)?([IVX]{1,4})[\.\s]+(PENDAHULUAN|INTRODUCTION|TINJAUAN\s+PUSTAKA|LITERATURE\s+REVIEW|KERANGKA\s+PEMIKIRAN|METODE(?:\s+PENELITIAN|\s+KAJIAN)?|METHODS?|METODOLOGI(?:\s+PENELITIAN)?|METHODOLOGY|KOLEKSI\s+DATA|KEADAAN\s+UMUM.*|HASIL\s+DAN\s+PEMBAHASAN|RESULTS?\s+AND\s+DISCUSSION.*|PEMBAHASAN(?:\s+UMUM)?|GENERAL\s+DISCUSSION|SIMPULAN(?:\s+UMUM)?\s+DAN\s+SARAN|KESIMPULAN\s+DAN\s+SARAN|SIMPULAN|KESIMPULAN|(?:GENERAL\s+)?CONCLUSIONS?.*|JADWAL\s+KEGIATAN|RESEARCH\s+SCHEDULE|DESKRIPSI\s+.*|(?:SOFTWARE|PHYSICAL\s+PROTOTYPE|DESIGN|BUSINESS\s+PLAN|POLICY\s+BRIEF|MULTIMEDIA\s+PRODUCT|CASE)\s+DESCRIPTION.*|JUDUL\s+TOPIK.*|TOPIC\s+TITLE.*)$/i;

const BARE_CHAPTER_RE = /^(?:BAB|CHAPTER)\s+([IVX0-9]+)\s*$/i;

const AUTO_NUMBERED_CHAPTER_TITLE_RE =
  /^(PENDAHULUAN|INTRODUCTION|TINJAUAN\s+PUSTAKA|LITERATURE\s+REVIEW|KERANGKA\s+PEMIKIRAN|METODE(?:\s+PENELITIAN|\s+KAJIAN)?|METHODS?|METODOLOGI(?:\s+PENELITIAN)?|METHODOLOGY|KOLEKSI\s+DATA|HASIL\s+DAN\s+PEMBAHASAN|RESULTS?\s+AND\s+DISCUSSION|PEMBAHASAN\s+UMUM|GENERAL\s+DISCUSSION|SIMPULAN\s+DAN\s+SARAN|KESIMPULAN\s+DAN\s+SARAN|SIMPULAN\s+UMUM|GENERAL\s+CONCLUSIONS?|JADWAL\s+KEGIATAN)$/i;

function matchMajorBlockHeading(p: ParsedParagraph): HeadingMatch | null {
  if (p.inTable || p.isEmpty) return null;
  const t = p.trimmed;
  if (t.length > 180) return null;

  if (/^(PERNYATAAN\s+MENGENAI\b.*|DECLARATION\s+ON\b.*|SURAT\s+PERNYATAAN\b.*)$/i.test(t)) {
    return { kind: 'statement', label: 'Pernyataan' };
  }
  if (/^(TIM\s+PENGUJI|PENGUJI\s+LUAR\s+KOMISI|EXAMINER\s+PANEL|BOARD\s+OF\s+EXAMINERS)$/i.test(t)) {
    return { kind: 'examiners', label: 'Tim Penguji' };
  }
  if (/^(LEMBAR\s+PENGESAHAN|HALAMAN\s+PENGESAHAN|APPROVAL\s+SHEET|APPROVAL\s+PAGE)$/i.test(t)) {
    return { kind: 'approval', label: 'Lembar Pengesahan' };
  }
  if (/^(SOROTAN|HIGHLIGHTS)$/i.test(t)) {
    return { kind: 'highlights', label: 'Sorotan' };
  }
  if (/^(ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY)$/i.test(t)) {
    return { kind: 'graphical_abstract', label: 'Abstrak Grafis' };
  }
  if (/^ABSTRAK$/i.test(t)) {
    return { kind: 'abstract_id', label: 'Abstrak' };
  }
  if (/^ABSTRACT$/i.test(t)) {
    return { kind: 'abstract_en', label: 'Abstract' };
  }
  if (/^(RINGKASAN|SUMMARY)$/i.test(t)) {
    return { kind: 'summary', label: 'Ringkasan' };
  }
  if (/^(PRAKATA|KATA\s+PENGANTAR|PREFACE|FOREWORD|ACKNOWLEDGEMENTS?)$/i.test(t)) {
    return { kind: 'preface', label: 'Prakata' };
  }
  if (/^(DAFTAR\s+ISI|TABLE\s+OF\s+CONTENTS)$/i.test(t)) {
    return { kind: 'toc', label: 'Daftar Isi' };
  }
  if (/^(DAFTAR\s+TABEL|LIST\s+OF\s+TABLES)$/i.test(t)) {
    return { kind: 'list_tables', label: 'Daftar Tabel' };
  }
  if (/^(DAFTAR\s+GAMBAR|LIST\s+OF\s+FIGURES)$/i.test(t)) {
    return { kind: 'list_figures', label: 'Daftar Gambar' };
  }
  if (/^(DAFTAR\s+LAMPIRAN|LIST\s+OF\s+APPENDICES)$/i.test(t)) {
    return { kind: 'list_appendices', label: 'Daftar Lampiran' };
  }
  if (/^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(t)) {
    return { kind: 'bibliography', label: 'Daftar Pustaka' };
  }
  if (/^(LAMPIRAN|APPENDICES)$/i.test(t)) {
    return { kind: 'appendices', label: 'Lampiran' };
  }
  if (/^(RIWAYAT\s+HIDUP|BIOGRAPHY)$/i.test(t)) {
    return { kind: 'biography', label: 'Riwayat Hidup' };
  }

  const chMatch = t.match(CHAPTER_RE);
  if (chMatch) {
    const roman = chMatch[1].toUpperCase();
    return { kind: 'chapter', label: `Bab ${roman}`, chapterNumber: roman };
  }
  const bareCh = t.match(BARE_CHAPTER_RE);
  if (bareCh) {
    const num = bareCh[1].toUpperCase();
    return { kind: 'chapter', label: `Bab ${num}`, chapterNumber: num };
  }

  // Word Heading 1 / Indonesian "Judul1" style (official IPB .dotx uses Judul1 + auto-numbering for chapters!)
  const lowerStyle = p.styleId.toLowerCase().replace(/\s+/g, '');
  if (
    lowerStyle === 'judul2' ||
    lowerStyle === 'judul3' ||
    lowerStyle.includes('heading2') ||
    lowerStyle.includes('heading3')
  ) {
    return null;
  }
  const isLevel1Style =
    lowerStyle.includes('heading1') ||
    lowerStyle === '1' ||
    lowerStyle === 'judul1' ||
    lowerStyle === 'judullevel1';

  if (
    (isLevel1Style || (p.numLevel === 0 && p.dominantSizePt >= 13)) &&
    t.length >= 3 &&
    t.length <= 100 &&
    !/^(daftar|list|table\s+of)/i.test(t)
  ) {
    const numMatch = t.match(/^([IVX]{1,4})\s+/i);
    return {
      kind: 'chapter',
      label: numMatch ? `Bab ${numMatch[1].toUpperCase()}` : t.slice(0, 32),
      chapterNumber: numMatch ? numMatch[1].toUpperCase() : undefined,
    };
  }

  // Bare chapter title without explicit style — must be ALL CAPS so Title Case subheadings like "Kerangka Pemikiran" aren't misread as chapters
  if (
    AUTO_NUMBERED_CHAPTER_TITLE_RE.test(t) &&
    t === t.toUpperCase() &&
    (p.isAllBold || p.dominantSizePt >= 13 || p.jc === 'center' || p.numLevel === 0)
  ) {
    return {
      kind: 'chapter',
      label: t.slice(0, 32),
    };
  }

  return null;
}

function looksLikeTocLine(p: ParsedParagraph): boolean {
  const lowerStyle = p.styleId.toLowerCase();
  if (lowerStyle.startsWith('toc')) return true;
  if (p.hasTocField) return true;
  // Trailing dot leaders + page number or tab + roman/arabic page number
  if (/\.{3,}\s*(?:[ivxlcdm]+|\d+)\s*$/i.test(p.trimmed)) return true;
  if (/\t\s*(?:[ivxlcdm]+|\d+)\s*$/i.test(p.text)) return true;
  return false;
}

function startsOnNewPageAt(
  paragraphs: ParsedParagraph[],
  idx: number,
  prevBlock: DocumentBlock | null,
): boolean {
  if (idx === 0) return true;
  const p = paragraphs[idx];
  if (p.hasPageBreakBefore) return true;
  if (prevBlock && p.sectionIndex > prevBlock.sectionIndex) return true;

  // Check if any preceding paragraph since the previous non-empty paragraph had an inline page break or section break
  for (let i = idx - 1; i >= Math.max(0, idx - 6); i--) {
    const prev = paragraphs[i];
    if (prev.hasInlinePageBreak || prev.hasSectionBreakAfter) return true;
    if (!prev.isEmpty && !prev.inTable) break;
  }
  return false;
}

/**
 * Stage 2 of the Modular Checker:
 * Slices the parsed Document IR into isolated, ordered PPTA DocumentBlocks.
 */
export function segmentDocumentBlocks(ctx: ParsedDocxContext): ParsedDocxContext {
  const { paragraphs } = ctx;
  const blocks: DocumentBlock[] = [];

  const isTocBlock = (k: DocumentBlockKind | null) =>
    k === 'toc' || k === 'list_tables' || k === 'list_figures' || k === 'list_appendices';

  let currentBlock: DocumentBlock | null = null;
  let seenFirstRealHeading = false;

  const closeCurrentBlock = (endIdx: number) => {
    if (currentBlock) {
      currentBlock.endParagraphIdx = Math.max(currentBlock.startParagraphIdx, endIdx);
      blocks.push(currentBlock);
      currentBlock = null;
    }
  };

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];

    // Special case: inside a borderless/approval layout table, detect Tim Penguji / Lembar Pengesahan on a new section
    if (p.inTable) {
      if (
        currentBlock &&
        currentBlock.kind !== 'approval' &&
        currentBlock.kind !== 'chapter' &&
        currentBlock.kind !== 'bibliography' &&
        p.sectionIndex > currentBlock.sectionIndex &&
        /disetujui\s+oleh|approved\s+by|judul\s+(?:skripsi|tesis|disertasi|prototipe|proyek)|title\s+of\s+(?:undergraduate|master|dissertation|thesis)/i.test(
          p.trimmed,
        )
      ) {
        closeCurrentBlock(i - 1);
        currentBlock = {
          kind: 'approval',
          label: 'Lembar Pengesahan',
          headingText: p.trimmed.slice(0, 60),
          startParagraphIdx: i,
          endParagraphIdx: i,
          sectionIndex: p.sectionIndex,
          startsOnNewPage: true,
        };
      }
      continue;
    }

    if (p.isEmpty) continue;

    const matched = matchMajorBlockHeading(p);
    const inTocNow = currentBlock !== null && isTocBlock(currentBlock.kind);

    if (matched) {
      const lowerStyle = p.styleId.toLowerCase().replace(/\s+/g, '');
      const isHeading1Style =
        lowerStyle.includes('heading1') ||
        lowerStyle === '1' ||
        lowerStyle === 'judul1' ||
        lowerStyle === 'judullevel1';
      const isCentered = p.jc === 'center';
      const newPage = startsOnNewPageAt(paragraphs, i, currentBlock);

      // Guard against TOC lines mimicking real major headings!
      if (inTocNow) {
        const isSelfListTransition =
          (matched.kind === 'list_tables' ||
            matched.kind === 'list_figures' ||
            matched.kind === 'list_appendices') &&
          (isCentered || isHeading1Style || newPage) &&
          !looksLikeTocLine(p);

        const isRealExitFromToc =
          !looksLikeTocLine(p) &&
          (isSelfListTransition || isHeading1Style || isCentered || newPage);

        if (!isRealExitFromToc) {
          continue;
        }
      }

      // If this is the first major heading and paragraphs came before it, close Cover block!
      if (!seenFirstRealHeading && i > 0) {
        const firstNonEmptyBefore = paragraphs
          .slice(0, i)
          .find((pp) => !pp.isEmpty || pp.images.length > 0);
        if (firstNonEmptyBefore && !currentBlock) {
          blocks.push({
            kind: 'cover',
            label: 'Sampul',
            headingText: firstNonEmptyBefore.trimmed.slice(0, 80),
            startParagraphIdx: 0,
            endParagraphIdx: i - 1,
            sectionIndex: firstNonEmptyBefore.sectionIndex,
            startsOnNewPage: true,
          });
        }
      }

      seenFirstRealHeading = true;
      const prevBlock: DocumentBlock | null =
        currentBlock ?? (blocks.length > 0 ? blocks[blocks.length - 1] : null);
      closeCurrentBlock(i - 1);

      currentBlock = {
        kind: matched.kind,
        label: matched.label,
        headingText: p.trimmed,
        startParagraphIdx: i,
        endParagraphIdx: i,
        sectionIndex: p.sectionIndex,
        startsOnNewPage: startsOnNewPageAt(paragraphs, i, prevBlock),
        chapterNumber: matched.chapterNumber,
      };
      continue;
    }

    // Detect implicit Lembar Pengesahan / Tim Penguji on a new section even without explicit "LEMBAR PENGESAHAN" title
    // (In official IPB PPTA 2026 templates, Tim Penguji & Lembar Pengesahan appear in front-matter sections after Abstrak/Pernyataan!)
    if (
      seenFirstRealHeading &&
      currentBlock &&
      currentBlock.kind !== 'chapter' &&
      currentBlock.kind !== 'bibliography' &&
      currentBlock.kind !== 'appendices' &&
      currentBlock.kind !== 'biography'
    ) {
      const enteredNewSection: boolean = p.sectionIndex > currentBlock.sectionIndex;
      const newPage: boolean = startsOnNewPageAt(paragraphs, i, currentBlock);
      if (
        currentBlock.kind !== 'examiners' &&
        (enteredNewSection || newPage) &&
        /^(?:penguji\s+luar\s+komisi|tim\s+penguji|examiner\s+panel|anggota\s+penguji)/i.test(p.trimmed)
      ) {
        closeCurrentBlock(i - 1);
        currentBlock = {
          kind: 'examiners',
          label: 'Tim Penguji',
          headingText: p.trimmed.slice(0, 80),
          startParagraphIdx: i,
          endParagraphIdx: i,
          sectionIndex: p.sectionIndex,
          startsOnNewPage: true,
        };
        continue;
      }
      if (
        currentBlock.kind !== 'approval' &&
        /^(?:judul\s+(?:skripsi|tesis|disertasi|proposal|prototipe|proyek)|title\s+of\s+(?:undergraduate|master|dissertation|thesis)|disetujui\s+oleh|approved\s+by)\s*[:：]?/i.test(
          p.trimmed,
        )
      ) {
        closeCurrentBlock(i - 1);
        currentBlock = {
          kind: 'approval',
          label: 'Lembar Pengesahan',
          headingText: p.trimmed.slice(0, 80),
          startParagraphIdx: i,
          endParagraphIdx: i,
          sectionIndex: p.sectionIndex,
          startsOnNewPage: enteredNewSection || newPage,
        };
        continue;
      }
    }

    // If we haven't seen any major heading yet, start Cover block
    if (!seenFirstRealHeading && !currentBlock) {
      currentBlock = {
        kind: 'cover',
        label: 'Sampul',
        headingText: p.trimmed.slice(0, 80),
        startParagraphIdx: 0,
        endParagraphIdx: i,
        sectionIndex: p.sectionIndex,
        startsOnNewPage: true,
      };
    }
  }

  // Close trailing block
  closeCurrentBlock(paragraphs.length - 1);

  // Build O(1) paragraphIndex -> DocumentBlock lookup
  const paragraphBlockMap = new Map<number, DocumentBlock>();
  for (const b of blocks) {
    for (let idx = b.startParagraphIdx; idx <= b.endParagraphIdx; idx++) {
      paragraphBlockMap.set(idx, b);
    }
  }

  ctx.blocks = blocks;
  ctx.paragraphBlockMap = paragraphBlockMap;
  return ctx;
}

export function getBlocksByKind(
  ctx: ParsedDocxContext,
  ...kinds: DocumentBlockKind[]
): DocumentBlock[] {
  const set = new Set(kinds);
  return ctx.blocks.filter((b) => set.has(b.kind));
}

export function getParagraphsInBlock(
  ctx: ParsedDocxContext,
  block: DocumentBlock,
): ParsedParagraph[] {
  return ctx.paragraphs.slice(block.startParagraphIdx, block.endParagraphIdx + 1);
}

export function buildDetectedBlockSummaries(
  ctx: ParsedDocxContext,
  hasCoverLogo: boolean,
): DetectedBlockSummary[] {
  const hasKind = (...kinds: DocumentBlockKind[]) =>
    ctx.blocks.some((b) => kinds.includes(b.kind));
  const chapterCount = ctx.blocks.filter((b) => b.kind === 'chapter').length;
  const dataTableCount = ctx.tables.filter((t) => {
    if (t.isLayoutTable) return false;
    const blk = ctx.paragraphBlockMap.get(t.startParagraphIdx);
    return blk?.kind !== 'appendices';
  }).length;
  const isProposalOrSeminar =
    ctx.options.templateId === 'kolokium_sempro' ||
    ctx.options.templateId === 'makalah_semhas';

  const items: DetectedBlockSummary[] = [
    { id: 'cover', label: 'Sampul', found: hasKind('cover') },
    { id: 'logo', label: 'Logo IPB', found: hasCoverLogo },
  ];
  if (!isProposalOrSeminar) {
    items.push({ id: 'statement', label: 'Pernyataan & AI', found: hasKind('statement') });
  }
  items.push(
    { id: 'approval', label: 'Pengesahan', found: hasKind('approval') },
    { id: 'abstract', label: 'Abstrak', found: hasKind('abstract_id', 'abstract_en', 'summary') },
    { id: 'toc', label: 'Daftar Isi', found: hasKind('toc') },
    { id: 'chapters', label: chapterCount > 0 ? `${chapterCount} Bab` : 'Bab Isi', found: chapterCount > 0 },
    { id: 'tables', label: dataTableCount > 0 ? `${dataTableCount} Tabel` : 'Tabel', found: dataTableCount > 0 },
    { id: 'bibliography', label: 'Daftar Pustaka', found: hasKind('bibliography') },
  );
  return items;
}
