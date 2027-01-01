import JSZip from 'jszip';
import { checkDocxCompliance } from '../pptaChecker';
import { type DocumentLanguage, PPTA_SPECS, cmToTwips } from '../pptaRules';
import {
  clampParagraphTabStops,
  cleanPdfHeadingArtifact,
  compensatePdfListIndents,
  compensatePdfPreservedIndents,
  detectPdfConvertedDocx,
  normalizeTablesToPrintableWidth,
  repairOrphanedMultilevelNumbering,
  splitGluedApprovalLecturerLine,
} from '../pdfDocxSanitizer';
import {
  W_NS,
  classifyParagraph,
  getDirectChildByLocalName,
  getElementsByWName,
  getOrCreateWChild,
  getParagraphStyleId,
  getParagraphText,
  getWAttr,
  isInsideTable,
  isInsideTextbox,
  isLevel3Subheading,
  isListParagraph,
  parseXml,
  removeWAttr,
  serializeXml,
  setWAttr,
} from '../xmlUtils';
import {
  buildLayoutAndCheckDiffs,
  formatOpenTablesSupplement5,
  readStyleFontAndSizeDefaults,
  roleToDisplayLabel,
  updateStylesXml,
} from './tableAndStylesFixer';
import {
  autoFixBibliographySupplement9,
  autoFixCitationsInText,
  autoFixEydInText,
  autoFixSupplement4InText,
  normalizeChapterTitle2026,
  withProtectedSpans,
} from './textFixers';
import type {
  DiffTag,
  FormatChangeSummary,
  FormatResult,
  FormatterOptions,
  ParagraphTextDiff,
} from './types';
import {
  clearAllIndents,
  coalesceIdenticalAdjacentRuns,
  ensurePreserveSpace,
  fixCaptionPreservingRuns,
  fixSubheadingNumberingPreservingRuns,
  getEditableTextNodes,
  getStyleableRuns,
  isCodeOrMathParagraph,
  isTableFootnoteParagraph,
  isTocLikeParagraph,
  italicizeEtAlInParagraph,
  paragraphContainsPageOrSectionBreak,
  paragraphHasDrawing,
  setRunFontAndSize,
  sortKeywordsInParagraph,
  stripTrailingPeriodPreservingRuns,
} from './xmlRunHelpers';

export * from './types';
export {
  autoFixBibliographySupplement9,
  autoFixCitationsInText,
  autoFixEydInText,
  autoFixSupplement4InText,
  normalizeChapterTitle2026,
} from './textFixers';
export { formatPlainTextToPpta } from './plainTextFormatter';

export async function formatDocxToPpta(
  arrayBuffer: ArrayBuffer,
  options: FormatterOptions,
): Promise<FormatResult> {
  const beforeReport = await checkDocxCompliance(arrayBuffer, {
    fileName: options.fileName,
    templateId: options.templateId,
    language: options.language,
    spacingMode: options.spacingMode,
    marginMode: options.marginMode,
  });

  const zip = await JSZip.loadAsync(arrayBuffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error('File .docx tidak valid (word/document.xml tidak ditemukan).');
  }

  const doc = parseXml(await docXmlFile.async('string'));
  const marginSpec = PPTA_SPECS.margins[options.marginMode];
  const spacingSpec = PPTA_SPECS.spacing[options.spacingMode];

  const changes: FormatChangeSummary = {
    sectionsFixed: 0,
    fontsStandardized: 0,
    paragraphsFormatted: 0,
    chaptersNormalized: 0,
    citationsFixed: 0,
    supplement4Fixed: 0,
    eydFixed: 0,
    captionsFixed: 0,
    doubleSpacesCleaned: 0,
    etAlItalicized: 0,
    tablesFormattedOpen: 0,
    publishersAbbreviated: 0,
    keywordsSorted: 0,
    stylesUpdated: false,
  };

  const stylesFile = zip.file('word/styles.xml');
  const originalStylesXml = stylesFile ? await stylesFile.async('string') : null;
  const origStyleDefaults = readStyleFontAndSizeDefaults(originalStylesXml);
  if (stylesFile && originalStylesXml) {
    zip.file('word/styles.xml', updateStylesXml(originalStylesXml, spacingSpec.lineValue));
    changes.stylesUpdated = true;
  }

  // Detect whether this .docx came from a PDF-to-Word converter so PDF-specific heuristics
  // stay cleanly isolated from native Microsoft Word .docx documents (see pdfDocxSanitizer.ts).
  const sectPrs = getElementsByWName(doc, 'sectPr');
  const targetLeftTwips = cmToTwips(marginSpec.leftCm);
  const targetRightTwips = cmToTwips(marginSpec.rightCm);
  const pdfInfo = detectPdfConvertedDocx(doc, targetLeftTwips, targetRightTwips);

  // Enforce A4 paper size (preserving intentional landscape pages for wide tables/maps per Suplemen 5)
  // & PPTA 2026 margins on every w:sectPr
  for (const sectPr of sectPrs) {
    const pgSz = getOrCreateWChild(doc, sectPr, 'pgSz');
    const prevW = Number(getWAttr(pgSz, 'w') || 0);
    const prevH = Number(getWAttr(pgSz, 'h') || 0);
    const prevOrient = getWAttr(pgSz, 'orient');
    const isLandscape = prevOrient === 'landscape' || (prevW > 0 && prevH > 0 && prevW > prevH);

    if (isLandscape) {
      setWAttr(pgSz, 'w', String(PPTA_SPECS.paper.heightTwips));
      setWAttr(pgSz, 'h', String(PPTA_SPECS.paper.widthTwips));
      setWAttr(pgSz, 'orient', 'landscape');
    } else {
      setWAttr(pgSz, 'w', String(PPTA_SPECS.paper.widthTwips));
      setWAttr(pgSz, 'h', String(PPTA_SPECS.paper.heightTwips));
      removeWAttr(pgSz, 'orient');
    }

    const pgMar = getOrCreateWChild(doc, sectPr, 'pgMar');
    setWAttr(pgMar, 'top', String(cmToTwips(marginSpec.topCm)));
    setWAttr(pgMar, 'bottom', String(cmToTwips(marginSpec.bottomCm)));
    setWAttr(pgMar, 'left', String(targetLeftTwips));
    setWAttr(pgMar, 'right', String(targetRightTwips));
    setWAttr(pgMar, 'header', String(cmToTwips(marginSpec.headerCm)));
    setWAttr(pgMar, 'footer', String(cmToTwips(marginSpec.footerCm)));
    setWAttr(pgMar, 'gutter', '0');

    changes.sectionsFixed++;
  }

  // Handle mirrorMargins & <w:updateFields w:val="true"/> (auto-refresh TOC/List of Tables) in word/settings.xml
  const settingsFile = zip.file('word/settings.xml');
  if (settingsFile) {
    const settingsDoc = parseXml(await settingsFile.async('string'));
    const root = settingsDoc.documentElement;
    if (root) {
      let settingsChanged = false;
      const existingMm = getDirectChildByLocalName(root, 'mirrorMargins');
      if (marginSpec.mirror && !existingMm) {
        root.appendChild(settingsDoc.createElementNS(W_NS, 'w:mirrorMargins'));
        settingsChanged = true;
      } else if (!marginSpec.mirror && existingMm) {
        root.removeChild(existingMm);
        settingsChanged = true;
      }
      const existingUf = getDirectChildByLocalName(root, 'updateFields');
      if (!existingUf) {
        const uf = settingsDoc.createElementNS(W_NS, 'w:updateFields');
        setWAttr(uf, 'val', 'true');
        root.appendChild(uf);
        settingsChanged = true;
      }
      if (settingsChanged) {
        zip.file('word/settings.xml', serializeXml(settingsDoc));
      }
    }
  } else {
    zip.file(
      'word/settings.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}">${marginSpec.mirror ? '<w:mirrorMargins/>' : ''}<w:updateFields w:val="true"/></w:settings>`,
    );
  }

  // Normalize tables so column widths never overflow the printable A4 area (e.g. 14 cm = 7937 twips).
  // Resetting artificial tblInd is only performed on PDF-converted .docx files.
  const printableWidthTwips = Math.max(
    5000,
    PPTA_SPECS.paper.widthTwips - targetLeftTwips - targetRightTwips,
  );
  normalizeTablesToPrintableWidth(doc, printableWidthTwips, pdfInfo.isPdfConverted);

  // Repair PDF-converter orphaned multilevel subheading numbering (e.g. "0.1 Latar Belakang" -> "1.1 Latar Belakang")
  if (pdfInfo.isPdfConverted) {
    const numberingFile = zip.file('word/numbering.xml');
    if (numberingFile) {
      const numberingDoc = parseXml(await numberingFile.async('string'));
      if (repairOrphanedMultilevelNumbering(doc, numberingDoc)) {
        zip.file('word/numbering.xml', serializeXml(numberingDoc));
      }
    }
  }

  // Convert content tables to official PPTA 2026 Open Three-Line Tables (Suplemen 5)
  if (options.formatOpenTables !== false) {
    changes.tablesFormattedOpen = formatOpenTablesSupplement5(doc);
  }

  const allParagraphs = getElementsByWName(doc, 'p');
  const textDiffs: ParagraphTextDiff[] = [];
  let formatOnlyDiffsCount = 0;
  const MAX_BODY_FORMAT_ONLY_DIFFS = 30;
  let inBibliography = false;
  let inToc = false;
  let inApproval = false;
  let inAppendix = false;
  let inHighlights = false;
  let inGraphicalAbstract = false;
  let inForeignAbstract = false;
  let seenFirstMajorHeading = false;
  let nonEmptyCount = 0;
  let prevHadPageBreak = false;
  let lastMajorWasDaftar = false;
  let lastMajorHeadingUpper = '';
  let currentSectionContext = 'Halaman Awal / Sampul';

  const isFollowedByTable = (
    paraEl: Element,
  ): { followed: boolean; spacerBlankParas: Element[] } => {
    const blanks: Element[] = [];
    let sib: Node | null = paraEl.nextSibling;
    while (sib) {
      if (sib.nodeType === 1) {
        const el = sib as Element;
        if (el.localName === 'tbl') {
          return { followed: true, spacerBlankParas: blanks };
        }
        if (el.localName === 'p') {
          const sibTxt = getParagraphText(el).trim();
          if (!sibTxt && !paragraphHasDrawing(el) && !paragraphContainsPageOrSectionBreak(el) && blanks.length < 2) {
            blanks.push(el);
            sib = sib.nextSibling;
            continue;
          }
          // Allow one short instructional line between a section title (e.g. "B. Karakteristik Individu") and its table
          if (sibTxt.length > 0 && sibTxt.length <= 160 && blanks.length === 0) {
            let sib2: Node | null = el.nextSibling;
            while (sib2 && sib2.nodeType !== 1) sib2 = sib2.nextSibling;
            if (sib2 && (sib2 as Element).localName === 'tbl') {
              return { followed: true, spacerBlankParas: [el] };
            }
          }
          return { followed: false, spacerBlankParas: [] };
        }
        if (el.localName !== 'bookmarkStart' && el.localName !== 'bookmarkEnd') {
          return { followed: false, spacerBlankParas: [] };
        }
      }
      sib = sib.nextSibling;
    }
    return { followed: false, spacerBlankParas: [] };
  };

  const isFollowedByFigureCaption = (paraEl: Element): Element[] | null => {
    const blanks: Element[] = [];
    let sib: Node | null = paraEl.nextSibling;
    while (sib) {
      if (sib.nodeType === 1) {
        const el = sib as Element;
        if (el.localName === 'p') {
          const sibTxt = getParagraphText(el).trim();
          if (!sibTxt && !paragraphContainsPageOrSectionBreak(el) && blanks.length < 2) {
            blanks.push(el);
            sib = sib.nextSibling;
            continue;
          }
          if (/^(?:Gambar|Figure)\s+\d+/i.test(sibTxt)) {
            return blanks;
          }
          return null;
        }
        if (el.localName !== 'bookmarkStart' && el.localName !== 'bookmarkEnd') {
          return null;
        }
      }
      sib = sib.nextSibling;
    }
    return null;
  };

  const ensureKeepWithNext = (paraEl: Element, spacers: Element[] = []) => {
    const pr = getOrCreateWChild(doc, paraEl, 'pPr', true);
    getOrCreateWChild(doc, pr, 'keepNext');
    getOrCreateWChild(doc, pr, 'keepLines');
    for (const spEl of spacers) {
      const spPr = getOrCreateWChild(doc, spEl, 'pPr', true);
      getOrCreateWChild(doc, spPr, 'keepNext');
    }
  };

  for (let idx = 0; idx < allParagraphs.length; idx++) {
    const p = allParagraphs[idx];
    // NEVER mutate paragraphs inside Word Shapes / DrawingML / VML Textboxes (e.g. Kerangka Pemikiran flowcharts or Cover frames)!
    if (isInsideTextbox(p)) {
      continue;
    }
    const inTable = isInsideTable(p);
    const text = getParagraphText(p);
    const trimmed = text.trim();
    const hasBreakNow = paragraphContainsPageOrSectionBreak(p);

    if (!trimmed) {
      if (!inTable && paragraphHasDrawing(p)) {
        // Only center pure inline cover logo images (NEVER alter anchored DrawingML textboxes/shapes!)
        if (!seenFirstMajorHeading) {
          const hasTextbox = p.getElementsByTagName('*').length > 0 &&
            Array.from(p.getElementsByTagName('*')).some(
              (n) => n.localName === 'txbxContent' || n.localName === 'anchor',
            );
          if (!hasTextbox) {
            const pPrDraw = getOrCreateWChild(doc, p, 'pPr', true);
            const jcDraw = getOrCreateWChild(doc, pPrDraw, 'jc');
            setWAttr(jcDraw, 'val', 'center');
            const indDraw = getDirectChildByLocalName(pPrDraw, 'ind');
            if (indDraw) clearAllIndents(indDraw);
          }
        }
        // Keep figure drawings attached to their Figure caption directly below
        const figSpacers = isFollowedByFigureCaption(p);
        if (figSpacers !== null) {
          ensureKeepWithNext(p, figSpacers);
        }
      }
      if (hasBreakNow) prevHadPageBreak = true;
      continue;
    }

    nonEmptyCount++;
    const beforeParagraphText = trimmed;
    const paraTags = new Set<DiffTag>();
    const paraFixDetails: string[] = [];

    const styleId = getParagraphStyleId(p);
    const existingPPr = getDirectChildByLocalName(p, 'pPr');
    const existingJc = existingPPr
      ? getWAttr(getDirectChildByLocalName(existingPPr, 'jc'), 'val')
      : null;
    const existingIndEl = existingPPr ? getDirectChildByLocalName(existingPPr, 'ind') : null;
    const existingLeftTwips = Number(getWAttr(existingIndEl, 'left') || 0);
    const existingHangingTwips = Number(getWAttr(existingIndEl, 'hanging') || 0);
    const normalizedStyleId = styleId.toLowerCase().replace(/\s+/g, '');
    const hasHeading1Style =
      normalizedStyleId.includes('heading1') ||
      normalizedStyleId === '1' ||
      normalizedStyleId === 'judul1' ||
      normalizedStyleId === 'judullevel1';
    const hasPageBreakBeforeAlready = Boolean(
      existingPPr && getDirectChildByLocalName(existingPPr, 'pageBreakBefore'),
    );
    const looksLikeTocEntry = !inTable && isTocLikeParagraph(p, styleId, trimmed);

    // Only strip PDF-converter glued page-number artifacts on PDF-converted .docx files
    const cleanedForHeading = pdfInfo.isPdfConverted ? cleanPdfHeadingArtifact(trimmed) : trimmed;

    let role = inTable
      ? 'body'
      : classifyParagraph(cleanedForHeading, styleId, inBibliography, idx, seenFirstMajorHeading);

    // Exit inToc automatically when encountering a real narrative paragraph or after a section/page break into non-TOC content!
    if (inToc && !inTable && !looksLikeTocEntry) {
      const isNarrativeBody =
        trimmed.length >= 130 && !/(?:\.{3,}|\t)\s*(?:[ivxlc]{1,6}|\d{1,4})\s*$/i.test(trimmed);
      const isSectionTransitionOutOfToc =
        (prevHadPageBreak || hasPageBreakBeforeAlready) &&
        !/^(daftar\s+(isi|tabel|gambar|lampiran)|table\s+of\s+contents|list\s+of\s+)/i.test(trimmed) &&
        !(isListParagraph(p) && /\d+\s*$/.test(trimmed));
      if (isNarrativeBody || isSectionTransitionOutOfToc) {
        inToc = false;
      }
    }

    // Protect TOC entries from ever being misclassified as real headings or body paragraphs!
    let preserveLayoutMode:
      | 'none'
      | 'toc'
      | 'approval'
      | 'signature'
      | 'signature_right'
      | 'meta_center'
      | 'meta_left'
      | 'meta_no_indent'
      | 'table_footnote'
      | 'code_block' = 'none';

    if (!inTable) {
      if (looksLikeTocEntry) {
        preserveLayoutMode = 'toc';
        role = 'body';
      } else if (
        inToc &&
        (role === 'front_back_heading' || role === 'chapter_heading') &&
        !hasHeading1Style &&
        !hasPageBreakBeforeAlready &&
        !prevHadPageBreak &&
        existingJc !== 'center'
      ) {
        // Plain-text TOC row (e.g. "ABSTRAK", "I PENDAHULUAN") inside Daftar Isi
        preserveLayoutMode = 'toc';
        role = 'body';
      } else if (
        inToc &&
        role !== 'front_back_heading' &&
        role !== 'chapter_heading'
      ) {
        preserveLayoutMode = 'toc';
      }
    }

    // Track section transitions on genuine major headings only
    if (preserveLayoutMode === 'none' && (role === 'front_back_heading' || role === 'chapter_heading')) {
      seenFirstMajorHeading = true;
      const isDaftarHeading = /^(DAFTAR\s+(ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES))$/i.test(
        trimmed,
      );
      inBibliography = /^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(trimmed);
      inToc = isDaftarHeading;
      inApproval = /^(LEMBAR|HALAMAN)\s+PENGESAHAN$/i.test(trimmed);
      inAppendix = /^(LAMPIRAN|APPENDICES)$/i.test(trimmed);
      inHighlights = /^(SOROTAN|HIGHLIGHTS)$/i.test(trimmed);
      inGraphicalAbstract = /^(ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY)$/i.test(
        trimmed,
      );
      inForeignAbstract =
        options.language === 'id'
          ? /^(ABSTRACT|SUMMARY)$/i.test(trimmed)
          : /^(ABSTRAK|RINGKASAN)$/i.test(trimmed);
      if (role === 'chapter_heading') {
        inToc = false;
        inApproval = false;
        inAppendix = false;
        inHighlights = false;
        inGraphicalAbstract = false;
        inForeignAbstract = false;
      }
      currentSectionContext =
        role === 'chapter_heading' && options.normalizeChapterHeadings
          ? normalizeChapterTitle2026(cleanedForHeading)
          : trimmed.slice(0, 65);
    } else if (!inTable && preserveLayoutMode === 'none') {
      // Detect standalone PDF page-number paragraphs (e.g. "2", "3", "iv") only on PDF-converted files
      if (pdfInfo.isPdfConverted && /^(?:[ivxlc]{1,5}|\d{1,3})$/i.test(trimmed)) {
        preserveLayoutMode = 'signature';
      } else if (
        // Detect Approval / Examiner section even without explicit "LEMBAR PENGESAHAN" title
        /^(tim\s+penguji|examiner\s+panel|penguji\s+luar\s+komisi|disetujui\s+oleh|approved\s+by|diketahui\s+oleh|acknowledged\s+by|judul\s+(skripsi|tesis|disertasi|proposal|tugas\s+akhir)\s*:)/i.test(
          trimmed,
        )
      ) {
        inApproval = true;
        inForeignAbstract = false;
        seenFirstMajorHeading = true;
        inToc = false;
      }

      if (preserveLayoutMode === 'none') {
        if (inApproval) {
          preserveLayoutMode = 'approval';
        } else if (role === 'body' && isCodeOrMathParagraph(p)) {
          preserveLayoutMode = 'code_block';
        } else if (role === 'body' && !inBibliography && isTableFootnoteParagraph(p, trimmed)) {
          preserveLayoutMode = 'table_footnote';
        } else if (/^(lampiran|appendix)\s+\d+/i.test(trimmed) && trimmed.length < 180) {
          preserveLayoutMode = 'meta_left';
        } else if (
          inAppendix &&
          trimmed.length < 180 &&
          (existingJc === 'center' || trimmed === trimmed.toUpperCase())
        ) {
          preserveLayoutMode = 'meta_center';
        } else if (
          /^©|hak\s+cipta\s+milik\s+ipb|hak\s+cipta\s+dilindungi|copyright\s+by\s+ipb|copyright\s+protected/i.test(
            trimmed,
          )
        ) {
          preserveLayoutMode = 'meta_center';
        } else if (/^(kata\s+kunci|keywords)\s*[:：]/i.test(trimmed)) {
          preserveLayoutMode = 'meta_left';
        } else if (
          /dibimbing\s+oleh|supervised\s+by/i.test(trimmed) &&
          trimmed.length < 360
        ) {
          preserveLayoutMode = 'meta_no_indent';
        } else if (
          seenFirstMajorHeading &&
          role !== 'cover_meta' &&
          ((existingLeftTwips >= 4500 && trimmed.length < 70 && !isListParagraph(p)) ||
            (existingJc === 'right' && trimmed.length < 90) ||
            /^(bogor,\s+[a-z]+\s+20\d\d|nim\s+[a-z]\d{6,})/i.test(trimmed))
        ) {
          // Right-aligned date/signature block (never on cover page!)
          preserveLayoutMode = existingLeftTwips >= 4500 ? 'signature_right' : 'signature';
        } else if (/^tanggal\s+(ujian|lulus|kolokium|pengesahan)\s*:/i.test(trimmed)) {
          preserveLayoutMode = 'signature';
        } else if (inHighlights || inGraphicalAbstract) {
          preserveLayoutMode = existingJc === 'center' ? 'meta_center' : 'meta_no_indent';
        }
      }
    }

    // Coalesce identical adjacent XML runs so Word's run-splitting never breaks regex fixes
    if (!inTable) {
      coalesceIdenticalAdjacentRuns(p);
    }

    const pPr = getOrCreateWChild(doc, p, 'pPr', true);
    let runs = getStyleableRuns(p);

    if (
      preserveLayoutMode === 'meta_left' &&
      options.sortKeywords !== false &&
      /^(kata\s+kunci|keywords)\s*[:：]/i.test(trimmed)
    ) {
      if (sortKeywordsInParagraph(p)) {
        changes.keywordsSorted++;
        paraTags.add('eyd');
        paraFixDetails.push('Urutkan Kata kunci / Keywords sesuai abjad (A–Z) per PPTA 2026');
      }
    }

    if (
      preserveLayoutMode === 'none' &&
      role === 'subheading' &&
      options.normalizeChapterHeadings &&
      !inTable
    ) {
      let subFixed = false;
      if (fixSubheadingNumberingPreservingRuns(p)) {
        subFixed = true;
        paraFixDetails.push('Hapus titik setelah nomor subbab/sub-subbab (mis. 1.1. → 1.1)');
      }
      if (stripTrailingPeriodPreservingRuns(p)) {
        subFixed = true;
        paraFixDetails.push('Hapus titik di akhir judul subbab/sub-subbab (Suplemen 1)');
      }
      if (subFixed) {
        changes.chaptersNormalized++;
        paraTags.add('chapter');
      }
    }

    if (
      preserveLayoutMode === 'none' &&
      role === 'chapter_heading' &&
      options.normalizeChapterHeadings &&
      !inTable
    ) {
      const normalized = normalizeChapterTitle2026(trimmed);
      if (normalized !== trimmed && runs.length > 0) {
        const firstT = getElementsByWName(runs[0], 't')[0];
        if (firstT) {
          firstT.textContent = normalized;
          for (let rIdx = 1; rIdx < runs.length; rIdx++) {
            getElementsByWName(runs[rIdx], 't').forEach((t) => (t.textContent = ''));
          }
          changes.chaptersNormalized++;
          paraTags.add('chapter');
          paraFixDetails.push('Normalisasi judul bab (hapus awalan BAB/CHAPTER & huruf kapital)');
        }
      }
    }

    if (
      preserveLayoutMode === 'none' &&
      (role === 'caption_table' || role === 'caption_figure') &&
      options.fixCaptions &&
      !inTable
    ) {
      const didFixCaption = fixCaptionPreservingRuns(p, role === 'caption_table');
      if (didFixCaption) {
        changes.captionsFixed++;
        paraTags.add('caption');
        paraFixDetails.push('Rapikan format caption (hapus titik setelah nomor / akhir judul tabel)');
      }
    }

    if (preserveLayoutMode === 'none' && role === 'bibliography' && options.fixBibliographySup9 !== false) {
      const tNodes = getEditableTextNodes(p);
      let bibFixCount = 0;
      for (const tNode of tNodes) {
        const val = tNode.textContent || '';
        if (!val) continue;
        const fixedBib = autoFixBibliographySupplement9(val);
        if (fixedBib.count > 0) {
          tNode.textContent = fixedBib.text;
          ensurePreserveSpace(tNode);
          changes.publishersAbbreviated += fixedBib.count;
          bibFixCount += fixedBib.count;
        }
      }
      if (bibFixCount > 0) {
        paraTags.add('citation');
        paraFixDetails.push(`${bibFixCount} penyingkatan penerbit / dkk.→et al. (Suplemen 8–9)`);
      }
      if (options.fixCitations) {
        const itCount = italicizeEtAlInParagraph(doc, p);
        if (itCount > 0) {
          changes.etAlItalicized += itCount;
          runs = getStyleableRuns(p);
        }
      }
    }

    if (preserveLayoutMode === 'none' && role === 'body' && !inBibliography) {
      const tNodes = getEditableTextNodes(p);
      const effectiveLang: DocumentLanguage = inForeignAbstract
        ? options.language === 'id'
          ? 'en'
          : 'id'
        : options.language;
      let paraCiteCount = 0;
      let paraSup4Count = 0;
      let paraEydCount = 0;
      let paraSpaceCount = 0;

      for (const tNode of tNodes) {
        let val = tNode.textContent || '';
        if (!val) continue;
        if (options.fixCitations) {
          const fixed = withProtectedSpans(val, (s) => autoFixCitationsInText(s, effectiveLang));
          if (fixed.count > 0) {
            val = fixed.text;
            changes.citationsFixed += fixed.count;
            paraCiteCount += fixed.count;
          }
        }
        if (options.fixSupplement4) {
          const fixed4 = withProtectedSpans(val, (s) => autoFixSupplement4InText(s, effectiveLang));
          if (fixed4.count > 0) {
            val = fixed4.text;
            changes.supplement4Fixed += fixed4.count;
            paraSup4Count += fixed4.count;
          }
        }
        if (options.fixEydTypo !== false && effectiveLang === 'id') {
          const fixedEyd = withProtectedSpans(val, (s) => autoFixEydInText(s));
          if (fixedEyd.count > 0) {
            val = fixedEyd.text;
            changes.eydFixed += fixedEyd.count;
            paraEydCount += fixedEyd.count;
          }
        }
        if (options.cleanDoubleSpaces) {
          const cleaned = withProtectedSpans(val, (s) => {
            const c = s.replace(/ {2,}/g, ' ');
            return { text: c, count: c !== s ? 1 : 0 };
          });
          if (cleaned.count > 0) {
            val = cleaned.text;
            changes.doubleSpacesCleaned++;
            paraSpaceCount++;
          }
        }
        tNode.textContent = val;
        ensurePreserveSpace(tNode);
      }

      // Auto-italicize "et al." in body runs per PPTA 2026 Supplement 7-8!
      if (options.fixCitations) {
        const itCount = italicizeEtAlInParagraph(doc, p);
        if (itCount > 0) {
          changes.etAlItalicized += itCount;
          runs = getStyleableRuns(p);
        }
      }

      if (paraCiteCount > 0) {
        paraTags.add('citation');
        paraFixDetails.push(`${paraCiteCount} perbaikan sitasi CSE 9th`);
      }
      if (paraSup4Count > 0) {
        paraTags.add('supplement4');
        paraFixDetails.push(`${paraSup4Count} perbaikan angka & satuan SI (Suplemen 4)`);
      }
      if (paraEydCount > 0) {
        paraTags.add('eyd');
        paraFixDetails.push(`${paraEydCount} kata tidak baku diperbaiki (EYD V)`);
      }
      if (paraSpaceCount > 0) {
        paraTags.add('spacing');
        paraFixDetails.push('Spasi ganda dibersihkan');
      }
    }

    const afterParagraphText = getParagraphText(p).trim();
    const hasTextChanged = afterParagraphText !== beforeParagraphText;

    // Inspect original visual font & size BEFORE applying PPTA formatting so Before/After preview
    // can also highlight font & layout fixes (e.g. Calibri -> Times New Roman on cover/headings/body).
    let origForeignFont: string | null = null;
    let origFirstSizePt: number | null = null;
    if (!inTable) {
      const styleKey = styleId.toLowerCase();
      const inheritedFont =
        origStyleDefaults.styleFontMap.get(styleKey) ||
        origStyleDefaults.styleFontMap.get(`${styleKey}char`) ||
        origStyleDefaults.defaultFont;
      const inheritedSize =
        origStyleDefaults.styleSizeMap.get(styleKey) ||
        origStyleDefaults.styleSizeMap.get(`${styleKey}char`) ||
        origStyleDefaults.defaultSizePt;
      for (const r of runs) {
        if (!getElementsByWName(r, 't').some((t) => (t.textContent || '').trim().length > 0)) {
          continue;
        }
        const rPrOrig = getDirectChildByLocalName(r, 'rPr');
        const rFontsOrig = rPrOrig ? getDirectChildByLocalName(rPrOrig, 'rFonts') : null;
        const fName =
          getWAttr(rFontsOrig, 'ascii') ||
          getWAttr(rFontsOrig, 'hAnsi') ||
          getWAttr(rFontsOrig, 'cs') ||
          inheritedFont;
        if (
          !origForeignFont &&
          fName &&
          !fName.toLowerCase().includes('times new roman') &&
          !fName.toLowerCase().includes('courier new') &&
          !fName.toLowerCase().includes('cambria math')
        ) {
          origForeignFont = fName;
        }
        if (origFirstSizePt === null) {
          const szOrig = rPrOrig ? getDirectChildByLocalName(rPrOrig, 'sz') : null;
          const szVal = getWAttr(szOrig, 'val');
          origFirstSizePt = szVal && Number(szVal) > 0 ? Number(szVal) / 2 : inheritedSize;
        }
      }
    }

    const recordParagraphDiff = (isPrioritySection: boolean) => {
      if (hasTextChanged) {
        textDiffs.push({
          id: `diff-p-${idx}`,
          paragraphIndex: idx + 1,
          sectionContext: currentSectionContext,
          roleLabel: roleToDisplayLabel(role, inTable),
          tags: Array.from(paraTags),
          before: beforeParagraphText,
          after: afterParagraphText,
          fixDetails: paraFixDetails,
        });
      } else if (paraFixDetails.length > 0 && trimmed.length >= 4) {
        if (isPrioritySection || formatOnlyDiffsCount < MAX_BODY_FORMAT_ONLY_DIFFS) {
          if (!isPrioritySection) formatOnlyDiffsCount++;
          textDiffs.push({
            id: `diff-p-${idx}`,
            paragraphIndex: idx + 1,
            sectionContext: currentSectionContext,
            roleLabel: roleToDisplayLabel(role, inTable),
            tags: Array.from(paraTags),
            before: beforeParagraphText,
            after: afterParagraphText,
            fixDetails: paraFixDetails,
          });
        }
      }
    };

    // Layout formatting matching official 2026 .dotx styles (while preserving TOC, Approval, Cover, & Lampiran!)
    if (inTable) {
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      // Keep 12 pt for approval signature layout tables and Lampiran questionnaires; apply 11 pt to main-body data tables
      const targetTablePt =
        inApproval || inAppendix ? PPTA_SPECS.font.bodyPt : PPTA_SPECS.font.tablePt;
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, targetTablePt)) changes.fontsStandardized++;
      }
      recordParagraphDiff(false);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (preserveLayoutMode === 'signature_right') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'right');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      clearAllIndents(ind);
      clampParagraphTabStops(pPr, printableWidthTwips);
      if (trimmed.length <= 160) {
        const tblCheck = isFollowedByTable(p);
        if (tblCheck.followed) {
          ensureKeepWithNext(p, tblCheck.spacerBlankParas);
        }
      }
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
      if (origForeignFont) {
        paraTags.add('format');
        paraFixDetails.push(`Font diubah dari ${origForeignFont} ke Times New Roman`);
      }
      recordParagraphDiff(true);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (preserveLayoutMode === 'toc' || preserveLayoutMode === 'approval' || preserveLayoutMode === 'signature') {
      let didSplitApprovalLine = false;
      if (preserveLayoutMode === 'approval' && pdfInfo.isPdfConverted) {
        didSplitApprovalLine = splitGluedApprovalLecturerLine(doc, p);
        if (didSplitApprovalLine) {
          runs = getStyleableRuns(p);
          paraTags.add('format');
          paraFixDetails.push('Baris jabatan & nama dosen dipisah rapi ke baris baru');
        }
      }
      // Clamp overflowing right tab stops (e.g. DAFTAR TABEL pos=8213 -> 7937) and,
      // on PDF-converted files, compensate artificial indents while keeping left >= hanging.
      compensatePdfPreservedIndents(
        pPr,
        pdfInfo,
        printableWidthTwips,
        preserveLayoutMode,
        didSplitApprovalLine,
      );
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
      if (origForeignFont) {
        paraTags.add('format');
        paraFixDetails.push(`Font diubah dari ${origForeignFont} ke Times New Roman`);
      }
      if (
        preserveLayoutMode === 'approval' &&
        origFirstSizePt !== null &&
        Math.abs(origFirstSizePt - PPTA_SPECS.font.bodyPt) >= 1
      ) {
        paraTags.add('format');
        paraFixDetails.push(`Ukuran huruf disesuaikan dari ${origFirstSizePt} pt ke 12 pt`);
      }
      recordParagraphDiff(preserveLayoutMode === 'approval' || didSplitApprovalLine);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (preserveLayoutMode === 'code_block') {
      // Preserve Courier New / Cambria Math code & equation blocks untouched
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      recordParagraphDiff(false);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (preserveLayoutMode === 'table_footnote') {
      // Official PPTA 2026 Suplemen 5: Table footnotes stay 10 pt, left-aligned, zero first-line indent!
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'left');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      clearAllIndents(ind);
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.footnotePt)) changes.fontsStandardized++;
      }
      recordParagraphDiff(false);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (preserveLayoutMode === 'meta_center' || preserveLayoutMode === 'meta_left' || preserveLayoutMode === 'meta_no_indent') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(
        jc,
        'val',
        preserveLayoutMode === 'meta_center'
          ? 'center'
          : preserveLayoutMode === 'meta_left'
            ? 'left'
            : 'both',
      );
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      // Preserve intentional hanging indent on Kata kunci / Keywords lines
      if (!(existingHangingTwips > 0 && /^(kata\s+kunci|keywords)\s*[:：]/i.test(trimmed))) {
        clearAllIndents(ind);
      }
      clampParagraphTabStops(pPr, printableWidthTwips);
      if (trimmed.length <= 160) {
        const tblCheck = isFollowedByTable(p);
        if (tblCheck.followed) {
          ensureKeepWithNext(p, tblCheck.spacerBlankParas);
        }
      }
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
      if (origForeignFont) {
        paraTags.add('format');
        paraFixDetails.push(`Font diubah dari ${origForeignFont} ke Times New Roman`);
      }
      recordParagraphDiff(true);
      changes.paragraphsFormatted++;
      prevHadPageBreak = hasBreakNow;
      continue;
    }

    if (role === 'chapter_heading' || role === 'front_back_heading') {
      const upperHeading = trimmed.toUpperCase();
      const isSecondaryDaftar = /^(DAFTAR\s+(TABEL|GAMBAR|LAMPIRAN)|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES))$/i.test(
        trimmed,
      );
      const isAbstractHeading = /^(ABSTRAK|ABSTRACT|RINGKASAN|SUMMARY)$/i.test(trimmed);
      const isPairedBilingualSecond =
        (upperHeading === 'ABSTRACT' && lastMajorHeadingUpper === 'ABSTRAK') ||
        (upperHeading === 'ABSTRAK' && lastMajorHeadingUpper === 'ABSTRACT') ||
        (upperHeading === 'HIGHLIGHTS' && lastMajorHeadingUpper === 'SOROTAN') ||
        (upperHeading === 'GRAPHICAL ABSTRACT' && lastMajorHeadingUpper === 'ABSTRAK GRAFIS');
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'center');
      // Only clear indents if NOT an auto-numbered chapter heading (<w:numPr> / Judul1),
      // otherwise <w:ind w:left="0"/> forces the Roman numeral "I" to the far left margin!
      if (!isListParagraph(p) && normalizedStyleId !== 'judul1') {
        const ind = getOrCreateWChild(doc, pPr, 'ind');
        clearAllIndents(ind);
      } else {
        const existingInd = getDirectChildByLocalName(pPr, 'ind');
        if (existingInd) pPr.removeChild(existingInd);
      }
      clampParagraphTabStops(pPr, printableWidthTwips);
      if (trimmed.length <= 160) {
        const tblCheck = isFollowedByTable(p);
        if (tblCheck.followed) {
          ensureKeepWithNext(p, tblCheck.spacerBlankParas);
        }
      }
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      // Paired ABSTRAK + ABSTRACT use compact 1-line spacing (after=240, before=120 on 2nd) so both fit cleanly on 1 page like official IPB .dotx!
      const headingBefore = isAbstractHeading
        ? isPairedBilingualSecond
          ? '120'
          : '0'
        : (isSecondaryDaftar && lastMajorWasDaftar) || isPairedBilingualSecond
          ? '360'
          : '0';
      const headingAfter = isAbstractHeading ? '240' : '480';
      setWAttr(sp, 'before', headingBefore);
      setWAttr(sp, 'after', headingAfter);
      // Only insert pageBreakBefore when NOT already preceded by a page/section break,
      // NOT in PDF-converted 1-section-per-page files, NOT splitting grouped DAFTAR TABEL/GAMBAR/LAMPIRAN,
      // and NOT splitting paired ABSTRAK+ABSTRACT or SOROTAN+HIGHLIGHTS!
      // Note: DAFTAR TABEL right after DAFTAR ISI DOES get pageBreakBefore!
      if (
        nonEmptyCount > 1 &&
        !prevHadPageBreak &&
        !hasPageBreakBeforeAlready &&
        !pdfInfo.isPdfConverted &&
        !(isSecondaryDaftar && lastMajorWasDaftar) &&
        !isPairedBilingualSecond
      ) {
        getOrCreateWChild(doc, pPr, 'pageBreakBefore');
      }
      lastMajorWasDaftar = isSecondaryDaftar;
      lastMajorHeadingUpper = upperHeading;
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.chapterHeadingPt, { bold: true })) {
          changes.fontsStandardized++;
        }
      }
    } else if (role === 'subheading') {
      lastMajorWasDaftar = false;
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'left');
      const isStyleNumberedSub =
        isListParagraph(p) ||
        normalizedStyleId === 'judul2' ||
        normalizedStyleId === 'judul3' ||
        normalizedStyleId.includes('heading2') ||
        normalizedStyleId.includes('heading3');
      if (isStyleNumberedSub) {
        // NEVER create an empty <w:ind/> on Word auto-numbered subheadings (it resets numbering indent to 0!)
        if (pdfInfo.isPdfConverted) {
          const ind = getOrCreateWChild(doc, pPr, 'ind');
          compensatePdfListIndents(pPr, ind, pdfInfo, 0);
        }
      } else {
        const ind = getOrCreateWChild(doc, pPr, 'ind');
        clearAllIndents(ind);
      }
      clampParagraphTabStops(pPr, printableWidthTwips);
      const isSubSub = isLevel3Subheading(p, styleId, trimmed);
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', String(spacingSpec.lineValue));
      setWAttr(sp, 'lineRule', 'auto');
      // Suplemen 1 PPTA 2026: Subbab 2 spasi atas (480) & 1 spasi bawah (240);
      // Sub-subbab 1.5 spasi atas (360) & 1 spasi bawah (240)
      setWAttr(sp, 'before', isSubSub ? '360' : '480');
      setWAttr(sp, 'after', '240');
      // Prevent orphaned subheadings stranded alone at the bottom of a page
      getOrCreateWChild(doc, pPr, 'keepNext');
      getOrCreateWChild(doc, pPr, 'keepLines');
      for (const r of runs) {
        // Suplemen 1 PPTA 2026: Subbab (level 2) Bold; Sub-subbab (level 3) NOT bold!
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt, { bold: !isSubSub })) {
          changes.fontsStandardized++;
        }
      }
    } else if (role === 'caption_table' || role === 'caption_figure') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'center'); // Official Suplemen 5: Table & Figure captions centered
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      clearAllIndents(ind);
      clampParagraphTabStops(pPr, printableWidthTwips);
      if (trimmed.length <= 160) {
        const tblCheck = isFollowedByTable(p);
        if (tblCheck.followed) {
          ensureKeepWithNext(p, tblCheck.spacerBlankParas);
        }
      }
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      // Suplemen 5: 2 spasi (480) to surrounding body text, 3 pt (60) to table/figure edge
      setWAttr(sp, 'before', role === 'caption_table' ? '480' : '60');
      setWAttr(sp, 'after', role === 'caption_table' ? '60' : '480');
      if (role === 'caption_table') {
        const tblCheck = isFollowedByTable(p);
        ensureKeepWithNext(p, tblCheck.spacerBlankParas);
      }
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
    } else if (role === 'bibliography') {
      lastMajorWasDaftar = false;
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'both');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      setWAttr(ind, 'left', String(PPTA_SPECS.indent.hangingBibTwips));
      setWAttr(ind, 'hanging', String(PPTA_SPECS.indent.hangingBibTwips));
      removeWAttr(ind, 'firstLine');
      removeWAttr(ind, 'right');
      removeWAttr(ind, 'end');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '80');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
    } else if (role === 'cover_meta') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'center');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      clearAllIndents(ind); // Clears leftover Word ruler left/right indents so "BOGOR 2026" never wraps vertically!
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.coverTitlePt)) changes.fontsStandardized++;
      }
    } else {
      lastMajorWasDaftar = false;
      const isList = isListParagraph(p);
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'both');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', String(spacingSpec.lineValue));
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      if (isList) {
        // NEVER create an empty <w:ind/> on native Word lists (empty <w:ind/> overrides numbering.xml indent to 0 and crashes "1." into text!)
        if (pdfInfo.isPdfConverted) {
          const ind = getOrCreateWChild(doc, pPr, 'ind');
          compensatePdfListIndents(pPr, ind, pdfInfo, 200);
        } else {
          const existingInd = getDirectChildByLocalName(pPr, 'ind');
          if (existingInd) {
            removeWAttr(existingInd, 'right');
            removeWAttr(existingInd, 'end');
          }
        }
      } else if (trimmed.length >= 40) {
        const ind = getOrCreateWChild(doc, pPr, 'ind');
        const prevLeft = Number(getWAttr(ind, 'left') || 0);
        const keepNestedLeft =
          !pdfInfo.isPdfConverted &&
          (/subsubab|nested/i.test(styleId) || (prevLeft >= 200 && prevLeft <= 650));
        setWAttr(ind, 'firstLine', String(PPTA_SPECS.indent.firstLineTwips));
        setWAttr(ind, 'left', keepNestedLeft ? String(prevLeft) : '0');
        removeWAttr(ind, 'hanging');
        removeWAttr(ind, 'right');
        removeWAttr(ind, 'end');
        removeWAttr(ind, 'start');
      } else {
        const existingInd = getDirectChildByLocalName(pPr, 'ind');
        if (existingInd) {
          removeWAttr(existingInd, 'right');
          removeWAttr(existingInd, 'end');
        }
      }
      clampParagraphTabStops(pPr, printableWidthTwips);
      // Keep short lead-in headings (e.g. "A. Identitas Responden", "Petunjuk Pengisian") attached to the table right below
      if (trimmed.length <= 160) {
        const tblCheck = isFollowedByTable(p);
        if (tblCheck.followed) {
          ensureKeepWithNext(p, tblCheck.spacerBlankParas);
        }
      }
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
    }

    if (origForeignFont) {
      paraTags.add('format');
      paraFixDetails.push(`Font diubah dari ${origForeignFont} ke Times New Roman`);
    }
    if (role === 'cover_meta') {
      if (existingJc && existingJc !== 'center') {
        paraTags.add('format');
        paraFixDetails.push('Perataan sampul diubah ke rata tengah');
      }
      if (existingLeftTwips >= 400) {
        paraTags.add('format');
        paraFixDetails.push('Indentasi sampul dibersihkan agar rapi di tengah');
      }
    } else if (role === 'chapter_heading' || role === 'front_back_heading') {
      if (existingJc && existingJc !== 'center') {
        paraTags.add('format');
        paraFixDetails.push('Judul bab diratakan ke tengah');
      }
      if (origFirstSizePt !== null && Math.abs(origFirstSizePt - PPTA_SPECS.font.chapterHeadingPt) >= 1) {
        paraTags.add('format');
        paraFixDetails.push(`Ukuran judul bab disesuaikan ke ${PPTA_SPECS.font.chapterHeadingPt} pt`);
      }
    } else if (role === 'body' && trimmed.length >= 40) {
      if (existingJc && existingJc !== 'both') {
        paraTags.add('format');
        paraFixDetails.push('Perataan paragraf diubah ke rata kanan-kiri');
      }
      if (origFirstSizePt !== null && Math.abs(origFirstSizePt - PPTA_SPECS.font.bodyPt) >= 1) {
        paraTags.add('format');
        paraFixDetails.push(`Ukuran huruf diubah dari ${origFirstSizePt} pt ke 12 pt`);
      }
    }

    recordParagraphDiff(
      role === 'cover_meta' ||
        role === 'chapter_heading' ||
        role === 'front_back_heading' ||
        role === 'caption_table' ||
        role === 'caption_figure',
    );

    changes.paragraphsFormatted++;
    prevHadPageBreak = hasBreakNow;
  }

  zip.file('word/document.xml', serializeXml(doc));

  const outArrayBuffer = await zip.generateAsync({
    type: 'arraybuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  const blob = new Blob([outArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });

  const baseName = (options.fileName || 'draft-tugas-akhir.docx').replace(/\.docx$/i, '');
  const outputFileName = `${baseName}_PPTA_IPB_2026.docx`;

  const afterReport = await checkDocxCompliance(outArrayBuffer, {
    fileName: outputFileName,
    templateId: options.templateId,
    language: options.language,
    spacingMode: options.spacingMode,
    marginMode: options.marginMode,
  });

  const diff = buildLayoutAndCheckDiffs(
    beforeReport,
    afterReport,
    changes,
    spacingSpec.multiplier,
    textDiffs,
  );
  if (pdfInfo.isPdfConverted) {
    diff.isPdfConvertedDocx = true;
    diff.pdfConvertedSectionsCount = pdfInfo.sectionsCount;
  }

  return {
    blob,
    outputFileName,
    changes,
    beforeReport,
    afterReport,
    diff,
  };
}
