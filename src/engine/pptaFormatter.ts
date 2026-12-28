import JSZip from 'jszip';
import {
  AlignmentType,
  Document,
  Footer,
  Header,
  HeadingLevel,
  Packer,
  PageNumber,
  Paragraph,
  TextRun,
} from 'docx';
import { CheckStatus, ComplianceReport, EYD_REPLACEMENTS, checkDocxCompliance } from './pptaChecker';
import {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  PPTA_SPECS,
  SUPPLEMENT_9_PUBLISHERS,
  SpacingMode,
  cmToTwips,
  ptToHalfPoints,
  sortKeywordsAlphabetically,
} from './pptaRules';
import {
  clampParagraphTabStops,
  cleanPdfHeadingArtifact,
  compensatePdfListIndents,
  compensatePdfPreservedIndents,
  detectPdfConvertedDocx,
  normalizeTablesToPrintableWidth,
  repairOrphanedMultilevelNumbering,
  splitGluedApprovalLecturerLine,
} from './pdfDocxSanitizer';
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
  isLevel3Subheading,
  isListParagraph,
  parseXml,
  removeWAttr,
  serializeXml,
  setWAttr,
} from './xmlUtils';

export interface FormatterOptions {
  fileName?: string;
  templateId: DocumentTemplateId;
  language: DocumentLanguage;
  spacingMode: SpacingMode;
  marginMode: MarginMode;
  fixCitations: boolean;
  fixSupplement4: boolean;
  fixEydTypo?: boolean;
  normalizeChapterHeadings: boolean;
  fixCaptions: boolean;
  cleanDoubleSpaces: boolean;
  formatOpenTables?: boolean;
  fixBibliographySup9?: boolean;
  sortKeywords?: boolean;
}

export interface FormatChangeSummary {
  sectionsFixed: number;
  fontsStandardized: number;
  paragraphsFormatted: number;
  chaptersNormalized: number;
  citationsFixed: number;
  supplement4Fixed: number;
  eydFixed: number;
  captionsFixed: number;
  doubleSpacesCleaned: number;
  etAlItalicized: number;
  tablesFormattedOpen: number;
  publishersAbbreviated: number;
  keywordsSorted: number;
  stylesUpdated: boolean;
}

export type DiffTag =
  | 'chapter'
  | 'citation'
  | 'supplement4'
  | 'eyd'
  | 'caption'
  | 'spacing'
  | 'format';

export interface ParagraphTextDiff {
  id: string;
  paragraphIndex: number;
  sectionContext: string;
  roleLabel: string;
  tags: DiffTag[];
  before: string;
  after: string;
  fixDetails: string[];
}

export interface LayoutPropertyDiff {
  id: string;
  label: string;
  before: string;
  after: string;
  changed: boolean;
}

export interface CheckStatusDiff {
  id: string;
  category: string;
  title: string;
  beforeStatus: CheckStatus;
  afterStatus: CheckStatus;
  beforeActual: string;
  afterActual: string;
  autoFixable: boolean;
  recommendation: string;
}

export interface FormatDiffReport {
  textDiffs: ParagraphTextDiff[];
  layoutDiffs: LayoutPropertyDiff[];
  checkDiffs: CheckStatusDiff[];
  improvedChecksCount: number;
  remainingManualCount: number;
  isPdfConvertedDocx?: boolean;
  pdfConvertedSectionsCount?: number;
}

export interface FormatResult {
  blob: Blob;
  outputFileName: string;
  changes: FormatChangeSummary;
  beforeReport?: ComplianceReport;
  afterReport: ComplianceReport;
  diff: FormatDiffReport;
}

const STATUS_RANK: Record<CheckStatus, number> = {
  fail: 0,
  warning: 1,
  pass: 2,
};

function roleToDisplayLabel(role: string, inTable: boolean): string {
  if (inTable) return 'Sel Tabel';
  switch (role) {
    case 'chapter_heading':
      return 'Judul Bab';
    case 'front_back_heading':
      return 'Judul Bagian';
    case 'subheading':
      return 'Subbab';
    case 'caption_table':
      return 'Caption Tabel';
    case 'caption_figure':
      return 'Caption Gambar';
    case 'bibliography':
      return 'Daftar Pustaka';
    case 'cover_meta':
      return 'Sampul / Awal';
    default:
      return 'Paragraf Isi';
  }
}

function buildLayoutAndCheckDiffs(
  beforeReport: ComplianceReport | undefined,
  afterReport: ComplianceReport,
  changes: FormatChangeSummary,
  spacingMultiplier: number,
  textDiffs: ParagraphTextDiff[],
): FormatDiffReport {
  const layoutDiffs: LayoutPropertyDiff[] = [];

  if (beforeReport) {
    const bStats = beforeReport.stats;
    const aStats = afterReport.stats;

    layoutDiffs.push({
      id: 'paper',
      label: 'Ukuran Kertas',
      before: bStats.detectedPaper,
      after: aStats.detectedPaper,
      changed: bStats.detectedPaper !== aStats.detectedPaper,
    });

    const bMargin = `${bStats.detectedMargins} • ${bStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`;
    const aMargin = `${aStats.detectedMargins} • ${aStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`;
    layoutDiffs.push({
      id: 'margins',
      label: 'Margin & Mode Bolak-Balik',
      before: bMargin,
      after: aMargin,
      changed: bMargin !== aMargin,
    });

    const bFonts = bStats.detectedFonts.join(', ') || '-';
    const aFonts = aStats.detectedFonts.join(', ') || '-';
    layoutDiffs.push({
      id: 'fonts',
      label: 'Jenis Huruf (Font)',
      before: bFonts,
      after: aFonts,
      changed: bFonts !== aFonts || changes.fontsStandardized > 0,
    });

    layoutDiffs.push({
      id: 'font-size',
      label: 'Ukuran Huruf Badan Teks',
      before: bStats.detectedBodySizePt,
      after: aStats.detectedBodySizePt,
      changed: bStats.detectedBodySizePt !== aStats.detectedBodySizePt,
    });

    layoutDiffs.push({
      id: 'spacing',
      label: 'Jarak Baris (Spasi)',
      before: bStats.detectedSpacing,
      after: aStats.detectedSpacing,
      changed: bStats.detectedSpacing !== aStats.detectedSpacing,
    });

    const bIndent = beforeReport.checks.find((c) => c.id === 'paragraph-indent-justify')?.actual || '-';
    const aIndent = afterReport.checks.find((c) => c.id === 'paragraph-indent-justify')?.actual || '-';
    layoutDiffs.push({
      id: 'indent-justify',
      label: 'Perataan & Indentasi 1 cm',
      before: bIndent,
      after: aIndent,
      changed: bIndent !== aIndent,
    });

    if (changes.stylesUpdated) {
      layoutDiffs.push({
        id: 'styles-xml',
        label: 'Gaya Dasar Dokumen Word',
        before: 'Definisi bawaan dokumen asal',
        after: `Normal 12 pt Times New Roman, Heading1 14 pt, Spasi ${spacingMultiplier}`,
        changed: true,
      });
    }
  } else {
    const aStats = afterReport.stats;
    layoutDiffs.push(
      {
        id: 'paper',
        label: 'Ukuran Kertas',
        before: 'Teks mentah (tanpa tata letak)',
        after: aStats.detectedPaper,
        changed: true,
      },
      {
        id: 'margins',
        label: 'Margin & Mode Bolak-Balik',
        before: 'Belum diatur',
        after: `${aStats.detectedMargins} • ${aStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`,
        changed: true,
      },
      {
        id: 'typography',
        label: 'Tipografi & Spasi',
        before: 'Plain Text / Markdown',
        after: `Times New Roman ${aStats.detectedBodySizePt} • ${aStats.detectedSpacing} • Justify + Indent 1 cm`,
        changed: true,
      },
    );
  }

  const checkDiffs: CheckStatusDiff[] = [];
  let improvedChecksCount = 0;
  let remainingManualCount = 0;

  if (beforeReport) {
    const beforeMap = new Map(beforeReport.checks.map((c) => [c.id, c]));
    for (const afterCheck of afterReport.checks) {
      const beforeCheck = beforeMap.get(afterCheck.id);
      const bStatus: CheckStatus = beforeCheck ? beforeCheck.status : 'fail';
      const aStatus: CheckStatus = afterCheck.status;
      if (STATUS_RANK[aStatus] > STATUS_RANK[bStatus]) {
        improvedChecksCount++;
      }
      if (aStatus !== 'pass') {
        remainingManualCount++;
      }
      checkDiffs.push({
        id: afterCheck.id,
        category: afterCheck.category,
        title: afterCheck.title,
        beforeStatus: bStatus,
        afterStatus: aStatus,
        beforeActual: beforeCheck?.actual || '-',
        afterActual: afterCheck.actual,
        autoFixable: afterCheck.autoFixable,
        recommendation: afterCheck.recommendation,
      });
    }
  } else {
    for (const afterCheck of afterReport.checks) {
      if (afterCheck.status !== 'pass') remainingManualCount++;
      checkDiffs.push({
        id: afterCheck.id,
        category: afterCheck.category,
        title: afterCheck.title,
        beforeStatus: 'fail',
        afterStatus: afterCheck.status,
        beforeActual: 'Teks mentah',
        afterActual: afterCheck.actual,
        autoFixable: afterCheck.autoFixable,
        recommendation: afterCheck.recommendation,
      });
    }
  }

  return {
    textDiffs,
    layoutDiffs,
    checkDiffs,
    improvedChecksCount,
    remainingManualCount,
  };
}

export function normalizeChapterTitle2026(text: string): string {
  const trimmed = text.trim();
  const match = trimmed.match(/^(?:(?:BAB|CHAPTER)\s+)?([IVX]{1,4})[\.\s]+(.+)$/i);
  if (match) {
    return `${match[1].toUpperCase()} ${match[2].trim().toUpperCase()}`;
  }
  return trimmed.toUpperCase();
}

export function autoFixCitationsInText(
  text: string,
  lang: DocumentLanguage = 'id',
): { text: string; count: number } {
  let count = 0;
  let result = text;
  const conj = lang === 'id' ? 'dan' : 'and';

  // 1. Replace "dkk." or "dkk" before year with "et al."
  result = result.replace(/\b([A-Z][A-Za-zÀ-ÿ]+)\s+dkk\.?(?=\s*[,(\s]*(?:19|20)\d{2})/g, (_m, name) => {
    count++;
    return `${name} et al.`;
  });

  // 2. Ensure "et al" followed by year/comma has a period -> "et al."
  result = result.replace(/\bet\s+al(?=\s*[,]?\s*(?:19|20)\d{2})/g, () => {
    count++;
    return 'et al.';
  });

  // 3. Inside parentheses, replace "&" between author names with "dan" / "and"
  result = result.replace(
    /\(([A-Z][A-Za-zÀ-ÿ]+)\s*&\s*([A-Z][A-Za-zÀ-ÿ]+)(,?\s*(?:19|20)\d{2}[a-z]?)\)/g,
    (_m, a1, a2, rest) => {
      count++;
      return `(${a1} ${conj} ${a2}${rest})`;
    },
  );

  // 4. Remove comma between author/et al. and year inside parenthetical citations: (Wijaya, 2024) -> (Wijaya 2024)
  result = result.replace(
    /\(([A-Z][A-Za-zÀ-ÿ\s.\-]+?),\s*((?:19|20)\d{2}[a-z]?)\)/g,
    (_m, authors, year) => {
      count++;
      return `(${authors.trim()} ${year})`;
    },
  );

  return { text: result, count };
}

/**
 * Automatically fixes common Supplement 4 errors (SI unit spacing, °C, ke-N, 2000-an, 4-digit dot for ID).
 */
export function autoFixSupplement4InText(
  text: string,
  lang: DocumentLanguage = 'id',
): { text: string; count: number } {
  let count = 0;
  let result = text;

  // 1. Insert space between number and SI unit: 100N -> 100 N, 50Hz -> 50 Hz, 25kg -> 25 kg
  result = result.replace(
    /\b(\d+(?:[.,]\d+)?)(kg|mg|ug|µg|cm|mm|km|nm|µm|mL|dL|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|mol|mmol|kJ|MJ|kcal|mV|kV|mW|kW|MW|kN|dB|rpm|dpi|[NWVJ])\b/g,
    (_m, num, unit) => {
      count++;
      return `${num} ${unit}`;
    },
  );

  // 1b. Decimal series separated by comma -> semicolon: "3,4, 0,5, 4,5" -> "3,4; 0,5; 4,5"
  if (lang === 'id') {
    while (/\b(\d+,\d+),\s*(?=\d+,\d+)/.test(result)) {
      result = result.replace(/\b(\d+,\d+),\s*(?=\d+,\d+)/g, (_m, dec) => {
        count++;
        return `${dec}; `;
      });
    }
  }

  // 2. Normalize Celsius: 20oC, 20° C, 20 ° C, 20°C -> 20 °C
  result = result.replace(/\b(\d+(?:[.,]\d+)?)(?:\s?oC|°\s+C|\s+°\s+C|°C)\b/g, (m, num) => {
    const fixed = `${num} °C`;
    if (m !== fixed) count++;
    return fixed;
  });

  // 3. Ordinal hyphen: "bab ke 4" -> "bab ke-4"
  result = result.replace(/\b(bab|abad|tahap|hari|bulan|tahun|tingkat)\s+ke\s+(\d+)\b/gi, (_m, w, n) => {
    count++;
    return `${w} ke-${n}`;
  });

  // 4. Decade hyphen: "tahun 2000an" -> "tahun 2000-an"
  result = result.replace(/\b(tahun\s+(?:19|20)\d{2})an\b/gi, (_m, prefix) => {
    count++;
    return `${prefix}-an`;
  });

  // 5. Four-digit number with dot in Indonesian prose only: "3.764" -> "3764"
  // Skip in English where "1.250" is a 3-decimal number, not a thousand separator!
  if (lang === 'id') {
    result = result.replace(/(^|\s)([1-9])\.(\d{3})(?=\s|[.,;)]|$)/g, (_m, lead, d1, d3) => {
      count++;
      return `${lead}${d1}${d3}`;
    });
  }

  // 6. Enzyme nomenclature (Suplemen 4): "E.C. 1.14.13.1" or "EC1.14.13.1" -> "EC 1.14.13.1"
  result = result.replace(/\b(?:E\.C\.\s*|EC)(\d+\.\d+\.\d+\.\d+)\b/g, (m, code) => {
    const fixed = `EC ${code}`;
    if (m !== fixed) count++;
    return fixed;
  });

  // 7. Forbidden compound units (Tabel 5 Suplemen 4): J/mol/K -> J mol⁻¹ K⁻¹, Js-1 -> J s⁻¹
  result = result.replace(/\bJ\/mol\/K\b/g, () => {
    count++;
    return 'J mol⁻¹ K⁻¹';
  });
  result = result.replace(/\bJs-1\b/g, () => {
    count++;
    return 'J s⁻¹';
  });

  // 8. Remove stray space after ± before number: "± 2" -> "±2"
  result = result.replace(/±\s+(\d)/g, (_m, digit) => {
    count++;
    return `±${digit}`;
  });

  // 9. Statistical operator spacing: "p<0,05" -> "p < 0,05", "n=60" -> "n = 60"
  result = result.replace(/\b([pPrRnN])([<>≤≥=])(\d+(?:[.,]\d+)?)\b/g, (_m, sym, op, num) => {
    count++;
    return `${sym} ${op} ${num}`;
  });

  return { text: result, count };
}

/**
 * Abbreviates full publisher names in Daftar Pustaka according to official Supplement 9
 * and replaces Indonesian "dkk." with "et al." in bibliography entries.
 */
export function autoFixBibliographySupplement9(text: string): { text: string; count: number } {
  let count = 0;
  let result = text;

  // Replace "dkk." -> "et al." in bibliography
  result = result.replace(/\bdkk\.?(?=\s*[\.,]?\s*(?:19|20)\d{2})/gi, () => {
    count++;
    return 'et al.';
  });

  // Replace official Supplement 9 publisher full names (longest first to prevent partial match)
  const sortedPublishers = [...SUPPLEMENT_9_PUBLISHERS].sort(
    (a, b) => b.full.length - a.full.length,
  );
  for (const pub of sortedPublishers) {
    if (pub.full.toLowerCase() === pub.abbr.toLowerCase()) continue;
    const escaped = pub.full.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`\\b${escaped}\\b`, 'gi');
    if (re.test(result)) {
      result = result.replace(re, () => {
        count++;
        return pub.abbr;
      });
    }
  }

  return { text: result, count };
}

/**
 * Automatically replaces unambiguous non-standard academic Indonesian words per EYD V / KBBI.
 */
export function autoFixEydInText(text: string): { text: string; count: number } {
  let count = 0;
  let result = text;
  for (const [re, replacement] of EYD_REPLACEMENTS) {
    result = result.replace(re, (match) => {
      count++;
      // Preserve initial capitalization
      if (match[0] === match[0].toUpperCase()) {
        return replacement[0].toUpperCase() + replacement.slice(1);
      }
      return replacement;
    });
  }
  return { text: result, count };
}

function setRunFontAndSize(
  doc: globalThis.Document,
  r: Element,
  sizePt: number,
  options?: { bold?: boolean; forceBlack?: boolean },
): boolean {
  const rPr = getOrCreateWChild(doc, r, 'rPr', true);
  const rFonts = getOrCreateWChild(doc, rPr, 'rFonts');
  const prevFont = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || '';
  if (prevFont.toLowerCase().includes('courier new') || prevFont.toLowerCase().includes('cambria math')) {
    return false; // Preserve allowed monospace/math fonts per Suplemen 1 PPTA 2026
  }
  const fontChanged = prevFont.toLowerCase() !== 'times new roman';

  setWAttr(rFonts, 'ascii', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'hAnsi', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'cs', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'eastAsia', PPTA_SPECS.font.primary);
  removeWAttr(rFonts, 'asciiTheme');
  removeWAttr(rFonts, 'hAnsiTheme');
  removeWAttr(rFonts, 'cstheme');
  removeWAttr(rFonts, 'eastAsiaTheme');

  const hp = String(ptToHalfPoints(sizePt));
  const sz = getOrCreateWChild(doc, rPr, 'sz');
  setWAttr(sz, 'val', hp);
  const szCs = getOrCreateWChild(doc, rPr, 'szCs');
  setWAttr(szCs, 'val', hp);

  if (options?.bold === true) {
    const b = getOrCreateWChild(doc, rPr, 'b');
    removeWAttr(b, 'val');
    const bCs = getOrCreateWChild(doc, rPr, 'bCs');
    removeWAttr(bCs, 'val');
  } else if (options?.bold === false) {
    const existingB = getDirectChildByLocalName(rPr, 'b');
    if (existingB) rPr.removeChild(existingB);
  }

  if (options?.forceBlack !== false) {
    const color = getOrCreateWChild(doc, rPr, 'color');
    setWAttr(color, 'val', '000000');
    removeWAttr(color, 'themeColor');
  }

  return fontChanged;
}

function ensurePreserveSpace(tNode: Element): void {
  const txt = tNode.textContent || '';
  if (/^\s|\s$/.test(txt)) {
    tNode.setAttribute('xml:space', 'preserve');
  }
}

function getRunVisualSignature(r: Element): string | null {
  // Only coalesce plain text runs (no drawings, tabs, breaks, fields, symbols, footnotes)
  for (let i = 0; i < r.childNodes.length; i++) {
    const child = r.childNodes[i];
    if (child.nodeType !== 1) continue;
    const ln = (child as Element).localName;
    if (ln !== 'rPr' && ln !== 't') return null;
  }
  const rPr = getDirectChildByLocalName(r, 'rPr');
  if (!rPr) return 'plain';
  const isFlagOn = (name: string) => {
    const el = getDirectChildByLocalName(rPr, name);
    if (!el) return '0';
    const val = getWAttr(el, 'val');
    return val === '0' || val === 'false' ? '0' : '1';
  };
  const va = getWAttr(getDirectChildByLocalName(rPr, 'vertAlign'), 'val') || '';
  const u = getWAttr(getDirectChildByLocalName(rPr, 'u'), 'val') || '';
  const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
  const font = (getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || '').toLowerCase();
  const sz = getWAttr(getDirectChildByLocalName(rPr, 'sz'), 'val') || '';
  return `b:${isFlagOn('b')}|i:${isFlagOn('i')}|va:${va}|u:${u}|f:${font}|sz:${sz}`;
}

/**
 * Safely merges adjacent sibling <w:r> elements with identical visual formatting
 * so Word's XML run-splitting (w:rsidR / proofErr) never breaks citation, SI, or EYD regex fixes,
 * while strictly preserving italic species names, superscripts, subscripts, tabs, and drawings!
 */
function coalesceIdenticalAdjacentRuns(p: Element): void {
  // Strip spellcheck markers (<w:proofErr>) between runs so adjacent identical runs meet cleanly
  const toRemove: ChildNode[] = [];
  for (let i = 0; i < p.childNodes.length; i++) {
    const node = p.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === 'proofErr') {
      toRemove.push(node);
    }
  }
  for (const n of toRemove) p.removeChild(n);

  let prevRun: Element | null = null;
  let prevSig: string | null = null;
  const children = Array.from(p.childNodes);

  for (const node of children) {
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.localName !== 'r') {
      prevRun = null;
      prevSig = null;
      continue;
    }
    const sig = getRunVisualSignature(el);
    if (sig && prevRun && prevSig === sig) {
      const prevT = getElementsByWName(prevRun, 't')[0];
      const curTs = getElementsByWName(el, 't');
      if (prevT && curTs.length > 0) {
        prevT.textContent = (prevT.textContent || '') + curTs.map((t) => t.textContent || '').join('');
        ensurePreserveSpace(prevT);
        p.removeChild(el);
        continue;
      }
    }
    prevRun = sig ? el : null;
    prevSig = sig;
  }
}

/**
 * Splits any non-italic plain text run containing "et al." so that "et al." is properly
 * formatted in italic (<w:i/>) per IPB PPTA 2026 Supplement 7–8!
 */
function italicizeEtAlInParagraph(doc: globalThis.Document, p: Element): number {
  let fixedCount = 0;
  const children = Array.from(p.childNodes);

  for (const node of children) {
    if (node.nodeType !== 1) continue;
    const r = node as Element;
    if (r.localName !== 'r') continue;
    const sig = getRunVisualSignature(r);
    if (!sig) continue;
    const rPr = getDirectChildByLocalName(r, 'rPr');
    const existingI = rPr ? getDirectChildByLocalName(rPr, 'i') : null;
    const alreadyItalic = Boolean(
      existingI && getWAttr(existingI, 'val') !== '0' && getWAttr(existingI, 'val') !== 'false',
    );
    if (alreadyItalic) continue;

    const tNodes = getElementsByWName(r, 't');
    const fullText = tNodes.map((t) => t.textContent || '').join('');
    if (!/\bet\s+al\./i.test(fullText)) continue;

    const parts = fullText.split(/(\bet\s+al\.)/gi);
    if (parts.length <= 1) continue;

    for (const part of parts) {
      if (!part) continue;
      const newRun = doc.createElementNS(W_NS, 'w:r');
      const newRPr = rPr ? (rPr.cloneNode(true) as Element) : doc.createElementNS(W_NS, 'w:rPr');
      if (/^et\s+al\.$/i.test(part)) {
        const iEl = getOrCreateWChild(doc, newRPr, 'i');
        removeWAttr(iEl, 'val');
        const iCsEl = getOrCreateWChild(doc, newRPr, 'iCs');
        removeWAttr(iCsEl, 'val');
        fixedCount++;
      }
      newRun.appendChild(newRPr);
      const newT = doc.createElementNS(W_NS, 'w:t');
      newT.textContent = /^et\s+al\.$/i.test(part) ? 'et al.' : part;
      ensurePreserveSpace(newT);
      newRun.appendChild(newT);
      p.insertBefore(newRun, r);
    }
    p.removeChild(r);
  }

  return fixedCount;
}

/**
 * Sorts "Kata kunci: ..." / "Keywords: ..." alphabetically (A-Z) per PPTA 2026 without
 * destroying bold prefix runs.
 */
function sortKeywordsInParagraph(p: Element): boolean {
  const fullText = getParagraphText(p);
  const match = fullText.match(/^(\s*(?:Kata\s+kunci|Keywords)\s*[:：]\s*)(.+)$/i);
  if (!match) return false;
  const prefix = match[1];
  const rawList = match[2].trim();
  const hasTrailingDot = /\.$/.test(rawList);
  const cleanRaw = rawList.replace(/\.$/, '').trim();
  const originalItems = cleanRaw
    .split(/[,;]/)
    .map((k) => k.trim())
    .filter(Boolean);
  if (originalItems.length < 2) return false;

  const sortedItems = sortKeywordsAlphabetically(cleanRaw);
  const isSame = originalItems.every((item, idx) => item === sortedItems[idx]);
  if (isSame) return false;

  const separator = cleanRaw.includes(';') ? '; ' : ', ';
  const newValue = sortedItems.join(separator) + (hasTrailingDot ? '.' : '');
  const tNodes = getElementsByWName(p, 't');
  if (tNodes.length === 0) return false;

  // Find the tNode where the colon ends and replace only the keyword list text
  let offset = 0;
  let replaced = false;
  for (const tNode of tNodes) {
    const val = tNode.textContent || '';
    const end = offset + val.length;
    if (!replaced && end >= prefix.length) {
      const localCut = Math.max(0, prefix.length - offset);
      tNode.textContent = val.slice(0, localCut) + newValue;
      ensurePreserveSpace(tNode);
      replaced = true;
    } else if (replaced) {
      tNode.textContent = '';
    }
    offset = end;
  }
  return replaced;
}

/**
 * Converts data tables to official PPTA 2026 Open Three-Line Tables (Suplemen 5):
 * removes all vertical borders, keeps horizontal top / header-bottom / table-bottom lines,
 * sets repeat header row (<w:tblHeader/>) & <w:cantSplit/>, and applies 3 pt top/bottom cell padding.
 * Borderless signature/approval layout tables are preserved untouched.
 */
function formatOpenTablesSupplement5(doc: globalThis.Document): number {
  let formattedCount = 0;
  const allTables = getElementsByWName(doc, 'tbl');

  for (const tbl of allTables) {
    const rows = getElementsByWName(tbl, 'tr').filter((tr) => tr.parentNode === tbl);
    if (rows.length < 2) continue;

    // Skip signature / approval layout tables (borderless or containing Pembimbing/NIP/______)
    const tblText = getElementsByWName(tbl, 't')
      .map((t) => t.textContent || '')
      .join(' ');
    if (/pembimbing\s*[12]|ketua\s+program\s+studi|ketua\s+departemen|wakil\s+dekan|dekan\s+fakultas|_____/i.test(tblText)) {
      continue;
    }

    const tblPr = getOrCreateWChild(doc, tbl, 'tblPr', true);
    const existingBorders = getDirectChildByLocalName(tblPr, 'tblBorders');
    if (existingBorders) {
      const topVal = getWAttr(getDirectChildByLocalName(existingBorders, 'top'), 'val');
      const bottomVal = getWAttr(getDirectChildByLocalName(existingBorders, 'bottom'), 'val');
      const insideHVal = getWAttr(getDirectChildByLocalName(existingBorders, 'insideH'), 'val');
      if (topVal === 'none' && bottomVal === 'none' && (!insideHVal || insideHVal === 'none')) {
        continue; // Intentionally borderless layout table
      }
    }

    // Apply Suplemen 5 open three-line table borders
    const tblBorders = getOrCreateWChild(doc, tblPr, 'tblBorders');
    const setBorder = (parent: Element, side: string, val: string, sz: string, color: string) => {
      const el = getOrCreateWChild(doc, parent, side);
      setWAttr(el, 'val', val);
      setWAttr(el, 'sz', sz);
      setWAttr(el, 'space', '0');
      setWAttr(el, 'color', color);
    };
    setBorder(tblBorders, 'top', 'single', '4', '000000');
    setBorder(tblBorders, 'bottom', 'single', '4', '000000');
    setBorder(tblBorders, 'left', 'none', '0', 'auto');
    setBorder(tblBorders, 'right', 'none', '0', 'auto');
    setBorder(tblBorders, 'insideV', 'none', '0', 'auto');
    setBorder(tblBorders, 'insideH', 'none', '0', 'auto');

    // Suplemen 5 padding: 3 pt (60 twips) top & bottom
    const tblCellMar = getOrCreateWChild(doc, tblPr, 'tblCellMar');
    for (const [side, w] of [
      ['top', '60'],
      ['bottom', '60'],
      ['left', '90'],
      ['right', '90'],
    ]) {
      const mEl = getOrCreateWChild(doc, tblCellMar, side);
      setWAttr(mEl, 'w', w);
      setWAttr(mEl, 'type', 'dxa');
    }

    // Header row repeat + bottom rule; strip vertical cell-level borders on all rows
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tr = rows[rIdx];
      const trPr = getOrCreateWChild(doc, tr, 'trPr', true);
      getOrCreateWChild(doc, trPr, 'cantSplit');
      if (rIdx === 0) {
        getOrCreateWChild(doc, trPr, 'tblHeader');
      }

      const cells = getElementsByWName(tr, 'tc').filter((tc) => tc.parentNode === tr);
      for (const tc of cells) {
        const tcPr = getOrCreateWChild(doc, tc, 'tcPr', true);
        const tcBorders = getOrCreateWChild(doc, tcPr, 'tcBorders');
        setBorder(tcBorders, 'left', 'none', '0', 'auto');
        setBorder(tcBorders, 'right', 'none', '0', 'auto');
        if (rIdx === 0) {
          setBorder(tcBorders, 'top', 'single', '4', '000000');
          setBorder(tcBorders, 'bottom', 'single', '4', '000000');
        } else if (rIdx === rows.length - 1) {
          setBorder(tcBorders, 'top', 'none', '0', 'auto');
          setBorder(tcBorders, 'bottom', 'single', '4', '000000');
        } else {
          setBorder(tcBorders, 'top', 'none', '0', 'auto');
          setBorder(tcBorders, 'bottom', 'none', '0', 'auto');
        }
      }
    }

    formattedCount++;
  }

  return formattedCount;
}

/**
 * Removes trailing dot/colon right after a subheading number ("1.1. Latar Belakang" -> "1.1 Latar Belakang",
 * "2.1.1: Analisis" -> "2.1.1 Analisis") while preserving inline formatting runs.
 */
function fixSubheadingNumberingPreservingRuns(p: Element): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  if (tNodes.length === 0) return false;
  const fullText = tNodes.map((t) => t.textContent || '').join('');
  const m = fullText.match(/^(\s*\d+\.\d+(?:\.\d+)?)([\.\:])(\s*)/);
  if (!m) return false;

  const punctIdx = m[1].length;
  const hasSpaceAfter = m[3].length > 0;
  let offset = 0;
  for (const tNode of tNodes) {
    const val = tNode.textContent || '';
    if (punctIdx >= offset && punctIdx < offset + val.length) {
      const localIdx = punctIdx - offset;
      const replacement = hasSpaceAfter ? '' : ' ';
      tNode.textContent = val.slice(0, localIdx) + replacement + val.slice(localIdx + 1);
      ensurePreserveSpace(tNode);
      return true;
    }
    offset += val.length;
  }
  return false;
}

function stripTrailingPeriodPreservingRuns(p: Element): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  for (let i = tNodes.length - 1; i >= 0; i--) {
    const val = tNodes[i].textContent || '';
    if (!val.trim()) continue;
    if (/\.\s*$/.test(val) && !/\b(?:et\s+al|sp|spp|dkk|dr|prof|s\.p|m\.si)\.\s*$/i.test(val)) {
      tNodes[i].textContent = val.replace(/\.\s*$/, '');
      return true;
    }
    break;
  }
  return false;
}

function clearAllIndents(ind: Element): void {
  setWAttr(ind, 'firstLine', '0');
  setWAttr(ind, 'left', '0');
  removeWAttr(ind, 'right');
  removeWAttr(ind, 'start');
  removeWAttr(ind, 'end');
  removeWAttr(ind, 'hanging');
  removeWAttr(ind, 'firstLineChars');
  removeWAttr(ind, 'leftChars');
  removeWAttr(ind, 'rightChars');
}

function paragraphContainsPageOrSectionBreak(p: Element): boolean {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (pPr && getDirectChildByLocalName(pPr, 'sectPr')) return true;
  const brs = getElementsByWName(p, 'br');
  for (const br of brs) {
    const t = getWAttr(br, 'type');
    if (t === 'page' || t === 'column') return true;
  }
  return false;
}

function paragraphHasDrawing(p: Element): boolean {
  return getElementsByWName(p, 'drawing').length > 0 || getElementsByWName(p, 'pict').length > 0;
}

function isTocLikeParagraph(p: Element, styleId: string, trimmed: string): boolean {
  if (/^(toc|tableoffigures|listdaftarisi|daftarisi|daftarilustrasi)/i.test(styleId)) {
    return true;
  }
  const instrs = getElementsByWName(p, 'instrText');
  for (const ins of instrs) {
    const txt = ins.textContent || '';
    if (/\b(TOC|PAGEREF|HYPERLINK\s+\\l\s+"_Toc)/i.test(txt)) return true;
  }
  // Tab-separated or dot-leader line ending with page number (Arabic or Roman)
  if (/(?:\.{3,}|\t)\s*(?:[ivxlc]{1,6}|\d{1,4})\s*$/i.test(trimmed)) {
    return true;
  }
  return false;
}

/**
 * Fixes caption prefix ("Tabel 1." -> "Tabel 1 ") and trailing period on table captions
 * WITHOUT flattening runs, so inline italics (e.g. scientific names) and superscripts stay intact!
 */
function fixCaptionPreservingRuns(p: Element, isTableCaption: boolean): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  if (tNodes.length === 0) return false;

  const fullText = tNodes.map((t) => t.textContent || '').join('');
  let changed = false;

  // 1. Remove period/colon right after "Tabel 1." / "Gambar 2:" across leading tNodes
  const prefixMatch = fullText.match(/^(\s*(?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?)([\.\:])(\s*)/i);
  if (prefixMatch) {
    const dotIndex = prefixMatch[1].length;
    const hasSpaceAfter = prefixMatch[3].length > 0;
    let offset = 0;
    for (const tNode of tNodes) {
      const val = tNode.textContent || '';
      if (dotIndex >= offset && dotIndex < offset + val.length) {
        const localIdx = dotIndex - offset;
        const replacement = hasSpaceAfter ? '' : ' ';
        tNode.textContent = val.slice(0, localIdx) + replacement + val.slice(localIdx + 1);
        changed = true;
        break;
      }
      offset += val.length;
    }
  }

  // 2. Remove trailing period on Table captions only (Suplemen 5)
  if (isTableCaption) {
    for (let i = tNodes.length - 1; i >= 0; i--) {
      const val = tNodes[i].textContent || '';
      if (!val.trim()) continue;
      if (/\.\s*$/.test(val)) {
        tNodes[i].textContent = val.replace(/\.\s*$/, '');
        changed = true;
      }
      break;
    }
  }

  return changed;
}

function readStyleFontAndSizeDefaults(stylesXml: string | null): {
  defaultFont: string;
  defaultSizePt: number;
  styleFontMap: Map<string, string>;
  styleSizeMap: Map<string, number>;
} {
  let defaultFont = 'Calibri (default Word)';
  let defaultSizePt = 11;
  const styleFontMap = new Map<string, string>();
  const styleSizeMap = new Map<string, number>();
  if (!stylesXml) return { defaultFont, defaultSizePt, styleFontMap, styleSizeMap };
  try {
    const sDoc = parseXml(stylesXml);
    const docDefaults = getElementsByWName(sDoc, 'docDefaults')[0];
    if (docDefaults) {
      const rPrDefault = getDirectChildByLocalName(docDefaults, 'rPrDefault');
      const rPr = rPrDefault ? getDirectChildByLocalName(rPrDefault, 'rPr') : null;
      if (rPr) {
        const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
        const f = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || getWAttr(rFonts, 'cs');
        if (f) defaultFont = f;
        const sz = getDirectChildByLocalName(rPr, 'sz');
        const szVal = getWAttr(sz, 'val');
        if (szVal && Number(szVal) > 0) defaultSizePt = Number(szVal) / 2;
      }
    }
    for (const st of getElementsByWName(sDoc, 'style')) {
      const id = (getWAttr(st, 'styleId') || '').toLowerCase();
      const rPr = getDirectChildByLocalName(st, 'rPr');
      if (!id || !rPr) continue;
      const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
      const f = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || getWAttr(rFonts, 'cs');
      if (f) styleFontMap.set(id, f);
      const sz = getDirectChildByLocalName(rPr, 'sz');
      const szVal = getWAttr(sz, 'val');
      if (szVal && Number(szVal) > 0) styleSizeMap.set(id, Number(szVal) / 2);
      if (id === 'normal') {
        if (f) defaultFont = f;
        if (szVal && Number(szVal) > 0) defaultSizePt = Number(szVal) / 2;
      }
    }
  } catch {
    // fallback to defaults
  }
  return { defaultFont, defaultSizePt, styleFontMap, styleSizeMap };
}

function updateStylesXml(stylesXml: string, spacingLineVal: number): string {
  const sDoc = parseXml(stylesXml);
  const docDefaults = getElementsByWName(sDoc, 'docDefaults')[0];
  if (docDefaults) {
    const rPrDefault = getDirectChildByLocalName(docDefaults, 'rPrDefault');
    const rPr = rPrDefault ? getDirectChildByLocalName(rPrDefault, 'rPr') : null;
    if (rPr) {
      const rFonts = getOrCreateWChild(sDoc, rPr, 'rFonts');
      setWAttr(rFonts, 'ascii', PPTA_SPECS.font.primary);
      setWAttr(rFonts, 'hAnsi', PPTA_SPECS.font.primary);
      setWAttr(rFonts, 'cs', PPTA_SPECS.font.primary);
      removeWAttr(rFonts, 'asciiTheme');
      removeWAttr(rFonts, 'hAnsiTheme');
      const sz = getOrCreateWChild(sDoc, rPr, 'sz');
      setWAttr(sz, 'val', '24');
      const szCs = getOrCreateWChild(sDoc, rPr, 'szCs');
      setWAttr(szCs, 'val', '24');
    }
    const pPrDefault = getDirectChildByLocalName(docDefaults, 'pPrDefault');
    const pPr = pPrDefault ? getDirectChildByLocalName(pPrDefault, 'pPr') : null;
    if (pPr) {
      const sp = getOrCreateWChild(sDoc, pPr, 'spacing');
      setWAttr(sp, 'line', String(spacingLineVal));
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
    }
  }

  const styles = getElementsByWName(sDoc, 'style');
  for (const style of styles) {
    const id = (getWAttr(style, 'styleId') || '').toLowerCase();
    const rPr = getDirectChildByLocalName(style, 'rPr');
    if (rPr) {
      const rFonts = getOrCreateWChild(sDoc, rPr, 'rFonts');
      setWAttr(rFonts, 'ascii', PPTA_SPECS.font.primary);
      setWAttr(rFonts, 'hAnsi', PPTA_SPECS.font.primary);
      setWAttr(rFonts, 'cs', PPTA_SPECS.font.primary);
      removeWAttr(rFonts, 'asciiTheme');
      removeWAttr(rFonts, 'hAnsiTheme');
      const color = getOrCreateWChild(sDoc, rPr, 'color');
      setWAttr(color, 'val', '000000');
      removeWAttr(color, 'themeColor');

      if (id === 'normal') {
        const sz = getOrCreateWChild(sDoc, rPr, 'sz');
        setWAttr(sz, 'val', '24');
      } else if (id === 'heading1') {
        const sz = getOrCreateWChild(sDoc, rPr, 'sz');
        setWAttr(sz, 'val', '28');
      } else if (id === 'heading2' || id === 'heading3') {
        const sz = getOrCreateWChild(sDoc, rPr, 'sz');
        setWAttr(sz, 'val', '24');
      }
    }
  }
  return serializeXml(sDoc);
}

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
  let seenFirstMajorHeading = false;
  let nonEmptyCount = 0;
  let prevHadPageBreak = false;
  let lastMajorWasDaftar = false;
  let currentSectionContext = 'Halaman Awal / Sampul';

  for (let idx = 0; idx < allParagraphs.length; idx++) {
    const p = allParagraphs[idx];
    const inTable = isInsideTable(p);
    const text = getParagraphText(p);
    const trimmed = text.trim();
    const hasBreakNow = paragraphContainsPageOrSectionBreak(p);

    if (!trimmed) {
      // Preserve cover logo / image paragraphs cleanly centered without stray ruler indents!
      if (!inTable && !seenFirstMajorHeading && paragraphHasDrawing(p)) {
        const pPrDraw = getOrCreateWChild(doc, p, 'pPr', true);
        const jcDraw = getOrCreateWChild(doc, pPrDraw, 'jc');
        setWAttr(jcDraw, 'val', 'center');
        const indDraw = getDirectChildByLocalName(pPrDraw, 'ind');
        if (indDraw) clearAllIndents(indDraw);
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
    const hasHeading1Style =
      styleId.toLowerCase().includes('heading1') ||
      styleId === '1' ||
      styleId.toLowerCase() === 'judullevel1';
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
      | 'meta_no_indent' = 'none';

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
      if (role === 'chapter_heading') {
        inToc = false;
        inApproval = false;
        inAppendix = false;
        inHighlights = false;
        inGraphicalAbstract = false;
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
        seenFirstMajorHeading = true;
        inToc = false;
      }

      if (preserveLayoutMode === 'none') {
        if (inApproval) {
          preserveLayoutMode = 'approval';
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
    let runs = getElementsByWName(p, 'r');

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
      const tNodes = getElementsByWName(p, 't');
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
          runs = getElementsByWName(p, 'r');
        }
      }
    }

    if (preserveLayoutMode === 'none' && role === 'body' && !inBibliography) {
      const tNodes = getElementsByWName(p, 't');
      let paraCiteCount = 0;
      let paraSup4Count = 0;
      let paraEydCount = 0;
      let paraSpaceCount = 0;

      for (const tNode of tNodes) {
        let val = tNode.textContent || '';
        if (!val) continue;
        if (options.fixCitations) {
          const fixed = autoFixCitationsInText(val, options.language);
          if (fixed.count > 0) {
            val = fixed.text;
            changes.citationsFixed += fixed.count;
            paraCiteCount += fixed.count;
          }
        }
        if (options.fixSupplement4) {
          const fixed4 = autoFixSupplement4InText(val, options.language);
          if (fixed4.count > 0) {
            val = fixed4.text;
            changes.supplement4Fixed += fixed4.count;
            paraSup4Count += fixed4.count;
          }
        }
        if (options.fixEydTypo !== false && options.language === 'id') {
          const fixedEyd = autoFixEydInText(val);
          if (fixedEyd.count > 0) {
            val = fixedEyd.text;
            changes.eydFixed += fixedEyd.count;
            paraEydCount += fixedEyd.count;
          }
        }
        if (options.cleanDoubleSpaces) {
          const cleaned = val.replace(/ {2,}/g, ' ');
          if (cleaned !== val) {
            val = cleaned;
            changes.doubleSpacesCleaned++;
            paraSpaceCount++;
          }
        }
        tNode.textContent = val;
        ensurePreserveSpace(tNode);
      }

      // Auto-italicize "et al." in body runs per PPTA 2026 Supplement 7–8!
      if (options.fixCitations) {
        const itCount = italicizeEtAlInParagraph(doc, p);
        if (itCount > 0) {
          changes.etAlItalicized += itCount;
          runs = getElementsByWName(p, 'r');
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

    // Layout formatting matching official 2026 .dotx styles (while preserving TOC, Approval, Cover, & Landscape!)
    if (inTable) {
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.tablePt)) changes.fontsStandardized++;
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
          runs = getElementsByWName(p, 'r');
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
      clearAllIndents(ind);
      clampParagraphTabStops(pPr, printableWidthTwips);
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
      const isDaftarHeading = /^(DAFTAR\s+(ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES))$/i.test(
        trimmed,
      );
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'center');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      clearAllIndents(ind);
      clampParagraphTabStops(pPr, printableWidthTwips);
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', isDaftarHeading && lastMajorWasDaftar ? '360' : '0');
      setWAttr(sp, 'after', '480'); // 24 pt exact official PPTA 2026 Heading1!
      // Only insert pageBreakBefore when NOT already preceded by a page/section break,
      // NOT in PDF-converted 1-section-per-page files, and NOT splitting grouped DAFTAR TABEL/GAMBAR/LAMPIRAN
      if (
        nonEmptyCount > 1 &&
        !prevHadPageBreak &&
        !hasPageBreakBeforeAlready &&
        !pdfInfo.isPdfConverted &&
        !(isDaftarHeading && lastMajorWasDaftar)
      ) {
        getOrCreateWChild(doc, pPr, 'pageBreakBefore');
      }
      lastMajorWasDaftar = isDaftarHeading;
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.chapterHeadingPt, { bold: true })) {
          changes.fontsStandardized++;
        }
      }
    } else if (role === 'subheading') {
      lastMajorWasDaftar = false;
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'left');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      if (isListParagraph(p)) {
        // Keep Word list numbering hanging indent cleanly; only apply PDF left-indent compensation on PDF-converted files
        compensatePdfListIndents(pPr, ind, pdfInfo, 0);
      } else {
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
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      // Suplemen 5: 2 spasi (480) to surrounding body text, 3 pt (60) to table/figure edge
      setWAttr(sp, 'before', role === 'caption_table' ? '480' : '60');
      setWAttr(sp, 'after', role === 'caption_table' ? '60' : '480');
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
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      if (isList) {
        // Strip stray right indent on list items; apply PDF left-indent compensation only for PDF-converted files
        compensatePdfListIndents(pPr, ind, pdfInfo, 200);
      } else if (trimmed.length >= 40) {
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
        removeWAttr(ind, 'right');
        removeWAttr(ind, 'end');
      }
      clampParagraphTabStops(pPr, printableWidthTwips);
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

export async function formatPlainTextToPpta(
  rawText: string,
  options: FormatterOptions,
): Promise<FormatResult> {
  const marginSpec = PPTA_SPECS.margins[options.marginMode];
  const spacingSpec = PPTA_SPECS.spacing[options.spacingMode];

  const changes: FormatChangeSummary = {
    sectionsFixed: 1,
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
    stylesUpdated: true,
  };

  const lines = rawText.replace(/\r\n/g, '\n').split('\n');
  const children: Paragraph[] = [];
  const textDiffs: ParagraphTextDiff[] = [];
  let inBib = false;
  let currentSectionContext = 'Naskah Utama';

  for (let i = 0; i < lines.length; i++) {
    const rawLine = lines[i].trim();
    let line = rawLine;
    if (!line) continue;

    const lineTags = new Set<DiffTag>();
    const lineDetails: string[] = [];

    if (options.cleanDoubleSpaces) {
      const cleaned = line.replace(/ {2,}/g, ' ');
      if (cleaned !== line) {
        line = cleaned;
        changes.doubleSpacesCleaned++;
        lineTags.add('spacing');
        lineDetails.push('Spasi ganda dibersihkan');
      }
    }

    if (/^#\s+/.test(line)) {
      const rawHeading = line.replace(/^#\s+/, '').trim();
      let headingText = rawHeading;
      if (options.normalizeChapterHeadings) {
        const norm = normalizeChapterTitle2026(headingText);
        if (norm !== headingText) {
          changes.chaptersNormalized++;
          lineTags.add('chapter');
          lineDetails.push('Normalisasi judul bab (hapus awalan BAB/CHAPTER & huruf kapital)');
        }
        headingText = norm;
      }
      const finalHeading = headingText.toUpperCase();
      currentSectionContext = finalHeading.slice(0, 65);
      inBib = /^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(headingText);
      if (finalHeading !== rawHeading) {
        textDiffs.push({
          id: `diff-line-${i}`,
          paragraphIndex: i + 1,
          sectionContext: currentSectionContext,
          roleLabel: 'Judul Bab',
          tags: Array.from(lineTags.size > 0 ? lineTags : new Set<DiffTag>(['chapter'])),
          before: rawHeading,
          after: finalHeading,
          fixDetails: lineDetails.length > 0 ? lineDetails : ['Kapitalisasi judul bab'],
        });
      }
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          heading: HeadingLevel.HEADING_1,
          pageBreakBefore: children.length > 0,
          spacing: { before: 0, after: 480, line: 240 },
          children: [
            new TextRun({
              text: finalHeading,
              font: PPTA_SPECS.font.primary,
              size: ptToHalfPoints(14),
              bold: true,
              color: '000000',
            }),
          ],
        }),
      );
      changes.paragraphsFormatted++;
      continue;
    }

    if (/^##\s+/.test(line)) {
      let subText = line.replace(/^##\s+/, '').trim();
      if (options.normalizeChapterHeadings) {
        const cleanedSub = subText
          .replace(/^(\d+\.\d+)[\.\:]\s*/, '$1 ')
          .replace(/\.$/, '');
        if (cleanedSub !== subText) {
          subText = cleanedSub;
          changes.chaptersNormalized++;
        }
      }
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 480, after: 240, line: spacingSpec.lineValue },
          children: [
            new TextRun({
              text: subText,
              font: PPTA_SPECS.font.primary,
              size: ptToHalfPoints(12),
              bold: true,
              color: '000000',
            }),
          ],
        }),
      );
      changes.paragraphsFormatted++;
      continue;
    }

    if (/^###\s+/.test(line)) {
      let sub3Text = line.replace(/^###\s+/, '').trim();
      if (options.normalizeChapterHeadings) {
        const cleanedSub3 = sub3Text
          .replace(/^(\d+\.\d+\.\d+)[\.\:]\s*/, '$1 ')
          .replace(/\.$/, '');
        if (cleanedSub3 !== sub3Text) {
          sub3Text = cleanedSub3;
          changes.chaptersNormalized++;
        }
      }
      // Official PPTA 2026 Suplemen 1: Sub-subbab NOT bold, Title Case, 1.5 spasi before, 1 spasi after
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 360, after: 240, line: spacingSpec.lineValue },
          children: [
            new TextRun({
              text: sub3Text,
              font: PPTA_SPECS.font.primary,
              size: ptToHalfPoints(12),
              bold: false,
              color: '000000',
            }),
          ],
        }),
      );
      changes.paragraphsFormatted++;
      continue;
    }

    const role = classifyParagraph(line, '', inBib, i, true);
    if (role === 'caption_table' || role === 'caption_figure') {
      if (options.fixCaptions) {
        const before = line;
        line = line.replace(/^((?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?)[\.\:]\s*/i, '$1 ');
        if (role === 'caption_table') line = line.replace(/\.$/, '');
        if (line !== before) {
          changes.captionsFixed++;
          lineTags.add('caption');
          lineDetails.push('Rapikan format caption (hapus titik setelah nomor / akhir judul tabel)');
        }
      }
      if (line !== rawLine) {
        textDiffs.push({
          id: `diff-line-${i}`,
          paragraphIndex: i + 1,
          sectionContext: currentSectionContext,
          roleLabel: role === 'caption_table' ? 'Caption Tabel' : 'Caption Gambar',
          tags: Array.from(lineTags),
          before: rawLine,
          after: line,
          fixDetails: lineDetails,
        });
      }
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 240, after: 80, line: 240 },
          children: [
            new TextRun({
              text: line,
              font: PPTA_SPECS.font.primary,
              size: ptToHalfPoints(12),
              color: '000000',
            }),
          ],
        }),
      );
      changes.paragraphsFormatted++;
      continue;
    }

    if (inBib) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: {
            left: PPTA_SPECS.indent.hangingBibTwips,
            hanging: PPTA_SPECS.indent.hangingBibTwips,
          },
          spacing: { before: 0, after: 80, line: 240 },
          children: [
            new TextRun({
              text: line,
              font: PPTA_SPECS.font.primary,
              size: ptToHalfPoints(12),
              color: '000000',
            }),
          ],
        }),
      );
      changes.paragraphsFormatted++;
      continue;
    }

    if (options.fixCitations) {
      const fixed = autoFixCitationsInText(line, options.language);
      if (fixed.count > 0) {
        line = fixed.text;
        changes.citationsFixed += fixed.count;
        lineTags.add('citation');
        lineDetails.push(`${fixed.count} perbaikan sitasi CSE 9th`);
      }
    }
    if (options.fixSupplement4) {
      const fixed4 = autoFixSupplement4InText(line, options.language);
      if (fixed4.count > 0) {
        line = fixed4.text;
        changes.supplement4Fixed += fixed4.count;
        lineTags.add('supplement4');
        lineDetails.push(`${fixed4.count} perbaikan angka & satuan SI (Suplemen 4)`);
      }
    }
    if (options.fixEydTypo !== false && options.language === 'id') {
      const fixedEyd = autoFixEydInText(line);
      if (fixedEyd.count > 0) {
        line = fixedEyd.text;
        changes.eydFixed += fixedEyd.count;
        lineTags.add('eyd');
        lineDetails.push(`${fixedEyd.count} kata tidak baku diperbaiki (EYD V)`);
      }
    }

    if (line !== rawLine) {
      textDiffs.push({
        id: `diff-line-${i}`,
        paragraphIndex: i + 1,
        sectionContext: currentSectionContext,
        roleLabel: 'Paragraf Isi',
        tags: Array.from(lineTags),
        before: rawLine,
        after: line,
        fixDetails: lineDetails,
      });
    }

    children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: { firstLine: PPTA_SPECS.indent.firstLineTwips },
        spacing: { before: 0, after: 0, line: spacingSpec.lineValue },
        children: [
          new TextRun({
            text: line,
            font: PPTA_SPECS.font.primary,
            size: ptToHalfPoints(12),
            color: '000000',
          }),
        ],
      }),
    );
    changes.paragraphsFormatted++;
    changes.fontsStandardized++;
  }

  const docxDoc = new Document({
    evenAndOddHeaderAndFooters: marginSpec.mirror,
    styles: {
      default: {
        document: {
          run: {
            font: PPTA_SPECS.font.primary,
            size: ptToHalfPoints(12),
            color: '000000',
          },
          paragraph: {
            spacing: { line: spacingSpec.lineValue, before: 0, after: 0 },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          titlePage: true,
          page: {
            size: {
              width: PPTA_SPECS.paper.widthTwips,
              height: PPTA_SPECS.paper.heightTwips,
            },
            margin: {
              top: cmToTwips(marginSpec.topCm),
              bottom: cmToTwips(marginSpec.bottomCm),
              left: cmToTwips(marginSpec.leftCm),
              right: cmToTwips(marginSpec.rightCm),
              header: cmToTwips(marginSpec.headerCm),
              footer: cmToTwips(marginSpec.footerCm),
            },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: PPTA_SPECS.font.primary,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
          even: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: PPTA_SPECS.font.primary,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
          first: new Header({ children: [] }),
        },
        footers: { default: new Footer({ children: [] }) },
        children,
      },
    ],
  });

  // Inject mirrorMargins into settings.xml if mirror mode enabled
  let outAb = await (await Packer.toBlob(docxDoc)).arrayBuffer();
  if (marginSpec.mirror) {
    const z = await JSZip.loadAsync(outAb);
    const sf = z.file('word/settings.xml');
    if (sf) {
      const sXml = await sf.async('string');
      if (!/<w:mirrorMargins/.test(sXml)) {
        z.file('word/settings.xml', sXml.replace('</w:settings>', '<w:mirrorMargins/></w:settings>'));
        outAb = await z.generateAsync({
          type: 'arraybuffer',
          compression: 'DEFLATE',
          compressionOptions: { level: 6 },
        });
      }
    }
  }

  const blob = new Blob([outAb], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const outputFileName = `${(options.fileName || 'naskah-teks').replace(/\.(md|txt|docx)$/i, '')}_PPTA_IPB_2026.docx`;
  const afterReport = await checkDocxCompliance(outAb, {
    fileName: outputFileName,
    templateId: options.templateId,
    language: options.language,
    spacingMode: options.spacingMode,
    marginMode: options.marginMode,
  });

  const diff = buildLayoutAndCheckDiffs(
    undefined,
    afterReport,
    changes,
    spacingSpec.multiplier,
    textDiffs,
  );

  return {
    blob,
    outputFileName,
    changes,
    afterReport,
    diff,
  };
}
