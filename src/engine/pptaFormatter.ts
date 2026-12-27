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
import { ComplianceReport, EYD_REPLACEMENTS, checkDocxCompliance } from './pptaChecker';
import {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  PPTA_SPECS,
  SpacingMode,
  cmToTwips,
  ptToHalfPoints,
} from './pptaRules';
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
  stylesUpdated: boolean;
}

export interface FormatResult {
  blob: Blob;
  outputFileName: string;
  changes: FormatChangeSummary;
  beforeReport?: ComplianceReport;
  afterReport: ComplianceReport;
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
 * Automatically fixes common Supplement 4 errors (SI unit spacing, °C, ke-N, 2000-an, 4-digit dot).
 */
export function autoFixSupplement4InText(text: string): { text: string; count: number } {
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
  while (/\b(\d+,\d+),\s*(?=\d+,\d+)/.test(result)) {
    result = result.replace(/\b(\d+,\d+),\s*(?=\d+,\d+)/g, (_m, dec) => {
      count++;
      return `${dec}; `;
    });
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

  // 5. Four-digit number with dot in prose: "3.764" -> "3764"
  result = result.replace(/(^|\s)([1-9])\.(\d{3})(?=\s|[.,;)]|$)/g, (_m, lead, d1, d3) => {
    count++;
    return `${lead}${d1}${d3}`;
  });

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
    stylesUpdated: false,
  };

  const stylesFile = zip.file('word/styles.xml');
  if (stylesFile) {
    zip.file(
      'word/styles.xml',
      updateStylesXml(await stylesFile.async('string'), spacingSpec.lineValue),
    );
    changes.stylesUpdated = true;
  }

  // Enforce A4 paper size & PPTA 2026 margins on every w:sectPr
  const sectPrs = getElementsByWName(doc, 'sectPr');
  for (const sectPr of sectPrs) {
    const pgSz = getOrCreateWChild(doc, sectPr, 'pgSz');
    setWAttr(pgSz, 'w', String(PPTA_SPECS.paper.widthTwips));
    setWAttr(pgSz, 'h', String(PPTA_SPECS.paper.heightTwips));
    removeWAttr(pgSz, 'orient');

    const pgMar = getOrCreateWChild(doc, sectPr, 'pgMar');
    setWAttr(pgMar, 'top', String(cmToTwips(marginSpec.topCm)));
    setWAttr(pgMar, 'bottom', String(cmToTwips(marginSpec.bottomCm)));
    setWAttr(pgMar, 'left', String(cmToTwips(marginSpec.leftCm)));
    setWAttr(pgMar, 'right', String(cmToTwips(marginSpec.rightCm)));
    setWAttr(pgMar, 'header', String(cmToTwips(marginSpec.headerCm)));
    setWAttr(pgMar, 'footer', String(cmToTwips(marginSpec.footerCm)));
    setWAttr(pgMar, 'gutter', '0');

    changes.sectionsFixed++;
  }

  // Handle mirrorMargins in word/settings.xml per PPTA 2026
  const settingsFile = zip.file('word/settings.xml');
  if (settingsFile) {
    const settingsDoc = parseXml(await settingsFile.async('string'));
    const root = settingsDoc.documentElement;
    if (root) {
      const existingMm = getDirectChildByLocalName(root, 'mirrorMargins');
      if (marginSpec.mirror && !existingMm) {
        const mm = settingsDoc.createElementNS(W_NS, 'w:mirrorMargins');
        root.appendChild(mm);
        zip.file('word/settings.xml', serializeXml(settingsDoc));
      } else if (!marginSpec.mirror && existingMm) {
        root.removeChild(existingMm);
        zip.file('word/settings.xml', serializeXml(settingsDoc));
      }
    }
  } else if (marginSpec.mirror) {
    zip.file(
      'word/settings.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"><w:mirrorMargins/></w:settings>`,
    );
  }

  const allParagraphs = getElementsByWName(doc, 'p');
  let inBibliography = false;
  let seenFirstMajorHeading = false;

  for (let idx = 0; idx < allParagraphs.length; idx++) {
    const p = allParagraphs[idx];
    const inTable = isInsideTable(p);
    const text = getParagraphText(p);
    const trimmed = text.trim();
    if (!trimmed) continue;

    const styleId = getParagraphStyleId(p);
    let role = inTable
      ? 'body'
      : classifyParagraph(trimmed, styleId, inBibliography, idx, seenFirstMajorHeading);

    if (
      !inTable &&
      /^(SOROTAN|HIGHLIGHTS|ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY|RINGKASAN|SUMMARY|PREFACE|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES)|REFERENCES|APPENDICES|BIOGRAPHY|DECLARATION\s+ON\b.*|PERNYATAAN\s+MENGENAI\b.*)$/i.test(
        trimmed,
      )
    ) {
      role = 'front_back_heading';
    }
    if (
      !inTable &&
      /^(?:CHAPTER\s+)?([IVX]{1,4})[\.\s]+(INTRODUCTION|LITERATURE\s+REVIEW|METHODS?|RESULTS?\s+AND\s+DISCUSSION.*|CONCLUSIONS?.*|GENERAL\s+DISCUSSION|GENERAL\s+CONCLUSIONS?.*|TOPIC\s+TITLE.*|SOFTWARE\s+DESCRIPTION|PHYSICAL\s+PROTOTYPE\s+DESCRIPTION|DESIGN\s+DESCRIPTION|BUSINESS\s+PLAN\s+DESCRIPTION|POLICY\s+BRIEF\s+DESCRIPTION|MULTIMEDIA\s+PRODUCT\s+DESCRIPTION|CASE\s+DESCRIPTION.*|DESKRIPSI\s+.*)$/i.test(
        trimmed,
      )
    ) {
      role = 'chapter_heading';
    }

    if (role === 'front_back_heading' || role === 'chapter_heading') {
      seenFirstMajorHeading = true;
      inBibliography = /^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(trimmed);
    }

    const pPr = getOrCreateWChild(doc, p, 'pPr', true);
    const runs = getElementsByWName(p, 'r');

    if (role === 'chapter_heading' && options.normalizeChapterHeadings && !inTable) {
      const normalized = normalizeChapterTitle2026(trimmed);
      if (normalized !== trimmed && runs.length > 0) {
        const firstT = getElementsByWName(runs[0], 't')[0];
        if (firstT) {
          firstT.textContent = normalized;
          for (let rIdx = 1; rIdx < runs.length; rIdx++) {
            getElementsByWName(runs[rIdx], 't').forEach((t) => (t.textContent = ''));
          }
          changes.chaptersNormalized++;
        }
      }
    }

    if (
      (role === 'caption_table' || role === 'caption_figure') &&
      options.fixCaptions &&
      !inTable
    ) {
      let fixedCaption = trimmed;
      if (/^(Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?[\.\:]/i.test(fixedCaption)) {
        fixedCaption = fixedCaption.replace(/^((?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?)[\.\:]\s*/i, '$1 ');
      }
      if (role === 'caption_table' && /\.$/.test(fixedCaption)) {
        fixedCaption = fixedCaption.replace(/\.$/, '');
      }
      if (fixedCaption !== trimmed) {
        const firstT = runs.length > 0 ? getElementsByWName(runs[0], 't')[0] : null;
        if (firstT) {
          firstT.textContent = fixedCaption;
          for (let rIdx = 1; rIdx < runs.length; rIdx++) {
            getElementsByWName(runs[rIdx], 't').forEach((t) => (t.textContent = ''));
          }
          changes.captionsFixed++;
        }
      }
    }

    if (role === 'body' && !inBibliography) {
      const tNodes = getElementsByWName(p, 't');
      for (const tNode of tNodes) {
        let val = tNode.textContent || '';
        if (!val) continue;
        if (options.fixCitations) {
          const fixed = autoFixCitationsInText(val, options.language);
          if (fixed.count > 0) {
            val = fixed.text;
            changes.citationsFixed += fixed.count;
          }
        }
        if (options.fixSupplement4) {
          const fixed4 = autoFixSupplement4InText(val);
          if (fixed4.count > 0) {
            val = fixed4.text;
            changes.supplement4Fixed += fixed4.count;
          }
        }
        if (options.fixEydTypo !== false && options.language === 'id') {
          const fixedEyd = autoFixEydInText(val);
          if (fixedEyd.count > 0) {
            val = fixedEyd.text;
            changes.eydFixed += fixedEyd.count;
          }
        }
        if (options.cleanDoubleSpaces) {
          const cleaned = val.replace(/ {2,}/g, ' ');
          if (cleaned !== val) {
            val = cleaned;
            changes.doubleSpacesCleaned++;
          }
        }
        tNode.textContent = val;
      }
    }

    // Layout formatting matching official 2026 .dotx styles
    if (inTable) {
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.tablePt)) changes.fontsStandardized++;
      }
      changes.paragraphsFormatted++;
      continue;
    }

    if (role === 'chapter_heading' || role === 'front_back_heading') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'center');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      setWAttr(ind, 'firstLine', '0');
      setWAttr(ind, 'left', '0');
      removeWAttr(ind, 'hanging');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '480'); // 24 pt exact official PPTA 2026 Heading1!
      if (idx > 2) getOrCreateWChild(doc, pPr, 'pageBreakBefore');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.chapterHeadingPt, { bold: true })) {
          changes.fontsStandardized++;
        }
      }
    } else if (role === 'subheading') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'left');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      setWAttr(ind, 'firstLine', '0');
      setWAttr(ind, 'left', '0');
      removeWAttr(ind, 'hanging');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', String(spacingSpec.lineValue));
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '240');
      setWAttr(sp, 'after', '120');
      const isSubSub = /^\d+\.\d+\.\d+/.test(trimmed);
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
      setWAttr(ind, 'firstLine', '0');
      setWAttr(ind, 'left', '0');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', role === 'caption_table' ? '240' : '60');
      setWAttr(sp, 'after', role === 'caption_table' ? '60' : '240');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
    } else if (role === 'bibliography') {
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'both');
      const ind = getOrCreateWChild(doc, pPr, 'ind');
      setWAttr(ind, 'left', String(PPTA_SPECS.indent.hangingBibTwips));
      setWAttr(ind, 'hanging', String(PPTA_SPECS.indent.hangingBibTwips));
      removeWAttr(ind, 'firstLine');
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
      setWAttr(ind, 'firstLine', '0');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', '240');
      setWAttr(sp, 'lineRule', 'auto');
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.coverTitlePt)) changes.fontsStandardized++;
      }
    } else {
      const isList = isListParagraph(p);
      const jc = getOrCreateWChild(doc, pPr, 'jc');
      setWAttr(jc, 'val', 'both');
      const sp = getOrCreateWChild(doc, pPr, 'spacing');
      setWAttr(sp, 'line', String(spacingSpec.lineValue));
      setWAttr(sp, 'lineRule', 'auto');
      setWAttr(sp, 'before', '0');
      setWAttr(sp, 'after', '0');
      if (!isList && trimmed.length >= 40) {
        const ind = getOrCreateWChild(doc, pPr, 'ind');
        setWAttr(ind, 'firstLine', String(PPTA_SPECS.indent.firstLineTwips));
        setWAttr(ind, 'left', '0');
        removeWAttr(ind, 'hanging');
      }
      for (const r of runs) {
        if (setRunFontAndSize(doc, r, PPTA_SPECS.font.bodyPt)) changes.fontsStandardized++;
      }
    }

    changes.paragraphsFormatted++;
  }

  zip.file('word/document.xml', serializeXml(doc));

  const outArrayBuffer = await zip.generateAsync({ type: 'arraybuffer' });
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

  return {
    blob,
    outputFileName,
    changes,
    beforeReport,
    afterReport,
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
    stylesUpdated: true,
  };

  const lines = rawText.replace(/\r\n/g, '\n').split('\n');
  const children: Paragraph[] = [];
  let inBib = false;

  for (let i = 0; i < lines.length; i++) {
    let line = lines[i].trim();
    if (!line) continue;

    if (options.cleanDoubleSpaces) {
      const cleaned = line.replace(/ {2,}/g, ' ');
      if (cleaned !== line) {
        line = cleaned;
        changes.doubleSpacesCleaned++;
      }
    }

    if (/^#\s+/.test(line)) {
      let headingText = line.replace(/^#\s+/, '').trim();
      if (options.normalizeChapterHeadings) {
        const norm = normalizeChapterTitle2026(headingText);
        if (norm !== headingText) changes.chaptersNormalized++;
        headingText = norm;
      }
      inBib = /^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(headingText);
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          heading: HeadingLevel.HEADING_1,
          pageBreakBefore: children.length > 0,
          spacing: { before: 0, after: 480, line: 240 },
          children: [
            new TextRun({
              text: headingText.toUpperCase(),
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
      const subText = line.replace(/^##\s+/, '').trim();
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 240, after: 120, line: spacingSpec.lineValue },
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
      const sub3Text = line.replace(/^###\s+/, '').trim();
      // Official PPTA 2026 Suplemen 1: Sub-subbab NOT bold, Title Case, 1.5 spasi before
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 180, after: 120, line: spacingSpec.lineValue },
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
        if (line !== before) changes.captionsFixed++;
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
      }
    }
    if (options.fixSupplement4) {
      const fixed4 = autoFixSupplement4InText(line);
      if (fixed4.count > 0) {
        line = fixed4.text;
        changes.supplement4Fixed += fixed4.count;
      }
    }
    if (options.fixEydTypo !== false && options.language === 'id') {
      const fixedEyd = autoFixEydInText(line);
      if (fixedEyd.count > 0) {
        line = fixedEyd.text;
        changes.eydFixed += fixedEyd.count;
      }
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
        outAb = await z.generateAsync({ type: 'arraybuffer' });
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

  return {
    blob,
    outputFileName,
    changes,
    afterReport,
  };
}
