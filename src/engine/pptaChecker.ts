import JSZip from 'jszip';
import {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  SpacingMode,
  countContentWordsExcludingPrepositions,
  countWords,
  halfPointsToPt,
  twipsToCm,
} from './pptaRules';
import {
  classifyParagraph,
  getDirectChildByLocalName,
  getElementsByWName,
  getParagraphStyleId,
  getParagraphText,
  getWAttr,
  isInsideTable,
  isListParagraph,
  parseXml,
} from './xmlUtils';

export type CheckStatus = 'pass' | 'warning' | 'fail';

export type CheckCategory =
  | 'Halaman & Margin'
  | 'Tipografi & Spasi'
  | 'Struktur PPTA 2026'
  | 'AI, Sorotan & Abstrak'
  | 'Suplemen 4 (Angka & SI)'
  | 'Bahasa Ilmiah & EYD V'
  | 'Sitasi & Ilustrasi';

export interface IssueLocation {
  checkId: string;
  label: string;
  textSnippet: string;
  matchTerm?: string;
  sectionIndex?: number;
}

export interface CheckItem {
  id: string;
  category: CheckCategory;
  title: string;
  status: CheckStatus;
  weight: number;
  expected: string;
  actual: string;
  recommendation: string;
  autoFixable: boolean;
  samples?: string[];
  findings?: IssueLocation[];
}

export interface DocumentStats {
  fileName: string;
  paragraphCount: number;
  bodyParagraphCount: number;
  wordCount: number;
  bodyWordCountExclBib: number;
  estimatedPages: number;
  sectionCount: number;
  mirrorMarginsEnabled: boolean;
  detectedPaper: string;
  detectedMargins: string;
  detectedFonts: string[];
  detectedBodySizePt: string;
  detectedSpacing: string;
}

export interface ComplianceReport {
  overallScore: number;
  grade: 'Sangat Sesuai PPTA 2026' | 'Cukup Sesuai (Minor Fix)' | 'Perlu Revisi' | 'Belum Sesuai PPTA';
  templateId: DocumentTemplateId;
  language: DocumentLanguage;
  spacingMode: SpacingMode;
  marginMode: MarginMode;
  passedCount: number;
  warningCount: number;
  failedCount: number;
  autoFixableCount: number;
  stats: DocumentStats;
  checks: CheckItem[];
  extractedHeadings: string[];
}

export interface CheckerOptions {
  fileName?: string;
  templateId: DocumentTemplateId;
  language: DocumentLanguage;
  spacingMode: SpacingMode;
  marginMode: MarginMode;
}

function getDefaultStyleInfo(stylesDoc: Document | null): {
  defaultFont: string | null;
  defaultSizePt: number | null;
  defaultLineVal: number | null;
  styleSizeMap: Map<string, number>;
  styleFontMap: Map<string, string>;
} {
  const styleSizeMap = new Map<string, number>();
  const styleFontMap = new Map<string, string>();
  if (!stylesDoc) {
    return { defaultFont: null, defaultSizePt: null, defaultLineVal: null, styleSizeMap, styleFontMap };
  }

  let defaultFont: string | null = null;
  let defaultSizePt: number | null = null;
  let defaultLineVal: number | null = null;

  const docDefaults = getElementsByWName(stylesDoc, 'docDefaults')[0];
  if (docDefaults) {
    const rFonts = getElementsByWName(docDefaults, 'rFonts')[0];
    defaultFont =
      getWAttr(rFonts, 'ascii') ||
      getWAttr(rFonts, 'hAnsi') ||
      getWAttr(rFonts, 'cs') ||
      null;
    const sz = getElementsByWName(docDefaults, 'sz')[0];
    const szVal = getWAttr(sz, 'val');
    if (szVal) defaultSizePt = halfPointsToPt(Number(szVal));
    const spacing = getElementsByWName(docDefaults, 'spacing')[0];
    const lineVal = getWAttr(spacing, 'line');
    if (lineVal) defaultLineVal = Number(lineVal);
  }

  const styles = getElementsByWName(stylesDoc, 'style');
  for (const s of styles) {
    const sid = (getWAttr(s, 'styleId') || '').toLowerCase();
    const rPr = getDirectChildByLocalName(s, 'rPr');
    if (sid && rPr) {
      const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
      const f =
        getWAttr(rFonts, 'ascii') ||
        getWAttr(rFonts, 'hAnsi') ||
        getWAttr(rFonts, 'cs');
      if (f) styleFontMap.set(sid, f);
      const sz = getDirectChildByLocalName(rPr, 'sz');
      const szVal = getWAttr(sz, 'val');
      if (szVal) styleSizeMap.set(sid, halfPointsToPt(Number(szVal)));
    }
  }
  const normalStyle = styles.find(
    (s) =>
      getWAttr(s, 'styleId')?.toLowerCase() === 'normal' ||
      getWAttr(s, 'default') === '1',
  );
  if (normalStyle) {
    const rPr = getDirectChildByLocalName(normalStyle, 'rPr');
    if (rPr) {
      const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
      const f =
        getWAttr(rFonts, 'ascii') ||
        getWAttr(rFonts, 'hAnsi') ||
        getWAttr(rFonts, 'cs');
      if (f) defaultFont = f;
      const sz = getDirectChildByLocalName(rPr, 'sz');
      const szVal = getWAttr(sz, 'val');
      if (szVal) defaultSizePt = halfPointsToPt(Number(szVal));
    }
    const pPr = getDirectChildByLocalName(normalStyle, 'pPr');
    if (pPr) {
      const spacing = getDirectChildByLocalName(pPr, 'spacing');
      const lineVal = getWAttr(spacing, 'line');
      if (lineVal) defaultLineVal = Number(lineVal);
    }
  }

  return { defaultFont, defaultSizePt, defaultLineVal, styleSizeMap, styleFontMap };
}

/**
 * Checks Supplement 4 rules (numerals, SI units, symbols, scientific nomenclature) on text.
 */
export function detectSupplement4Violations(
  text: string,
  lang: DocumentLanguage = 'id',
): string[] {
  const issues: string[] = [];

  // 1. Missing space between number and SI unit (e.g., 100N, 50Hz, 25kg, 10cm, 500mL, 20kPa)
  const unitNoSpace = text.match(
    /\b\d+(?:[.,]\d+)?(?:kg|mg|ug|µg|cm|mm|km|nm|µm|mL|dL|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|mol|mmol|kJ|MJ|kcal|mV|kV|mW|kW|MW|kN|dB|rpm|dpi|[NWVJ])\b/g,
  );
  if (unitNoSpace) {
    for (const m of unitNoSpace) {
      issues.push(`"${m}" → beri spasi antara angka & satuan SI (Suplemen 4)`);
    }
  }

  // 2. Wrong Celsius formatting: 20oC, 20° C, 20 ° C
  const wrongTemp = text.match(/\b\d+(?:[.,]\d+)?(?:\s?oC|°\s+C|\s+°\s+C|°C)\b/g);
  if (wrongTemp) {
    for (const m of wrongTemp) {
      if (!/^\d+(?:[.,]\d+)?\s°C$/.test(m)) {
        issues.push(`"${m}" → tulis dengan spasi sebelum °C, mis. "20 °C" (Suplemen 4)`);
      }
    }
  }

  // 3. Ordinal without hyphen: "bab ke 4", "abad ke 20"
  const wrongOrdinal = text.match(/\b(?:bab|abad|tahap|hari|bulan|tahun|tingkat)\s+ke\s+\d+\b/gi);
  if (wrongOrdinal) {
    for (const m of wrongOrdinal) {
      issues.push(`"${m}" → gunakan tanda hubung, mis. "ke-4" (Suplemen 4)`);
    }
  }

  // 4. Decade suffix without hyphen: "tahun 2000an"
  const wrongDecade = text.match(/\btahun\s+(?:19|20)\d{2}an\b/gi);
  if (wrongDecade) {
    for (const m of wrongDecade) {
      issues.push(`"${m}" → gunakan tanda hubung, mis. "tahun 2000-an" (Suplemen 4)`);
    }
  }

  // 5. Four-digit integer with dot in prose (Indonesian only; in English 1.250 is a 3-decimal number!)
  if (lang === 'id') {
    const fourDigitDot = text.match(/(?:^|\s)[1-9]\.\d{3}(?=\s|[.,;)]|$)/g);
    if (fourDigitDot) {
      for (const m of fourDigitDot) {
        const cleaned = m.trim();
        issues.push(`"${cleaned}" → bilangan 4 angka di teks tidak perlu titik pemisah ribuan (Suplemen 4)`);
      }
    }
  }

  // 6. Decimal series separated by comma instead of semicolon: "3,4, 0,5, 4,5"
  const decimalCommaSeries = text.match(/\b\d+,\d+,\s*\d+,\d+/g);
  if (decimalCommaSeries) {
    for (const m of decimalCommaSeries) {
      issues.push(`"${m}" → deret angka desimal dipisah titik koma (;), bukan koma (Suplemen 4)`);
    }
  }

  // 7. Numeral starting a sentence (except numbered list/heading)
  if (/^\d+\s+[a-z]{3,}/.test(text) && !/^\d+\.\d+/.test(text)) {
    issues.push(`"${text.slice(0, 42)}..." → lambang bilangan tidak boleh mengawali kalimat (Suplemen 4)`);
  }

  return issues;
}

/**
 * Common non-standard academic Indonesian words & thesis EYD V violations (IPB PPTA).
 */
export const EYD_REPLACEMENTS: [RegExp, string, string][] = [
  [/\banalisa\b/gi, 'analisis', 'kata tidak baku "analisa" → "analisis"'],
  [/\bresiko\b/gi, 'risiko', 'kata tidak baku "resiko" → "risiko"'],
  [/\baktifitas\b/gi, 'aktivitas', 'kata tidak baku "aktifitas" → "aktivitas"'],
  [/\bpraktek\b/gi, 'praktik', 'kata tidak baku "praktek" → "praktik"'],
  [/\bsistim\b/gi, 'sistem', 'kata tidak baku "sistim" → "sistem"'],
  [/\btehnik\b/gi, 'teknik', 'kata tidak baku "tehnik" → "teknik"'],
  [/\bkwantitas\b/gi, 'kuantitas', 'kata tidak baku "kwantitas" → "kuantitas"'],
  [/\bkwalitas\b/gi, 'kualitas', 'kata tidak baku "kwalitas" → "kualitas"'],
  [/\bmetoda\b/gi, 'metode', 'kata tidak baku "metoda" → "metode"'],
  [/\bsekedar\b/gi, 'sekadar', 'kata tidak baku "sekedar" → "sekadar"'],
  [/\bmerubah\b/gi, 'mengubah', 'kata tidak baku "merubah" → "mengubah"'],
  [/\bstandart\b/gi, 'standar', 'kata tidak baku "standart" → "standar"'],
  [/\bobyek\b/gi, 'objek', 'kata tidak baku "obyek" → "objek"'],
  [/\bsubyek\b/gi, 'subjek', 'kata tidak baku "subyek" → "subjek"'],
];

export function detectEydAndAcademicStyleViolations(
  text: string,
  inTujuanSection = false,
): string[] {
  const issues: string[] = [];
  for (const [re, _fixed, msg] of EYD_REPLACEMENTS) {
    if (re.test(text)) {
      issues.push(msg);
    }
  }
  if (/\bdimana\b/i.test(text)) {
    issues.push('"dimana" → hindari sebagai kata hubung (atau pisahkan "di mana" untuk pertanyaan lokasi)');
  }
  if (/\byang\s+mana\b/i.test(text)) {
    issues.push('"yang mana" → hindari terjemahan harfiah "which", gunakan "yang"');
  }
  if (/\b(dll\.|dsb\.|dst\.)\b/i.test(text)) {
    issues.push('Singkatan informal "dll./dsb./dst." → eja lengkap atau gunakan "antara lain/seperti"');
  }
  if (/\b(saya|kami|kita)\b/i.test(text)) {
    issues.push('Kata ganti orang ("saya/kami/kita") di bab isi → gunakan kalimat pasif/impersonal');
  }
  if (inTujuanSection && /\b(mengetahui|memahami)\b/i.test(text)) {
    issues.push('Kata kerja "mengetahui/memahami" di Tujuan → PPTA 2026 melarangnya, gunakan kata kerja terukur (menganalisis, menguji, merancang)');
  }
  return issues;
}

/**
 * Reads pixel dimensions (width x height) directly from PNG or JPEG binary header bytes!
 */
export function inspectImagePixelSize(bytes: Uint8Array): { width: number; height: number; format: 'PNG' | 'JPEG' } | null {
  // PNG signature: 89 50 4E 47 0D 0A 1A 0A; IHDR width @ 16..19, height @ 20..23
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return {
      width: view.getUint32(16, false),
      height: view.getUint32(20, false),
      format: 'PNG',
    };
  }
  // JPEG signature: FF D8
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset++;
        continue;
      }
      const marker = bytes[offset + 1];
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
        const height = (bytes[offset + 5] << 8) | bytes[offset + 6];
        const width = (bytes[offset + 7] << 8) | bytes[offset + 8];
        return { width, height, format: 'JPEG' };
      }
      const len = (bytes[offset + 2] << 8) | bytes[offset + 3];
      if (len < 2) break;
      offset += 2 + len;
    }
  }
  return null;
}

export async function checkDocxCompliance(
  arrayBuffer: ArrayBuffer,
  options: CheckerOptions,
): Promise<ComplianceReport> {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error('File tidak valid: word/document.xml tidak ditemukan di dalam arsip .docx.');
  }

  const documentXml = await docXmlFile.async('string');
  const doc = parseXml(documentXml);

  const stylesFile = zip.file('word/styles.xml');
  const stylesDoc = stylesFile ? parseXml(await stylesFile.async('string')) : null;
  const styleDefaults = getDefaultStyleInfo(stylesDoc);

  const settingsFile = zip.file('word/settings.xml');
  const settingsXml = settingsFile ? await settingsFile.async('string') : '';
  const mirrorMarginsEnabled = /<w:mirrorMargins\b/i.test(settingsXml);

  // Inspect headers & footers for PAGE numbering
  let hasPageField = false;
  let headerFooterFilesCount = 0;
  for (const path of Object.keys(zip.files)) {
    if (/^word\/(header|footer)\d*\.xml$/i.test(path)) {
      headerFooterFilesCount++;
      const xml = await zip.files[path].async('string');
      if (/\bPAGE\b/i.test(xml) || /w:pgNum/i.test(xml)) {
        hasPageField = true;
      }
    }
  }

  const checks: CheckItem[] = [];
  const marginSpec = PPTA_SPECS.margins[options.marginMode];
  const spacingSpec = PPTA_SPECS.spacing[options.spacingMode];
  const templateSpec = PPTA_TEMPLATES[options.templateId];

  // 1. PAPER SIZE & MARGINS
  const sectPrs = getElementsByWName(doc, 'sectPr');
  let paperPassCount = 0;
  let paperChecked = 0;
  let lastPaperText = 'Tidak terdeteksi';
  let marginPassCount = 0;
  let marginChecked = 0;
  let lastMarginText = 'Tidak terdeteksi';
  const marginIssues: string[] = [];
  const marginFindings: IssueLocation[] = [];
  let hasRomanNumFmt = false;
  let hasDecimalNumFmt = false;

  for (let i = 0; i < sectPrs.length; i++) {
    const sectPr = sectPrs[i];
    const pgSz = getDirectChildByLocalName(sectPr, 'pgSz');
    if (pgSz) {
      const w = Number(getWAttr(pgSz, 'w') || 0);
      const h = Number(getWAttr(pgSz, 'h') || 0);
      if (w > 0 && h > 0) {
        paperChecked++;
        const wCm = twipsToCm(w);
        const hCm = twipsToCm(h);
        lastPaperText = `${wCm} × ${hCm} cm`;
        const isPortraitA4 =
          Math.abs(wCm - PPTA_SPECS.paper.widthCm) <= PPTA_SPECS.paper.toleranceCm &&
          Math.abs(hCm - PPTA_SPECS.paper.heightCm) <= PPTA_SPECS.paper.toleranceCm;
        const isLandscapeA4 =
          Math.abs(wCm - PPTA_SPECS.paper.heightCm) <= PPTA_SPECS.paper.toleranceCm &&
          Math.abs(hCm - PPTA_SPECS.paper.widthCm) <= PPTA_SPECS.paper.toleranceCm;
        if (isPortraitA4 || isLandscapeA4) paperPassCount++;
      }
    }

    const pgMar = getDirectChildByLocalName(sectPr, 'pgMar');
    if (pgMar) {
      marginChecked++;
      const top = twipsToCm(Number(getWAttr(pgMar, 'top') || 0));
      const bottom = twipsToCm(Number(getWAttr(pgMar, 'bottom') || 0));
      const left = twipsToCm(Number(getWAttr(pgMar, 'left') || 0));
      const gutter = twipsToCm(Number(getWAttr(pgMar, 'gutter') || 0));
      const effectiveLeft = Number((left + gutter).toFixed(2));
      const right = twipsToCm(Number(getWAttr(pgMar, 'right') || 0));
      lastMarginText =
        gutter > 0
          ? `Atas ${top} | Bawah ${bottom} | Dalam ${effectiveLeft} (${left}+gutter ${gutter}) | Luar ${right} cm`
          : `Atas ${top} | Bawah ${bottom} | Kiri/Dalam ${left} | Kanan/Luar ${right} cm`;

      const tol = 0.2;
      if (
        Math.abs(top - marginSpec.topCm) <= tol &&
        Math.abs(bottom - marginSpec.bottomCm) <= tol &&
        Math.abs(effectiveLeft - marginSpec.leftCm) <= tol &&
        Math.abs(right - marginSpec.rightCm) <= tol
      ) {
        marginPassCount++;
      } else {
        marginIssues.push(`Halaman/Bagian ${i + 1}: Atas ${top}, Bawah ${bottom}, Kiri ${effectiveLeft}, Kanan ${right} cm`);
        if (marginFindings.length < 15) {
          marginFindings.push({
            checkId: 'margins',
            sectionIndex: i,
            label: `Margin bagian ${i + 1}: ${effectiveLeft}-${right}-${top}-${bottom} cm`,
            textSnippet: '',
          });
        }
      }
    }

    const pgNumType = getDirectChildByLocalName(sectPr, 'pgNumType');
    const fmt = getWAttr(pgNumType, 'fmt');
    if (fmt === 'lowerRoman') hasRomanNumFmt = true;
    if (fmt === 'decimal' || !fmt) hasDecimalNumFmt = true;
  }

  checks.push({
    id: 'paper-size',
    category: 'Halaman & Margin',
    title: 'Ukuran Kertas A4 (21.0 × 29.7 cm)',
    status: paperChecked > 0 && paperPassCount === paperChecked ? 'pass' : 'fail',
    weight: 8,
    expected: 'A4 (21.0 × 29.7 cm), HVS 80 gr',
    actual: paperChecked > 0 ? lastPaperText : 'Tidak ada definisi ukuran kertas',
    recommendation: 'Ubah ukuran kertas seluruh section menjadi A4 (21.0 × 29.7 cm).',
    autoFixable: true,
  });

  const mirrorOk = !marginSpec.mirror || mirrorMarginsEnabled;
  checks.push({
    id: 'margins',
    category: 'Halaman & Margin',
    title: `Margin (${marginSpec.leftCm}-${marginSpec.rightCm}-${marginSpec.topCm}-${marginSpec.bottomCm} cm)${marginSpec.mirror ? ' & Mirror Bolak-Balik' : ''}`,
    status:
      marginChecked > 0 && marginPassCount === marginChecked && mirrorOk
        ? 'pass'
        : marginPassCount > 0
          ? 'warning'
          : 'fail',
    weight: 10,
    expected: `Atas ${marginSpec.topCm}, Bawah ${marginSpec.bottomCm}, Kiri/Dalam ${marginSpec.leftCm}, Kanan/Luar ${marginSpec.rightCm} cm${marginSpec.mirror ? ' (Mirror Margins aktif)' : ''}`,
    actual: `${lastMarginText}${mirrorMarginsEnabled ? ' • Mirror ON' : ' • Mirror OFF'}`,
    recommendation:
      'Sesuaikan margin semua section sesuai Suplemen 1 PPTA 2026 (Dalam 4 cm, Luar/Atas/Bawah 3 cm, cetak bolak-balik/mirror).',
    autoFixable: true,
    samples: [
      ...marginIssues.slice(0, 3),
      ...(marginSpec.mirror && !mirrorMarginsEnabled
        ? ['Pengaturan cetak bolak-balik (Mirror Margins) belum aktif']
        : []),
    ],
    findings: marginFindings,
  });

  // 2. WALK ALL PARAGRAPHS
  const allParagraphs = getElementsByWName(doc, 'p');
  const fontCounts = new Map<string, number>();
  const bodySizeCounts = new Map<number, number>();
  const lineSpacingValues: number[] = [];

  let totalWords = 0;
  let bodyWordCountExclBib = 0;
  let bodyParagraphCount = 0;
  let justifiedBodyCount = 0;
  let indentedBodyCount = 0;
  let chapterHeadingCount = 0;
  let chapterHeadingValidCount = 0;

  const babPrefixViolations: string[] = [];
  const chapterSizeViolations: string[] = [];
  const subheadingNumberViolations: string[] = [];
  const level4HeadingViolations: string[] = [];
  const citationViolations: string[] = [];
  const captionViolations: string[] = [];
  const supplement4Violations: string[] = [];
  const eydViolations: string[] = [];
  const findingsByCheck = new Map<string, IssueLocation[]>();
  const addFinding = (f: IssueLocation) => {
    const arr = findingsByCheck.get(f.checkId) || [];
    if (arr.length < 25) {
      arr.push(f);
      findingsByCheck.set(f.checkId, arr);
    }
  };
  let nonItalicEtAlCount = 0;
  const extractedHeadings: string[] = [];
  const nonEmptyTexts: string[] = [];

  // Cross-check citations vs bibliography
  const inTextCitedKeys = new Set<string>();
  const bibEntriesLines: string[] = [];

  // Section tracking
  let inBibliography = false;
  let inAppendixOrBio = false;
  let inAbstractPrimary = false;
  let inAbstractForeign = false;
  let inHighlights = false;
  let inGraphicalAbstract = false;
  let inToc = false;
  let inApproval = false;
  let inMainBody = false;
  let inTujuanSub = false;
  let seenFirstMajorHeading = false;

  const abstractPrimaryParas: string[] = [];
  let abstractForeignTotalRuns = 0;
  let abstractForeignItalicRuns = 0;
  let keywordsLine = '';
  const highlightPoints: string[] = [];
  let graphicalAbstractTitleCandidate = '';
  let detectedCoverTitle = '';

  for (let idx = 0; idx < allParagraphs.length; idx++) {
    const p = allParagraphs[idx];
    const inTable = isInsideTable(p);
    const text = getParagraphText(p);
    const trimmed = text.trim();

    if (trimmed) {
      const wc = countWords(trimmed);
      totalWords += wc;
      nonEmptyTexts.push(trimmed);
      if (inMainBody && !inBibliography && !inAppendixOrBio) {
        bodyWordCountExclBib += wc;
      }
      // Capture likely cover title from first 12 lines (longest uppercase or title line)
      if (
        !seenFirstMajorHeading &&
        idx < 12 &&
        !/^(INSTITUT PERTANIAN BOGOR|IPB UNIVERSITY|BOGOR|SKRIPSI|TESIS|DISERTASI|UNDERGRADUATE|MASTER|DISSERTATION|FAKULTAS|SEKOLAH|DEPARTEMEN|PROGRAM STUDI|20\d\d|[A-Z]\d{8,})$/i.test(
          trimmed,
        ) &&
        trimmed.length > detectedCoverTitle.length &&
        trimmed.length >= 20
      ) {
        detectedCoverTitle = trimmed;
      }
    }

    const styleId = getParagraphStyleId(p);
    const pPrForRole = getDirectChildByLocalName(p, 'pPr');
    const hasHeading1Style = styleId.toLowerCase().includes('heading1') || styleId === '1';
    const hasPageBreakBefore = Boolean(
      pPrForRole && getDirectChildByLocalName(pPrForRole, 'pageBreakBefore'),
    );
    const jcForRole = pPrForRole
      ? getWAttr(getDirectChildByLocalName(pPrForRole, 'jc'), 'val')
      : null;

    let role = inTable
      ? 'body'
      : classifyParagraph(trimmed, styleId, inBibliography, idx, seenFirstMajorHeading);

    // Also recognize EN & 2026 specific major headings
    if (
      !inTable &&
      /^(SOROTAN|HIGHLIGHTS|ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY|RINGKASAN|SUMMARY|PREFACE|FOREWORD|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES)|REFERENCES|APPENDICES|BIOGRAPHY|DECLARATION\s+ON\b.*|PERNYATAAN\s+MENGENAI\b.*)$/i.test(
        trimmed,
      )
    ) {
      role = 'front_back_heading';
    }
    if (
      !inTable &&
      ((hasHeading1Style && Boolean(pPrForRole && getDirectChildByLocalName(pPrForRole, 'numPr'))) ||
        /^(?:CHAPTER\s+)?([IVX]{1,4})[\.\s]+(INTRODUCTION|LITERATURE\s+REVIEW|METHODS?|RESULTS?\s+AND\s+DISCUSSION.*|CONCLUSIONS?.*|GENERAL\s+DISCUSSION|GENERAL\s+CONCLUSIONS?.*|TOPIC\s+TITLE.*|SOFTWARE\s+DESCRIPTION|PHYSICAL\s+PROTOTYPE\s+DESCRIPTION|DESIGN\s+DESCRIPTION|BUSINESS\s+PLAN\s+DESCRIPTION|POLICY\s+BRIEF\s+DESCRIPTION|MULTIMEDIA\s+PRODUCT\s+DESCRIPTION|CASE\s+DESCRIPTION.*|DESKRIPSI\s+.*)$/i.test(
          trimmed,
        ))
    ) {
      role = 'chapter_heading';
    }

    if (
      inToc &&
      (role === 'front_back_heading' || role === 'chapter_heading') &&
      !hasHeading1Style &&
      !hasPageBreakBefore &&
      jcForRole !== 'center'
    ) {
      role = 'cover_meta';
    }

    if (role === 'front_back_heading' || role === 'chapter_heading') {
      seenFirstMajorHeading = true;
      extractedHeadings.push(trimmed);
      inBibliography = /^(DAFTAR\s+PUSTAKA|REFERENCES)$/i.test(trimmed);
      inAppendixOrBio = /^(LAMPIRAN|APPENDICES|RIWAYAT\s+HIDUP|BIOGRAPHY)$/i.test(trimmed);
      inToc = /^(DAFTAR\s+(ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(TABLES|FIGURES|APPENDICES))$/i.test(trimmed);
      inApproval = /^(LEMBAR|HALAMAN)\s+PENGESAHAN$/i.test(trimmed);

      const isPrimaryAbs =
        options.language === 'id'
          ? /^(ABSTRAK|RINGKASAN)$/i.test(trimmed)
          : /^(ABSTRACT|SUMMARY)$/i.test(trimmed);
      const isForeignAbs =
        options.language === 'id'
          ? /^(ABSTRACT|SUMMARY)$/i.test(trimmed)
          : /^(ABSTRAK|RINGKASAN)$/i.test(trimmed);

      inAbstractPrimary = isPrimaryAbs;
      inAbstractForeign = isForeignAbs;
      inHighlights = /^(SOROTAN|HIGHLIGHTS)$/i.test(trimmed);
      inGraphicalAbstract = /^(ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY)$/i.test(trimmed);

      if (role === 'chapter_heading') {
        inMainBody = true;
        inHighlights = false;
        inGraphicalAbstract = false;
        inAbstractPrimary = false;
        inAbstractForeign = false;
      }
    } else if (trimmed) {
      if (/^(tim\s+penguji|examiner\s+panel|penguji\s+luar\s+komisi|disetujui\s+oleh|approved\s+by)/i.test(trimmed)) {
        inApproval = true;
        inAbstractPrimary = false;
        inAbstractForeign = false;
        inHighlights = false;
        inGraphicalAbstract = false;
      }
      if (inBibliography) {
        bibEntriesLines.push(trimmed);
      }
      if (inAbstractPrimary) {
        if (/^(kata\s+kunci|keywords)\s*[:：]/i.test(trimmed)) {
          keywordsLine = trimmed;
          inAbstractPrimary = false;
        } else {
          abstractPrimaryParas.push(trimmed);
        }
      }
      if (inHighlights) {
        if (!/dibimbing\s+oleh|supervised\s+by/i.test(trimmed) && trimmed.length >= 15) {
          highlightPoints.push(trimmed);
        }
      }
      if (
        inGraphicalAbstract &&
        !inTable &&
        !trimmed.startsWith('[') &&
        !graphicalAbstractTitleCandidate &&
        trimmed.length >= 6 &&
        trimmed.length <= 120
      ) {
        graphicalAbstractTitleCandidate = trimmed;
      }
    }

    const isMetaLineInSection =
      inToc ||
      inApproval ||
      inHighlights ||
      inGraphicalAbstract ||
      /^(kata\s+kunci|keywords)\s*[:：]/i.test(trimmed) ||
      /dibimbing\s+oleh|supervised\s+by|tim\s+penguji|examiner\s+panel|hak\s+cipta|copyright\s+by|tanggal\s+ujian|exam\s+date/i.test(
        trimmed,
      ) ||
      /^\(tip\s+microsoft\s+word/i.test(trimmed) ||
      /^(lampiran|appendix)\s+\d+/i.test(trimmed);

    // Collect run fonts, sizes, italics
    const runs = getElementsByWName(p, 'r');
    const paragraphRunSizes: number[] = [];
    let paraForeignFont: string | null = null;
    let paraWrongBodySize: number | null = null;

    for (const r of runs) {
      const rText = getElementsByWName(r, 't')
        .map((t) => t.textContent || '')
        .join('')
        .trim();
      if (!rText) continue;

      const styleKey = styleId.toLowerCase();
      const inheritedStyleFont =
        styleDefaults.styleFontMap.get(styleKey) ||
        styleDefaults.styleFontMap.get(`${styleKey}char`) ||
        null;
      const inheritedStyleSize =
        styleDefaults.styleSizeMap.get(styleKey) ||
        styleDefaults.styleSizeMap.get(`${styleKey}char`) ||
        null;

      const rPr = getDirectChildByLocalName(r, 'rPr');
      const rFonts = rPr ? getDirectChildByLocalName(rPr, 'rFonts') : null;
      const fontName =
        getWAttr(rFonts, 'ascii') ||
        getWAttr(rFonts, 'hAnsi') ||
        getWAttr(rFonts, 'cs') ||
        inheritedStyleFont ||
        styleDefaults.defaultFont ||
        'Calibri (default Word)';
      fontCounts.set(fontName, (fontCounts.get(fontName) || 0) + 1);
      if (
        !paraForeignFont &&
        !fontName.toLowerCase().includes('times new roman') &&
        !fontName.toLowerCase().includes('courier new') &&
        !fontName.toLowerCase().includes('cambria math')
      ) {
        paraForeignFont = fontName;
      }

      const sz = rPr ? getDirectChildByLocalName(rPr, 'sz') : null;
      const szVal = getWAttr(sz, 'val');
      const pt = szVal
        ? halfPointsToPt(Number(szVal))
        : inheritedStyleSize || styleDefaults.defaultSizePt || 11;
      paragraphRunSizes.push(pt);

      if (role === 'body' && !inTable && !isMetaLineInSection) {
        bodySizeCounts.set(pt, (bodySizeCounts.get(pt) || 0) + 1);
        if (paraWrongBodySize === null && Math.abs(pt - 12) > 0.5 && trimmed.length >= 25) {
          paraWrongBodySize = pt;
        }
      }

      if (
        inAbstractForeign &&
        !inTable &&
        !inApproval &&
        trimmed.length >= 40 &&
        !/dibimbing|supervised|keywords|kata\s+kunci/i.test(trimmed)
      ) {
        abstractForeignTotalRuns++;
        const iEl = rPr ? getDirectChildByLocalName(rPr, 'i') : null;
        if (iEl && getWAttr(iEl, 'val') !== '0') {
          abstractForeignItalicRuns++;
        }
      }
    }

    if (paraForeignFont && !inTable && trimmed.length >= 8) {
      addFinding({
        checkId: 'font-family',
        label: `Huruf ${paraForeignFont} (seharusnya Times New Roman)`,
        textSnippet: trimmed.slice(0, 90),
      });
    }
    if (paraWrongBodySize !== null) {
      addFinding({
        checkId: 'body-font-size',
        label: `Ukuran huruf ${paraWrongBodySize} pt (seharusnya 12 pt)`,
        textSnippet: trimmed.slice(0, 90),
      });
    }

    // Chapter heading checks
    if (role === 'chapter_heading' && !inTable) {
      chapterHeadingCount++;
      if (/^(BAB|CHAPTER)\s+/i.test(trimmed)) {
        babPrefixViolations.push(trimmed);
        addFinding({
          checkId: 'chapter-format',
          label: 'Judul bab tidak perlu awalan BAB/CHAPTER',
          textSnippet: trimmed.slice(0, 90),
          matchTerm: trimmed.match(/^(?:BAB|CHAPTER)\b/i)?.[0],
        });
      }
      const isUppercase = trimmed === trimmed.toUpperCase();
      const has14pt = paragraphRunSizes.some((pt) => Math.abs(pt - 14) <= 0.5);
      if (isUppercase && has14pt && !/^(BAB|CHAPTER)\s+/i.test(trimmed)) {
        chapterHeadingValidCount++;
      } else if (!has14pt || !isUppercase) {
        chapterSizeViolations.push(
          `"${trimmed}" (font ${paragraphRunSizes[0] ?? '?'}pt${!isUppercase ? ', belum KAPITAL' : ''})`,
        );
        addFinding({
          checkId: 'chapter-format',
          label: `Judul bab ${paragraphRunSizes[0] ?? '?'} pt${!isUppercase ? ', belum huruf kapital' : ' (seharusnya 14 pt)'}`,
          textSnippet: trimmed.slice(0, 90),
        });
      }
    }

    // Subheading numbering checks (PPTA 2026 Suplemen 1: max 3 levels, no trailing dot after number)
    if (role === 'subheading' && !inTable && !inToc) {
      if (/^\d+\.\d+\.\d+\.\d+/.test(trimmed)) {
        level4HeadingViolations.push(
          `"${trimmed.slice(0, 60)}" → Pengebaban maks. 3 tingkat (dilarang level 4 seperti 1.1.1.1; gunakan a, b, c / 1), 2))`,
        );
        addFinding({
          checkId: 'chapter-format',
          label: 'Subjudul melebihi 3 tingkat (dilarang 1.1.1.1)',
          textSnippet: trimmed.slice(0, 90),
          matchTerm: trimmed.match(/^\d+\.\d+\.\d+\.\d+/)?.[0],
        });
      } else if (/^\d+\.\d+(?:\.\d+)?[\.\:]\s+/.test(trimmed)) {
        subheadingNumberViolations.push(
          `"${trimmed.slice(0, 60)}" → Penomoran subbab/sub-subbab tanpa titik di akhir angka (mis. "1.1 Latar Belakang")`,
        );
        addFinding({
          checkId: 'chapter-format',
          label: 'Hapus titik di belakang nomor subbab',
          textSnippet: trimmed.slice(0, 90),
          matchTerm: trimmed.match(/^\d+\.\d+(?:\.\d+)?[\.\:]/)?.[0],
        });
      }
    }

    // Body paragraph spacing, indent, justification checks
    if (
      role === 'body' &&
      !inTable &&
      !isListParagraph(p) &&
      !isMetaLineInSection &&
      trimmed.length >= 60
    ) {
      bodyParagraphCount++;
      const pPr = getDirectChildByLocalName(p, 'pPr');
      const jc = pPr ? getWAttr(getDirectChildByLocalName(pPr, 'jc'), 'val') : null;
      if (jc === 'both') {
        justifiedBodyCount++;
      } else {
        addFinding({
          checkId: 'paragraph-indent-justify',
          label: 'Paragraf belum rata kiri-kanan',
          textSnippet: trimmed.slice(0, 90),
        });
      }

      const ind = pPr ? getDirectChildByLocalName(pPr, 'ind') : null;
      const firstLine = Number(getWAttr(ind, 'firstLine') || 0);
      if (firstLine >= 400 && firstLine <= 750) {
        indentedBodyCount++;
      } else if (jc === 'both') {
        addFinding({
          checkId: 'paragraph-indent-justify',
          label: 'Baris pertama belum menjorok 1 cm',
          textSnippet: trimmed.slice(0, 90),
        });
      }

      const spacing = pPr ? getDirectChildByLocalName(pPr, 'spacing') : null;
      const lineStr = getWAttr(spacing, 'line');
      const lineVal = lineStr ? Number(lineStr) : styleDefaults.defaultLineVal || 276;
      lineSpacingValues.push(lineVal);
      if (Math.abs(lineVal - spacingSpec.lineValue) > 25) {
        addFinding({
          checkId: 'line-spacing',
          label: `Spasi ${(lineVal / 240).toFixed(2)} (seharusnya ${spacingSpec.multiplier})`,
          textSnippet: trimmed.slice(0, 90),
        });
      }
    }

    // Citation & Supplement 4 checks on body paragraphs
    if (!inBibliography && !inToc && !inApproval && trimmed.length > 15) {
      // Collect valid parenthetical citations for cross-check with Daftar Pustaka
      for (const m of trimmed.matchAll(/\(([A-Z][A-Za-zÀ-ÿ\-]+)(?:\s+(?:dan|and)\s+[A-Z][A-Za-zÀ-ÿ\-]+|\s+et\s+al\.)?\s+((?:19|20)\d{2}[a-z]?)\)/g)) {
        inTextCitedKeys.add(`${m[1].toLowerCase()}|${m[2]}`);
      }

      const commaYearMatches = trimmed.match(/\([A-Z][A-Za-zÀ-ÿ\s.\-&]+,\s*(?:19|20)\d{2}[a-z]?\)/g);
      if (commaYearMatches) {
        for (const m of commaYearMatches) {
          citationViolations.push(`${m} → hilangkan koma sebelum tahun`);
          addFinding({
            checkId: 'citations-cse',
            label: `Hilangkan koma sebelum tahun: ${m}`,
            textSnippet: trimmed.slice(0, 90),
            matchTerm: m,
          });
        }
      }
      const dkkMatches = trimmed.match(/\b[A-Z][A-Za-zÀ-ÿ]+\s+dkk\.?\s*\(?(?:19|20)\d{2}\)?/g);
      if (dkkMatches) {
        for (const m of dkkMatches) {
          citationViolations.push(`"${m}" → PPTA IPB memakai "et al.", bukan "dkk."`);
          addFinding({
            checkId: 'citations-cse',
            label: `Ganti "dkk." menjadi "et al.": ${m}`,
            textSnippet: trimmed.slice(0, 90),
            matchTerm: m,
          });
        }
      }
      const ampMatches = trimmed.match(/\([A-Z][A-Za-zÀ-ÿ]+\s*&\s*[A-Z][A-Za-zÀ-ÿ]+[^)]*(?:19|20)\d{2}\)/g);
      if (ampMatches) {
        for (const m of ampMatches) {
          citationViolations.push(
            `${m} → gunakan "${options.language === 'id' ? 'dan' : 'and'}", bukan "&"`,
          );
          addFinding({
            checkId: 'citations-cse',
            label: `Ganti "&" dengan "${options.language === 'id' ? 'dan' : 'and'}": ${m}`,
            textSnippet: trimmed.slice(0, 90),
            matchTerm: m,
          });
        }
      }

      if (role === 'subheading') {
        inTujuanSub = /tujuan|objective/i.test(trimmed);
      }

      // Supplement 4 & EYD V checks (numbers, SI units, symbols, academic Indonesian)
      if (!inTable && role === 'body') {
        const s4 = detectSupplement4Violations(trimmed, options.language);
        if (s4.length > 0) {
          supplement4Violations.push(...s4);
          const quotedTerm = s4[0].match(/^"([^"]+)"/)?.[1];
          addFinding({
            checkId: 'supplement-4-numbers-si',
            label: s4[0].replace(/^"[^"]+"\s*→\s*/, ''),
            textSnippet: trimmed.slice(0, 90),
            matchTerm: quotedTerm,
          });
        }
        if (options.language === 'id' && inMainBody && !inAppendixOrBio) {
          const eyd = detectEydAndAcademicStyleViolations(trimmed, inTujuanSub);
          if (eyd.length > 0) {
            eydViolations.push(...eyd);
            const quotedWord = eyd[0].match(/"([^"]+)"/)?.[1];
            addFinding({
              checkId: 'eyd-academic-style',
              label: eyd[0],
              textSnippet: trimmed.slice(0, 90),
              matchTerm: quotedWord && !quotedWord.includes('/') ? quotedWord : undefined,
            });
          }
        }
      }
      // Check non-italic "et al." in runs
      if (/\bet\s+al\./i.test(trimmed)) {
        for (const r of runs) {
          const rt = getElementsByWName(r, 't').map((t) => t.textContent || '').join('');
          if (/\bet\s+al\./i.test(rt)) {
            const rPr = getDirectChildByLocalName(r, 'rPr');
            const iEl = rPr ? getDirectChildByLocalName(rPr, 'i') : null;
            if (!iEl || getWAttr(iEl, 'val') === '0') {
              nonItalicEtAlCount++;
              addFinding({
                checkId: 'eyd-academic-style',
                label: '"et al." belum dicetak miring',
                textSnippet: trimmed.slice(0, 90),
                matchTerm: 'et al.',
              });
            }
          }
        }
      }
    }

    // Caption checks (Suplemen 5 & 6)
    if ((role === 'caption_table' || role === 'caption_figure') && !inTable) {
      if (/^(Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?[\.\:]/i.test(trimmed)) {
        captionViolations.push(
          `"${trimmed.slice(0, 65)}" → PPTA IPB tidak memakai titik/titik dua setelah nomor`,
        );
        addFinding({
          checkId: 'captions-format',
          label: 'Hapus tanda titik setelah nomor Tabel/Gambar',
          textSnippet: trimmed.slice(0, 90),
          matchTerm: trimmed.match(/^(?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?[\.\:]/i)?.[0],
        });
      }
      if (role === 'caption_table' && /\.$/.test(trimmed)) {
        captionViolations.push(
          `"${trimmed.slice(0, 65)}" → Judul tabel berupa frasa tanpa titik di akhir (Suplemen 5)`,
        );
        addFinding({
          checkId: 'captions-format',
          label: 'Judul tabel tidak diakhiri titik',
          textSnippet: trimmed.slice(0, 90),
        });
      }
    }
  }

  // 3. FONT CHECK (Times New Roman + allowed Courier New for computer output)
  const totalRuns = Array.from(fontCounts.values()).reduce((a, b) => a + b, 0);
  const validFontRuns = Array.from(fontCounts.entries())
    .filter(
      ([name]) =>
        name.toLowerCase().includes('times new roman') ||
        name.toLowerCase().includes('courier new') ||
        name.toLowerCase().includes('cambria math'),
    )
    .reduce((acc, [, count]) => acc + count, 0);
  const tnrRatio = totalRuns > 0 ? validFontRuns / totalRuns : 0;
  const detectedFonts = Array.from(fontCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([name]) => name);
  const foreignFonts = detectedFonts.filter(
    (f) =>
      !f.toLowerCase().includes('times new roman') &&
      !f.toLowerCase().includes('courier new') &&
      !f.toLowerCase().includes('cambria math'),
  );

  checks.push({
    id: 'font-family',
    category: 'Tipografi & Spasi',
    title: 'Jenis Huruf Times New Roman (Toleransi Courier New 11pt utk Kode)',
    status: tnrRatio >= 0.96 ? 'pass' : tnrRatio >= 0.7 ? 'warning' : 'fail',
    weight: 9,
    expected: 'Times New Roman (Courier New 11 pt khusus keluaran komputer)',
    actual:
      totalRuns > 0
        ? `${Math.round(tnrRatio * 100)}% sesuai (${detectedFonts.slice(0, 3).join(', ')})`
        : 'Tidak ada teks terdeteksi',
    recommendation:
      foreignFonts.length > 0
        ? `Ganti font non-PPTA (${foreignFonts.slice(0, 4).join(', ')}) menjadi Times New Roman.`
        : 'Jenis huruf sudah konsisten sesuai PPTA 2026.',
    autoFixable: true,
    samples: foreignFonts.length > 0 ? [`Font asing: ${foreignFonts.join(', ')}`] : undefined,
  });

  // 4. BODY FONT SIZE (12 pt)
  const totalBodyRuns = Array.from(bodySizeCounts.values()).reduce((a, b) => a + b, 0);
  const body12Runs = bodySizeCounts.get(12) || 0;
  const body12Ratio = totalBodyRuns > 0 ? body12Runs / totalBodyRuns : 0;
  const dominantBodySize =
    Array.from(bodySizeCounts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] ||
    styleDefaults.defaultSizePt ||
    11;

  checks.push({
    id: 'body-font-size',
    category: 'Tipografi & Spasi',
    title: 'Ukuran Huruf Badan Teks (12 pt)',
    status: body12Ratio >= 0.9 ? 'pass' : body12Ratio >= 0.65 ? 'warning' : 'fail',
    weight: 7,
    expected: '12 pt untuk seluruh badan teks utama',
    actual: `${Math.round(body12Ratio * 100)}% berukuran 12 pt (dominan: ${dominantBodySize} pt)`,
    recommendation: 'Setel ukuran huruf seluruh teks isi menjadi 12 pt.',
    autoFixable: true,
  });

  // 5. LINE SPACING
  const avgLineVal =
    lineSpacingValues.length > 0
      ? Math.round(lineSpacingValues.reduce((a, b) => a + b, 0) / lineSpacingValues.length)
      : styleDefaults.defaultLineVal || 276;
  const avgMultiplier = Number((avgLineVal / 240).toFixed(2));
  const spacingDiff = Math.abs(avgLineVal - spacingSpec.lineValue);

  checks.push({
    id: 'line-spacing',
    category: 'Tipografi & Spasi',
    title: `Jarak Baris / Spasi (${spacingSpec.multiplier} spasi)`,
    status: spacingDiff <= 25 ? 'pass' : spacingDiff <= 60 ? 'warning' : 'fail',
    weight: 8,
    expected: `${spacingSpec.multiplier} spasi (${spacingSpec.label})`,
    actual: `Rata-rata ${avgMultiplier} spasi pada paragraf isi`,
    recommendation: `Atur spasi baris badan teks menjadi ${spacingSpec.multiplier} spasi dengan before/after 0 pt.`,
    autoFixable: true,
  });

  // 6. PARAGRAPH JUSTIFY & 1 CM INDENT
  const justifyRatio = bodyParagraphCount > 0 ? justifiedBodyCount / bodyParagraphCount : 0;
  const indentRatio = bodyParagraphCount > 0 ? indentedBodyCount / bodyParagraphCount : 0;

  checks.push({
    id: 'paragraph-indent-justify',
    category: 'Tipografi & Spasi',
    title: 'Paragraf Rata Kanan-Kiri (Justify) & Indentasi 1 cm',
    status:
      bodyParagraphCount === 0
        ? 'warning'
        : justifyRatio >= 0.85 && indentRatio >= 0.75
          ? 'pass'
          : justifyRatio >= 0.5 || indentRatio >= 0.5
            ? 'warning'
            : 'fail',
    weight: 7,
    expected: 'Justify & baris pertama menjorok 1 cm (bertingkat +0.5 cm)',
    actual:
      bodyParagraphCount > 0
        ? `${Math.round(justifyRatio * 100)}% Justify, ${Math.round(indentRatio * 100)}% indentasi 1 cm`
        : 'Belum ada paragraf isi panjang untuk dianalisis',
    recommendation: 'Atur rata kiri-kanan (Justify) dan indentasi baris pertama 1 cm pada paragraf isi.',
    autoFixable: true,
  });

  // 7. CHAPTER & SUBHEADING FORMAT (Max 3 levels, no "BAB", no trailing dot after subheading numbers)
  const hasSubheadingErrors =
    subheadingNumberViolations.length > 0 || level4HeadingViolations.length > 0;
  checks.push({
    id: 'chapter-format',
    category: 'Struktur PPTA 2026',
    title: 'Format Judul Bab & Penomoran Subbab (Maks. 3 Tingkat, Tanpa Titik)',
    status:
      chapterHeadingCount === 0
        ? 'warning'
        : babPrefixViolations.length === 0 &&
            chapterHeadingValidCount === chapterHeadingCount &&
            !hasSubheadingErrors
          ? 'pass'
          : babPrefixViolations.length > 0 || level4HeadingViolations.length > 0
            ? 'fail'
            : 'warning',
    weight: 6,
    expected:
      options.language === 'id'
        ? 'Bab: "I PENDAHULUAN" (14 pt Bold); Subbab: "1.1 ..." (Bold); Sub-subbab: "1.1.1 ..." (Non-bold); maks. 3 tingkat tanpa titik'
        : 'Chapter: "I INTRODUCTION" (14 pt Bold); Subheading: "1.1 ..." (Bold); Level 3: "1.1.1 ..." (Non-bold); max 3 levels without trailing dot',
    actual:
      chapterHeadingCount === 0
        ? 'Belum terdeteksi judul bab standar'
        : `${chapterHeadingValidCount}/${chapterHeadingCount} judul bab sesuai${subheadingNumberViolations.length > 0 ? ` • ${subheadingNumberViolations.length} nomor subbab bertitik` : ''}${level4HeadingViolations.length > 0 ? ` • ${level4HeadingViolations.length} subjudul level 4` : ''}`,
    recommendation:
      'Hapus awalan "BAB"/"CHAPTER", hilangkan titik di akhir nomor subbab (1.1. → 1.1), dan batasi pengebaban maksimal 3 tingkat (gunakan a, b, c / 1) untuk rincian).',
    autoFixable: true,
    samples: [
      ...babPrefixViolations.map((b) => `Pakai awalan BAB/CHAPTER: ${b}`),
      ...level4HeadingViolations,
      ...subheadingNumberViolations,
      ...chapterSizeViolations,
    ].slice(0, 6),
  });

  // 8. REQUIRED SECTIONS FOR SELECTED 2026 TEMPLATE
  const fullJoinedText = nonEmptyTexts.join('\n');
  const requiredSections =
    options.language === 'id' ? templateSpec.requiredSectionsId : templateSpec.requiredSectionsEn;
  const missingSections: string[] = [];
  const presentSections: string[] = [];
  for (const sec of requiredSections) {
    if (sec.aliases.test(fullJoinedText)) presentSections.push(sec.label);
    else missingSections.push(sec.label);
  }
  const secRatio = requiredSections.length > 0 ? presentSections.length / requiredSections.length : 1;

  checks.push({
    id: 'required-sections',
    category: 'Struktur PPTA 2026',
    title: `Kelengkapan Struktur ${templateSpec.shortLabel} (${options.language.toUpperCase()})`,
    status: secRatio >= 0.9 ? 'pass' : secRatio >= 0.55 ? 'warning' : 'fail',
    weight: 8,
    expected: `${requiredSections.length} bagian resmi PPTA 2026`,
    actual: `${presentSections.length}/${requiredSections.length} bagian ditemukan`,
    recommendation:
      missingSections.length > 0
        ? `Tambahkan bagian yang belum ditemukan: ${missingSections.join(', ')}.`
        : 'Seluruh bagian wajib templat PPTA 2026 telah tersedia.',
    autoFixable: false,
    samples: missingSections.length > 0 ? missingSections.map((s) => `Belum ditemukan: ${s}`) : undefined,
  });

  // 9. NEW 2026: AI DECLARATION & IPB COPYRIGHT PAGE
  const hasAiDeclaration =
    /kecerdasan\s+buatan|penggunaan\s+ai|artificial\s+intelligence|use\s+of\s+ai/i.test(fullJoinedText);
  const hasIpbCopyright =
    /hak\s+cipta\s+milik\s+ipb|copyright\s+by\s+ipb|melimpahkan\s+hak\s+cipta|transfer\s+the\s+copyright/i.test(
      fullJoinedText,
    );

  checks.push({
    id: 'ai-declaration-2026',
    category: 'AI, Sorotan & Abstrak',
    title: 'Deklarasi Penggunaan AI & Pelimpahan Hak Cipta (Wajib PPTA 2026)',
    status: hasAiDeclaration && hasIpbCopyright ? 'pass' : hasIpbCopyright ? 'warning' : 'fail',
    weight: 7,
    expected: 'Pernyataan penggunaan AI (menggunakan/tidak menggunakan) + Hak Cipta IPB',
    actual: `${hasAiDeclaration ? 'Deklarasi AI ada' : 'Deklarasi AI belum ada'} • ${hasIpbCopyright ? 'Hak Cipta IPB ada' : 'Hak Cipta belum ada'}`,
    recommendation:
      'Sematkan kalimat deklarasi penggunaan kecerdasan buatan (AI) pada halaman Pernyataan sesuai Suplemen 1 PPTA 2026.',
    autoFixable: false,
  });

  // 10. NEW 2026: TITLE LENGTH (<= 15 CONTENT WORDS) & WORD COUNT RANGE
  const titleContentWords = detectedCoverTitle
    ? countContentWordsExcludingPrepositions(detectedCoverTitle)
    : 0;
  const titleOk = titleContentWords === 0 || titleContentWords <= PPTA_SPECS.limits2026.titleMaxContentWords;
  checks.push({
    id: 'title-word-limit',
    category: 'Struktur PPTA 2026',
    title: 'Panjang Judul Sampul (Maks. 15 Kata Non-Preposisi) & Volume Kata',
    status: titleOk ? 'pass' : 'warning',
    weight: 4,
    expected: `Judul ≤ 15 kata (di luar kata depan/sambung); naskah final ${templateSpec.wordRange.min.toLocaleString('id-ID')}–${templateSpec.wordRange.max.toLocaleString('id-ID')} kata`,
    actual: `${titleContentWords > 0 ? `Judul terdeteksi ${titleContentWords} kata inti` : 'Judul sampul tidak terdeteksi'} • Isi ~${bodyWordCountExclBib.toLocaleString('id-ID')} kata`,
    recommendation:
      !titleOk
        ? `Ringkas judul sampul agar tidak melebihi 15 kata di luar kata depan/sambung (maks 3 baris segitiga terbalik).`
        : 'Panjang judul sudah mematuhi batas PPTA 2026.',
    autoFixable: false,
    samples: !titleOk ? [`Judul (${titleContentWords} kata inti): "${detectedCoverTitle}"`] : undefined,
  });

  // 11. NEW 2026: SOROTAN / HIGHLIGHTS & GRAPHICAL ABSTRACT
  const over100Points = highlightPoints.filter(
    (pt) => pt.length > PPTA_SPECS.limits2026.highlightsMaxCharsPerPoint,
  );
  const hasHighlightsOk =
    highlightPoints.length >= PPTA_SPECS.limits2026.highlightsMinPoints &&
    highlightPoints.length <= PPTA_SPECS.limits2026.highlightsMaxPoints * 2 && // allow bilingual ID+EN
    over100Points.length === 0;
  const gaTitleWords = graphicalAbstractTitleCandidate
    ? countContentWordsExcludingPrepositions(graphicalAbstractTitleCandidate)
    : 0;
  const gaOk =
    gaTitleWords === 0 || gaTitleWords <= PPTA_SPECS.limits2026.graphicalAbstractMaxTitleWords;

  checks.push({
    id: 'highlights-graphical-abstract',
    category: 'AI, Sorotan & Abstrak',
    title: 'Sorotan/Highlights & Abstrak Grafis (Opsional Sesuai Prodi)',
    status:
      highlightPoints.length > 0 && hasHighlightsOk && gaOk
        ? 'pass'
        : 'warning',
    weight: 3,
    expected: 'Jika digunakan: 3–5 poin Sorotan (≤100 karakter/poin) dan Judul Abstrak Grafis ≤6 kata inti',
    actual:
      highlightPoints.length === 0 && !graphicalAbstractTitleCandidate
        ? 'Tidak disertakan (opsional)'
        : `${highlightPoints.length} poin Sorotan${over100Points.length > 0 ? ` (${over100Points.length} > 100 kar.)` : ''}${graphicalAbstractTitleCandidate ? ` • Judul Grafis ${gaTitleWords} kata inti` : ''}`,
    recommendation:
      highlightPoints.length === 0 && !graphicalAbstractTitleCandidate
        ? 'Bagian ini bersifat opsional sesuai ketentuan program studi. Tambahkan jika diminta oleh prodi atau pembimbing.'
        : 'Pastikan Sorotan terdiri atas 3–5 poin (masing-masing maks 100 karakter termasuk spasi) dan judul Abstrak Grafis maksimal 6 kata.',
    autoFixable: false,
    samples: [
      ...over100Points.slice(0, 3).map((p) => `Poin terlalu panjang (${p.length}/100 kar.): "${p.slice(0, 60)}..."`),
      ...(!gaOk ? [`Judul Abstrak Grafis (${gaTitleWords}/6 kata inti): "${graphicalAbstractTitleCandidate}"`] : []),
    ],
  });

  // 12. ABSTRACT (<= 200 WORDS IN 2026!) + FOREIGN ABSTRACT ITALIC + KEYWORDS ALPHABETICAL
  const abstractBodyText = abstractPrimaryParas
    .filter((p) => !/dibimbing\s+oleh|supervised\s+by/i.test(p))
    .join(' ');
  const abstractWordCount = countWords(abstractBodyText);
  const abstractHasCitation = /\([A-Z][a-z]+[^)]*(?:19|20)\d{2}\)/.test(abstractBodyText);
  const keywordIssues: string[] = [];

  if (abstractWordCount > 0 || keywordsLine) {
    if (abstractWordCount > PPTA_SPECS.limits2026.abstractMaxWords) {
      keywordIssues.push(
        `Panjang abstrak ${abstractWordCount} kata (melebihi batas resmi PPTA 2026: maks 200 kata).`,
      );
    }
    if (abstractHasCitation) {
      keywordIssues.push('Abstrak mengandung sitasi. PPTA melarang sitasi, gambar, atau tabel di dalam abstrak.');
    }
    if (abstractForeignTotalRuns > 0 && abstractForeignItalicRuns / abstractForeignTotalRuns < 0.7) {
      keywordIssues.push(
        options.language === 'id'
          ? 'Abstract berbahasa Inggris belum ditulis miring (italic) sesuai PPTA 2026.'
          : 'Indonesian Abstrak is not italicized as required by PPTA 2026.',
      );
    }

    if (keywordsLine) {
      const afterColon = keywordsLine.replace(/^(kata\s+kunci|keywords)\s*[:：]\s*/i, '').replace(/\.$/, '');
      const kwList = afterColon
        .split(/[,;]/)
        .map((k) => k.trim())
        .filter(Boolean);
      if (kwList.length < 3 || kwList.length > PPTA_SPECS.limits2026.keywordsMaxCount) {
        keywordIssues.push(`Jumlah kata kunci ${kwList.length} (PPTA 2026: 3–5 kata/frasa).`);
      }
      const sorted = [...kwList].sort((a, b) => a.localeCompare(b, 'id', { sensitivity: 'base' }));
      const isAlpha = kwList.every((k, i) => k.toLowerCase() === sorted[i].toLowerCase());
      if (kwList.length >= 2 && !isAlpha) {
        keywordIssues.push(`Kata kunci belum urut abjad. Seharusnya: ${sorted.join(', ')}.`);
      }
    } else {
      keywordIssues.push('Baris "Kata kunci:" / "Keywords:" tidak ditemukan di akhir abstrak.');
    }
  } else {
    keywordIssues.push('Bagian Abstrak / Abstract belum terdeteksi.');
  }

  checks.push({
    id: 'abstract-keywords-2026',
    category: 'AI, Sorotan & Abstrak',
    title: 'Abstrak (≤200 Kata, Asing Italic) & Kata Kunci (≤5, Urut Abjad)',
    status:
      keywordIssues.length === 0
        ? 'pass'
        : abstractWordCount > 0 && abstractWordCount <= 200 && !abstractHasCitation
          ? 'warning'
          : 'fail',
    weight: 6,
    expected: '≤200 kata, 1 paragraf, tanpa sitasi, abstrak bahasa asing italic, ≤5 kata kunci urut abjad',
    actual:
      abstractWordCount > 0
        ? `Abstrak ${abstractWordCount} kata${abstractForeignTotalRuns > 0 ? ` • Italic asing ${Math.round((abstractForeignItalicRuns / abstractForeignTotalRuns) * 100)}%` : ''}`
        : 'Abstrak belum terdeteksi',
    recommendation:
      keywordIssues[0] || 'Abstrak, format miring bahasa asing, dan kata kunci sudah sesuai PPTA 2026.',
    autoFixable: false,
    samples: keywordIssues.length > 0 ? keywordIssues : undefined,
  });

  // 13. CITATIONS CSE + CROSS-CHECK WITH BIBLIOGRAPHY
  const missingInBib: string[] = [];
  if (bibEntriesLines.length > 0 && inTextCitedKeys.size > 0) {
    const bibLower = bibEntriesLines.join('\n').toLowerCase();
    for (const key of inTextCitedKeys) {
      const [surname, yr] = key.split('|');
      if (!bibLower.includes(surname) || !bibLower.includes(yr)) {
        missingInBib.push(`Sitasi (${surname[0].toUpperCase() + surname.slice(1)} ${yr}) belum ditemukan di Daftar Pustaka`);
      }
    }
  }

  const allCiteIssues = [...Array.from(new Set(citationViolations)), ...missingInBib];
  checks.push({
    id: 'citations-cse',
    category: 'Sitasi & Ilustrasi',
    title: 'Gaya Sitasi CSE 9th (Suplemen 7–8) & Sinkronisasi Daftar Pustaka',
    status:
      allCiteIssues.length === 0
        ? 'pass'
        : citationViolations.length === 0 && missingInBib.length <= 2
          ? 'warning'
          : 'fail',
    weight: 7,
    expected: 'Format (Nama 2025), "et al.", "dan/and", serta 100% sinkron dengan Daftar Pustaka',
    actual:
      allCiteIssues.length === 0
        ? `Bersih (${inTextCitedKeys.size} sitasi teks terverifikasi, ${bibEntriesLines.length} entri pustaka)`
        : `${citationViolations.length} kesalahan gaya sitasi, ${missingInBib.length} sitasi belum ada di Daftar Pustaka`,
    recommendation:
      'Perbaiki pola sitasi ke sistem Nama-Tahun CSE 9th dan pastikan seluruh sitasi tercantum di Daftar Pustaka.',
    autoFixable: citationViolations.length > 0,
    samples: allCiteIssues.slice(0, 6),
  });

  // 14. NEW: SUPPLEMENT 4 (NUMBERS, SI UNITS, SYMBOLS)
  const uniqueSup4 = Array.from(new Set(supplement4Violations));
  checks.push({
    id: 'supplement-4-numbers-si',
    category: 'Suplemen 4 (Angka & SI)',
    title: 'Penulisan Angka, Satuan SI & Lambang Ilmiah (Suplemen 4)',
    status: uniqueSup4.length === 0 ? 'pass' : uniqueSup4.length <= 2 ? 'warning' : 'fail',
    weight: 5,
    expected: 'Spasi angka-satuan (100 N, 20 °C), ke-4, 2000-an, 4 digit tanpa titik (3764), desimal pisah (;)',
    actual:
      uniqueSup4.length === 0
        ? 'Tidak ditemukan pelanggaran aturan penulisan angka & satuan SI'
        : `${uniqueSup4.length} temuan penulisan angka/satuan tidak baku`,
    recommendation:
      'Beri spasi antara nilai numerik & satuan SI (mis. 20 °C, 100 N) dan ikuti aturan bilangan Suplemen 4.',
    autoFixable: true,
    samples: uniqueSup4.slice(0, 6),
  });

  // 15. CAPTIONS (SUPPLEMENT 5 & 6)
  checks.push({
    id: 'captions-format',
    category: 'Sitasi & Ilustrasi',
    title: 'Format Judul Tabel & Gambar (Suplemen 5 & 6)',
    status: captionViolations.length === 0 ? 'pass' : 'warning',
    weight: 4,
    expected: '"Tabel 1 Judul frasa tanpa titik akhir" / "Gambar 1 ..." (tanpa titik setelah angka)',
    actual:
      captionViolations.length === 0
        ? 'Format judul tabel & gambar sudah sesuai'
        : `${captionViolations.length} caption perlu dirapikan`,
    recommendation: 'Hapus tanda titik/titik dua setelah nomor Tabel/Gambar dan hapus titik di akhir judul tabel.',
    autoFixable: true,
    samples: captionViolations.slice(0, 5),
  });

  // 16. PAGE NUMBERING
  const pageNumOk = hasPageField && sectPrs.length >= 2;
  checks.push({
    id: 'page-numbering',
    category: 'Halaman & Margin',
    title: 'Penomoran Halaman (Romawi Mulai Sorotan & Arab Bagian Isi)',
    status: pageNumOk ? 'pass' : hasPageField ? 'warning' : 'fail',
    weight: 4,
    expected: 'Romawi (i, ii...) mulai Sorotan s.d. Daftar Lampiran; Arab (1, 2...) di pojok atas (mirror)',
    actual: hasPageField
      ? `Aktif (${headerFooterFilesCount} header/footer, ${sectPrs.length} section${hasRomanNumFmt ? ', Romawi OK' : ''}${hasDecimalNumFmt ? ', Arab OK' : ''})`
      : 'Tidak ditemukan field nomor halaman (PAGE) di header/footer',
    recommendation:
      'Gunakan Section Break untuk memisahkan penomoran Romawi (bagian awal) dan Arab (bagian isi, 2 cm dari atas).',
    autoFixable: false,
  });

  // 17. NEW: BAHASA ILMIAH & EYD V KHAS SKRIPSI IPB
  const uniqueEyd = Array.from(new Set(eydViolations));
  if (nonItalicEtAlCount > 0) {
    uniqueEyd.push(`${nonItalicEtAlCount} penulisan "et al." belum dicetak miring (italic)`);
  }
  checks.push({
    id: 'eyd-academic-style',
    category: 'Bahasa Ilmiah & EYD V',
    title: 'Bahasa Baku Ilmiah, EYD V & Larangan Kata Non-Terukur',
    status: uniqueEyd.length === 0 ? 'pass' : uniqueEyd.length <= 2 ? 'warning' : 'fail',
    weight: 5,
    expected: 'Kata baku KBBI/EYD V, kalimat pasif tanpa "saya/kita", tanpa "dimana/dll.", "et al." italic',
    actual:
      uniqueEyd.length === 0
        ? 'Tidak ditemukan kata tidak baku / gaya non-ilmiah'
        : `${uniqueEyd.length} catatan bahasa ilmiah & EYD V ditemukan`,
    recommendation:
      'Perbaiki kata tidak baku (analisa→analisis, resiko→risiko, dll.), hindari "saya/kita/dimana", dan miringkan "et al.".',
    autoFixable: true,
    samples: uniqueEyd.slice(0, 6),
  });

  // 18. NEW: EMBEDDED IMAGE RESOLUTION CHECK (Suplemen 6 >= 300 DPI)
  const imageEntries = Object.keys(zip.files).filter((p) =>
    /^word\/media\/.+\.(png|jpe?g)$/i.test(p),
  );
  const lowResImages: string[] = [];
  let checkedImagesCount = 0;
  for (const imgPath of imageEntries) {
    const bytes = await zip.files[imgPath].async('uint8array');
    const dim = inspectImagePixelSize(bytes);
    if (!dim) continue;
    // Skip tiny icon/logo assets (<= 260px like IPB 2.5cm logo)
    if (dim.width <= 260 && dim.height <= 260) continue;
    checkedImagesCount++;
    // At 14 cm printable A4 width (5.51 in), 300 DPI needs ~1654 px; warn if < 1100 px (~200 DPI)
    const estDpi = Math.round(dim.width / 5.51);
    if (dim.width < 1100) {
      lowResImages.push(
        `${imgPath.split('/').pop()} (${dim.width}×${dim.height} px, sekitar ${estDpi} DPI pada lebar 14 cm, disarankan ≥1654 px)`,
      );
    }
  }
  checks.push({
    id: 'image-dpi-suplemen6',
    category: 'Sitasi & Ilustrasi',
    title: 'Kualitas & Resolusi Gambar Tertanam (Suplemen 6 ≥300 DPI)',
    status: lowResImages.length === 0 ? 'pass' : 'warning',
    weight: 4,
    expected: 'Gambar grafik/foto & Abstrak Grafis minimal 300 DPI (≥1654 px pada lebar 14 cm)',
    actual:
      checkedImagesCount === 0
        ? `Tidak ada gambar besar tertanam (${imageEntries.length} aset/logo)`
        : `${checkedImagesCount - lowResImages.length}/${checkedImagesCount} gambar beresolusi memadai`,
    recommendation:
      lowResImages.length > 0
        ? 'Ekspor ulang grafik/gambar dengan resolusi minimal 300 DPI (PNG/TIFF) agar tajam saat dicetak.'
        : 'Resolusi gambar tertanam sudah memenuhi standar ketajaman Suplemen 6.',
    autoFixable: false,
    samples: lowResImages.slice(0, 5),
  });

  // Attach exact paragraph findings to every check item that collected them
  for (const ch of checks) {
    const collected = findingsByCheck.get(ch.id);
    if (collected && collected.length > 0 && !ch.findings?.length) {
      ch.findings = collected;
    }
  }

  const totalWeight = checks.reduce((s, c) => s + c.weight, 0);
  const earnedWeight = checks.reduce((s, c) => {
    if (c.status === 'pass') return s + c.weight;
    if (c.status === 'warning') return s + c.weight * 0.5;
    return s;
  }, 0);
  const overallScore = Math.round((earnedWeight / Math.max(1, totalWeight)) * 100);

  let grade: ComplianceReport['grade'] = 'Belum Sesuai PPTA';
  if (overallScore >= 88) grade = 'Sangat Sesuai PPTA 2026';
  else if (overallScore >= 72) grade = 'Cukup Sesuai (Minor Fix)';
  else if (overallScore >= 50) grade = 'Perlu Revisi';

  return {
    overallScore,
    grade,
    templateId: options.templateId,
    language: options.language,
    spacingMode: options.spacingMode,
    marginMode: options.marginMode,
    passedCount: checks.filter((c) => c.status === 'pass').length,
    warningCount: checks.filter((c) => c.status === 'warning').length,
    failedCount: checks.filter((c) => c.status === 'fail').length,
    autoFixableCount: checks.filter((c) => c.status !== 'pass' && c.autoFixable).length,
    stats: {
      fileName: options.fileName || 'dokumen.docx',
      paragraphCount: allParagraphs.length,
      bodyParagraphCount,
      wordCount: totalWords,
      bodyWordCountExclBib,
      estimatedPages: Math.max(1, Math.ceil(totalWords / (spacingSpec.multiplier === 1 ? 450 : 280))),
      sectionCount: Math.max(1, sectPrs.length),
      mirrorMarginsEnabled,
      detectedPaper: lastPaperText,
      detectedMargins: lastMarginText,
      detectedFonts: detectedFonts.slice(0, 5),
      detectedBodySizePt: `${dominantBodySize} pt`,
      detectedSpacing: `${avgMultiplier} spasi`,
    },
    checks,
    extractedHeadings,
  };
}
