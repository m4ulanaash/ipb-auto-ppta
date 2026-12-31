import type JSZip from 'jszip';
import type {
  DocumentLanguage,
  DocumentTemplateId,
  MarginMode,
  SpacingMode,
} from '../pptaRules';

export type CheckStatus = 'pass' | 'warning' | 'fail';

export type CheckCategory =
  | 'Halaman & Margin'
  | 'Sampul & Bagian Awal'
  | 'Tipografi & Spasi'
  | 'Struktur PPTA 2026'
  | 'AI, Sorotan & Abstrak'
  | 'Tabel & Ilustrasi'
  | 'Sitasi & Daftar Pustaka'
  | 'Suplemen 4 (Angka & SI)'
  | 'Bahasa Ilmiah & EYD V';

export interface IssueLocation {
  checkId: string;
  label: string;
  textSnippet: string;
  matchTerm?: string;
  sectionIndex?: number;
  paragraphIndex?: number;
  tableIndex?: number;
}

export interface CheckItem {
  id: string;
  category: CheckCategory;
  title: string;
  status: CheckStatus;
  weight: number;
  /** If true, this optional check passed neutrally because the section is absent and does not distort scoring. */
  isOptionalNeutral?: boolean;
  expected: string;
  actual: string;
  recommendation: string;
  autoFixable: boolean;
  samples?: string[];
  findings?: IssueLocation[];
}

export type DocumentBlockKind =
  | 'cover'
  | 'statement'
  | 'examiners'
  | 'approval'
  | 'highlights'
  | 'graphical_abstract'
  | 'abstract_id'
  | 'abstract_en'
  | 'summary'
  | 'preface'
  | 'toc'
  | 'list_tables'
  | 'list_figures'
  | 'list_appendices'
  | 'chapter'
  | 'bibliography'
  | 'appendices'
  | 'biography';

export interface DocumentBlock {
  kind: DocumentBlockKind;
  label: string;
  headingText: string;
  startParagraphIdx: number;
  endParagraphIdx: number;
  sectionIndex: number;
  startsOnNewPage: boolean;
  chapterNumber?: string;
}

export interface DetectedBlockSummary {
  id: string;
  label: string;
  found: boolean;
  detail?: string;
}

export interface DocumentStats {
  fileName: string;
  paragraphCount: number;
  bodyParagraphCount: number;
  tableCount: number;
  dataTableCount: number;
  imageCount: number;
  hasCoverLogo: boolean;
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
  grade:
    | 'Sangat Sesuai PPTA 2026'
    | 'Cukup Sesuai (Minor Fix)'
    | 'Perlu Revisi'
    | 'Belum Sesuai PPTA';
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
  detectedBlocks?: DetectedBlockSummary[];
}

export interface CheckerOptions {
  fileName?: string;
  templateId: DocumentTemplateId;
  language: DocumentLanguage;
  spacingMode: SpacingMode;
  marginMode: MarginMode;
}

// ==================== INTERNAL DOCUMENT IR ====================

export interface ResolvedStyle {
  font: string | null;
  sizePt: number | null;
  bold: boolean | null;
  italic: boolean | null;
  colorHex: string | null;
  lineVal: number | null;
  jc: string | null;
  firstLineTwips: number | null;
  hangingTwips: number | null;
  spaceBeforeTwips: number | null;
  spaceAfterTwips: number | null;
}

export interface ParsedRun {
  text: string;
  font: string;
  sizePt: number;
  bold: boolean;
  italic: boolean;
  colorHex: string; // '000000', 'auto', or 6-char hex
  vertAlign: 'superscript' | 'subscript' | null;
}

export interface ParsedImage {
  rId: string;
  mediaPath: string | null;
  fileName: string;
  widthCm: number | null;
  heightCm: number | null;
  pixelWidth: number | null;
  pixelHeight: number | null;
  format: 'PNG' | 'JPEG' | 'OTHER' | null;
  effectiveDpi: number | null;
  paragraphIndex: number;
  sectionIndex: number;
  inTable: boolean;
  tableIndex: number | null;
  isAnchored: boolean;
}

export interface ParsedParagraph {
  index: number;
  sectionIndex: number;
  text: string;
  trimmed: string;
  /** Text extracted from nested DrawingML textboxes (<w:txbxContent>), e.g. on official IPB covers. */
  textboxText: string;
  styleId: string;
  isEmpty: boolean;
  inTable: boolean;
  tableIndex: number | null;
  isList: boolean;
  numLevel: number | null;
  jc: string | null;
  firstLineTwips: number;
  hangingTwips: number;
  leftIndTwips: number;
  lineVal: number;
  spaceBeforeTwips: number;
  spaceAfterTwips: number;
  hasPageBreakBefore: boolean;
  hasInlinePageBreak: boolean;
  hasSectionBreakAfter: boolean;
  hasTocField: boolean;
  runs: ParsedRun[];
  images: ParsedImage[];
  dominantFont: string;
  dominantSizePt: number;
  isAllBold: boolean;
  isAllItalic: boolean;
  firstNonEmptyRunIsSuperscript: boolean;
  isTableFootnote: boolean;
}

export interface BorderInfo {
  style: string; // 'none', 'nil', 'single', 'double', etc.
  size: number;
  color: string;
  visible: boolean;
}

export interface ParsedTable {
  index: number;
  sectionIndex: number;
  startParagraphIdx: number;
  endParagraphIdx: number;
  prevOutsideParagraphIdx: number | null;
  nextOutsideParagraphIdx: number | null;
  rowCount: number;
  colCount: number;
  borders: {
    top: BorderInfo;
    bottom: BorderInfo;
    left: BorderInfo;
    right: BorderInfo;
    insideH: BorderInfo;
    insideV: BorderInfo;
  };
  hasVisibleVerticalBorders: boolean;
  hasVisibleTopBottomBorders: boolean;
  hasVisibleInnerHorizontalGrid: boolean;
  isLayoutTable: boolean;
  cellFonts: string[];
  cellSizesPt: number[];
  headerRowText: string;
  allText: string;
}

export interface ParsedHeaderFooter {
  target: string;
  kind: 'header' | 'footer';
  type: 'default' | 'first' | 'even';
  hasPageField: boolean;
  hasImage: boolean;
  text: string;
}

export interface ParsedSection {
  index: number;
  widthCm: number | null;
  heightCm: number | null;
  isLandscape: boolean;
  topCm: number | null;
  bottomCm: number | null;
  leftCm: number | null;
  gutterCm: number;
  effectiveLeftCm: number | null;
  rightCm: number | null;
  sectionType: 'nextPage' | 'evenPage' | 'oddPage' | 'continuous' | 'unknown';
  pgNumFmt: string | null; // 'lowerRoman' | 'decimal' | ...
  pgNumStart: number | null;
  titlePg: boolean;
  headers: ParsedHeaderFooter[];
  footers: ParsedHeaderFooter[];
  hasPageNumInHeader: boolean;
  hasPageNumInFooter: boolean;
  hasAnyPageNum: boolean;
  startParagraphIdx: number;
  endParagraphIdx: number;
}

export interface ParsedDocxContext {
  options: CheckerOptions;
  zip: JSZip;
  mirrorMarginsEnabled: boolean;
  evenAndOddHeaders: boolean;
  defaultFont: string;
  defaultSizePt: number;
  defaultLineVal: number;
  sections: ParsedSection[];
  paragraphs: ParsedParagraph[];
  tables: ParsedTable[];
  images: ParsedImage[];
  headerFooterFilesCount: number;
  hasAnyPageField: boolean;
  blocks: DocumentBlock[];
  /** Paragraph index -> DocumentBlock for O(1) lookup */
  paragraphBlockMap: Map<number, DocumentBlock>;
}
