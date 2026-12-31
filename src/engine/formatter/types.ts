import type { CheckStatus, ComplianceReport } from '../pptaChecker';
import type { DocumentLanguage, DocumentTemplateId, MarginMode, SpacingMode } from '../pptaRules';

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
