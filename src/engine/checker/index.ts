import { extractDocxContext, inspectImagePixelSize } from './docxExtractor';
import { mergeComplianceReport } from './mergeReport';
import { runLayoutAndPagingChecks } from './modules/01-layoutAndPaging';
import { runCoverAndFrontMatterChecks } from './modules/02-coverAndFrontMatter';
import { runTypographyAndHeadingsChecks } from './modules/03-typographyAndHeadings';
import { runAbstractAndHighlightsChecks } from './modules/04-abstractAndHighlights';
import { runTablesAndFiguresChecks } from './modules/05-tablesAndFigures';
import { runCitationsAndBibChecks } from './modules/06-citationsAndBib';
import {
  EYD_REPLACEMENTS,
  detectEydAndAcademicStyleViolations,
  detectSupplement4Violations,
  runLanguageAndSup4Checks,
} from './modules/07-languageAndSup4';
import { runStructureAndVolumeChecks } from './modules/08-structureAndVolume';
import { segmentDocumentBlocks } from './sectionSegmenter';
import type { CheckerOptions, ComplianceReport } from './types';

export * from './types';
export {
  EYD_REPLACEMENTS,
  detectEydAndAcademicStyleViolations,
  detectSupplement4Violations,
  inspectImagePixelSize,
};

/**
 * Modular 4-Stage PPTA IPB 2026 Compliance Checker:
 *   1. extractDocxContext()      -> Parse ZIP/OOXML once into immutable Document IR
 *   2. segmentDocumentBlocks()   -> Split Document IR into isolated PPTA blocks
 *   3. 8 independent check modules -> Each validates its own domain/blocks
 *   4. mergeComplianceReport()   -> Honest weighted scoring + block summary map
 */
export async function checkDocxCompliance(
  arrayBuffer: ArrayBuffer,
  options: CheckerOptions,
): Promise<ComplianceReport> {
  const rawCtx = await extractDocxContext(arrayBuffer, options);
  const ctx = segmentDocumentBlocks(rawCtx);

  const layoutOut = runLayoutAndPagingChecks(ctx);
  const coverOut = runCoverAndFrontMatterChecks(ctx);
  const typoOut = runTypographyAndHeadingsChecks(ctx);
  const abstractChecks = runAbstractAndHighlightsChecks(ctx);
  const tableFigChecks = runTablesAndFiguresChecks(ctx);
  const citationChecks = runCitationsAndBibChecks(ctx);
  const languageChecks = runLanguageAndSup4Checks(ctx);
  const structVolOut = runStructureAndVolumeChecks(ctx);

  const allChecks = [
    ...layoutOut.checks,
    ...coverOut.checks,
    ...typoOut.checks,
    ...abstractChecks,
    ...tableFigChecks,
    ...citationChecks,
    ...languageChecks,
    ...structVolOut.checks,
  ];

  return mergeComplianceReport({
    ctx,
    checks: allChecks,
    hasCoverLogo: coverOut.hasCoverLogo,
    detectedPaper: layoutOut.detectedPaper,
    detectedMargins: layoutOut.detectedMargins,
    detectedFonts: typoOut.detectedFonts,
    detectedBodySizePt: typoOut.detectedBodySizePt,
    detectedSpacing: typoOut.detectedSpacing,
    bodyParagraphCount: typoOut.bodyParagraphCount,
    totalWords: structVolOut.totalWords,
    bodyWordCountExclBib: structVolOut.bodyWordCountExclBib,
  });
}
