import { PPTA_SPECS } from '../pptaRules';
import { buildDetectedBlockSummaries } from './sectionSegmenter';
import type { CheckItem, ComplianceReport, ParsedDocxContext } from './types';

export interface MergeReportInput {
  ctx: ParsedDocxContext;
  checks: CheckItem[];
  hasCoverLogo: boolean;
  detectedPaper: string;
  detectedMargins: string;
  detectedFonts: string[];
  detectedBodySizePt: string;
  detectedSpacing: string;
  bodyParagraphCount: number;
  totalWords: number;
  bodyWordCountExclBib: number;
}

/**
 * Stage 4 of the Modular Checker:
 * Aggregates independent module outputs into a single honest ComplianceReport.
 * - Optional neutral checks do not distort scoring.
 * - Score Cap: any fatal 'fail' caps overallScore at 85% and prevents 'Sangat Sesuai PPTA 2026'.
 */
export function mergeComplianceReport(input: MergeReportInput): ComplianceReport {
  const { ctx, checks, hasCoverLogo } = input;
  const spacingSpec = PPTA_SPECS.spacing[ctx.options.spacingMode];

  const scoredChecks = checks.filter((c) => !c.isOptionalNeutral);
  const totalWeight = scoredChecks.reduce((sum, c) => sum + c.weight, 0);
  const earnedWeight = scoredChecks.reduce((sum, c) => {
    if (c.status === 'pass') return sum + c.weight;
    if (c.status === 'warning') return sum + c.weight * 0.5;
    return sum;
  }, 0);

  const failedCount = checks.filter((c) => c.status === 'fail').length;
  const warningCount = checks.filter((c) => c.status === 'warning').length;
  const passedCount = checks.filter((c) => c.status === 'pass').length;

  let overallScore = Math.round((earnedWeight / Math.max(1, totalWeight)) * 100);
  // Anti-fake-100% score cap: fatal violations cannot reach 90-100%
  if (failedCount > 0 && overallScore > 85) {
    overallScore = 85;
  }

  let grade: ComplianceReport['grade'] = 'Belum Sesuai PPTA';
  if (overallScore >= 88 && failedCount === 0) grade = 'Sangat Sesuai PPTA 2026';
  else if (overallScore >= 72) grade = 'Cukup Sesuai (Minor Fix)';
  else if (overallScore >= 50) grade = 'Perlu Revisi';

  const extractedHeadings = ctx.blocks
    .filter((b) => b.kind !== 'cover' && b.headingText)
    .map((b) => b.headingText);

  const dataTableCount = ctx.tables.filter((t) => !t.isLayoutTable).length;

  return {
    overallScore,
    grade,
    templateId: ctx.options.templateId,
    language: ctx.options.language,
    spacingMode: ctx.options.spacingMode,
    marginMode: ctx.options.marginMode,
    passedCount,
    warningCount,
    failedCount,
    autoFixableCount: checks.filter((c) => c.status !== 'pass' && c.autoFixable).length,
    stats: {
      fileName: ctx.options.fileName || 'dokumen.docx',
      paragraphCount: ctx.paragraphs.length,
      bodyParagraphCount: input.bodyParagraphCount,
      tableCount: ctx.tables.length,
      dataTableCount,
      imageCount: ctx.images.length,
      hasCoverLogo,
      wordCount: input.totalWords,
      bodyWordCountExclBib: input.bodyWordCountExclBib,
      estimatedPages: Math.max(
        1,
        Math.ceil(input.totalWords / (spacingSpec.multiplier === 1 ? 450 : 280)),
      ),
      sectionCount: Math.max(1, ctx.sections.length),
      mirrorMarginsEnabled: ctx.mirrorMarginsEnabled,
      detectedPaper: input.detectedPaper,
      detectedMargins: input.detectedMargins,
      detectedFonts: input.detectedFonts,
      detectedBodySizePt: input.detectedBodySizePt,
      detectedSpacing: input.detectedSpacing,
    },
    checks,
    extractedHeadings,
    detectedBlocks: buildDetectedBlockSummaries(ctx, hasCoverLogo),
  };
}
