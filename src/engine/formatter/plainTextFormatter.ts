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
import { checkDocxCompliance } from '../pptaChecker';
import { PPTA_SPECS, cmToTwips, ptToHalfPoints } from '../pptaRules';
import { classifyParagraph } from '../xmlUtils';
import { buildLayoutAndCheckDiffs } from './tableAndStylesFixer';
import {
  autoFixCitationsInText,
  autoFixEydInText,
  autoFixSupplement4InText,
  normalizeChapterTitle2026,
} from './textFixers';
import type {
  DiffTag,
  FormatChangeSummary,
  FormatResult,
  FormatterOptions,
  ParagraphTextDiff,
} from './types';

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
        line = line.replace(/^((?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?)[\.\:]?\s+/i, '$1  ');
        if (role === 'caption_table') line = line.replace(/\.$/, '');
        if (line !== before) {
          changes.captionsFixed++;
          lineTags.add('caption');
          lineDetails.push('Rapikan format caption (hapus titik setelah nomor, 2 spasi, tanpa titik akhir tabel)');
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
