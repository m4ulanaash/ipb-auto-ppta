import {
  AlignmentType,
  BorderStyle,
  Header,
  HeadingLevel,
  ImageRun,
  type ISectionOptions,
  LeaderType,
  NumberFormat,
  PageNumber,
  Paragraph,
  SectionType,
  Tab,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TabStopType,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import {
  buildPptaTableDocxNodes,
  normalizeTableCaptionPpta,
} from './abstractAndTableGen';
import type { AttachedPptaTable, ChapterContent, PptaTemplateData } from './pptaGenerator';
import {
  type DocumentLanguage,
  type FacultyInfo,
  PPTA_SPECS,
  type TemplateSpec,
  cmToTwips,
  formatBibliographyCSE,
  ptToHalfPoints,
} from './pptaRules';

const FONT = PPTA_SPECS.font.primary;

const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
};

export type BlockPageNumberMode =
  | 'none'
  | 'roman_start'
  | 'roman_continue'
  | 'arabic_start'
  | 'arabic_continue';

export type BlockBreakPolicy =
  | 'start'
  | 'page'
  | 'section_next'
  | 'section_even'
  | 'section_odd';

export type DocChild = Paragraph | Table | TableOfContents;

export interface DocBlock {
  id: string;
  label: string;
  breakPolicy: BlockBreakPolicy;
  pageNumberMode: BlockPageNumberMode;
  hideFirstPageNumber: boolean;
  render: (opts?: { pageBreakBefore?: boolean }) => DocChild[];
}

export interface BlockBuildContext {
  data: PptaTemplateData;
  isEn: boolean;
  tpl: TemplateSpec;
  faculty: FacultyInfo;
  workTitle: string;
  workTitleCase: string;
  primaryTitle: string;
  absTitleId: string;
  absTitleEn: string;
  supListId: string;
  supListEn: string;
  hasSecondSup: boolean;
  hasThirdSup: boolean;
  sortedKwId: string[];
  sortedKwEn: string[];
  facultyDisplay: string;
  lineVal: number;
  logoBytes: Uint8Array | null;
  pageSize: { width: number; height: number };
  pageMargins: {
    top: number;
    bottom: number;
    left: number;
    right: number;
    header: number;
    footer: number;
  };
  printableWidthTwips: number;
}

// ==================== TYPOGRAPHY & TEXT HELPERS ====================

export function pptaTextRun(
  text: string,
  opts?: { sizePt?: number; bold?: boolean; italics?: boolean; color?: string },
): TextRun {
  return new TextRun({
    text,
    font: FONT,
    size: ptToHalfPoints(opts?.sizePt ?? 12),
    bold: opts?.bold ? true : undefined,
    italics: opts?.italics ? true : undefined,
    color: opts?.color || '000000',
  });
}

export function stripAcademicTitlesUpper(rawName: string): string {
  const trimmed = rawName.trim();
  if (!trimmed || trimmed.startsWith('[')) return trimmed;
  let clean = trimmed.split(',')[0].trim();
  let prev = '';
  while (clean !== prev) {
    prev = clean;
    clean = clean.replace(/^(?:Prof|Dr|Ir|Drs|Dra|H|Hj|Apt|Ns|dr|drh|drg)\.?\s+/i, '').trim();
  }
  return clean.toUpperCase();
}

const KNOWN_ACRONYMS = new Set([
  'IPB', 'PPTA', 'OOXML', 'AI', 'SI', 'CSE', 'TKT', 'TRL', 'DNA', 'RNA', 'PCR',
  'GIS', 'SIG', 'IOT', 'API', 'UI', 'UX', 'UMKM', 'FGD', 'RW', 'RT', 'TPA',
  'TPS3R', 'SDGS', 'PUPR', 'SNI', 'ISO', 'NPV', 'IRR', 'SWOT', 'BMC', 'PDF',
  'HTML', 'XML', 'CSV', 'SQL', 'DPI', 'UV', 'PH', 'CO2', 'BOD', 'COD', 'TSS',
  'NFT', 'POC', 'EC', 'SPAD', 'DMRT', 'ANOVA', 'RAL', 'HST',
]);

const LOWER_TITLE_WORDS_ID = new Set([
  'di', 'ke', 'dari', 'pada', 'dalam', 'untuk', 'bagi', 'dengan', 'dan', 'atau',
  'serta', 'yang', 'oleh', 'tentang', 'terhadap', 'sebagai', 'melalui', 'antara',
  'atas', 'bawah', 'secara',
]);

const LOWER_TITLE_WORDS_EN = new Set([
  'a', 'an', 'the', 'and', 'or', 'nor', 'but', 'for', 'in', 'on', 'at', 'to',
  'from', 'by', 'of', 'with', 'into', 'via', 'as', 'based',
]);

export function toAbstractTitleCase(rawTitle: string, lang: DocumentLanguage): string {
  const trimmed = rawTitle.trim();
  if (!trimmed || trimmed.startsWith('[')) return trimmed;
  if (/[a-z]/.test(trimmed)) return trimmed;
  const lowerSet = lang === 'en' ? LOWER_TITLE_WORDS_EN : LOWER_TITLE_WORDS_ID;
  return trimmed
    .split(/\s+/)
    .map((word, idx) => {
      const cleanKey = word.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      if (KNOWN_ACRONYMS.has(cleanKey)) return word.toUpperCase();
      const lower = word.toLowerCase();
      if (idx > 0 && lowerSet.has(lower)) return lower;
      return lower.charAt(0).toUpperCase() + lower.slice(1);
    })
    .join(' ');
}

function buildBodyRuns(text: string, italics = false): TextRun[] {
  if (italics) {
    return [pptaTextRun(text, { sizePt: 12, italics: true })];
  }
  const parts = text.split(/(\bet\s+al\.)/gi);
  return parts
    .filter((p) => p.length > 0)
    .map((part) =>
      /^et\s+al\.$/i.test(part)
        ? pptaTextRun(part, { sizePt: 12, italics: true })
        : pptaTextRun(part, { sizePt: 12 }),
    );
}

function bodyParagraph(
  text: string,
  lineVal: number,
  indentFirstLine = true,
  italics = false,
): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.BOTH,
    indent: indentFirstLine ? { firstLine: PPTA_SPECS.indent.firstLineTwips } : undefined,
    spacing: { before: 0, after: 0, line: lineVal },
    children: buildBodyRuns(text, italics),
  });
}

function majorHeading(
  text: string,
  opts?: { pageBreakBefore?: boolean; spaceBeforeTwips?: number; includeInToc?: boolean },
): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    keepNext: true,
    keepLines: true,
    ...(opts?.includeInToc !== false ? { heading: HeadingLevel.HEADING_1 } : {}),
    ...(opts?.pageBreakBefore ? { pageBreakBefore: true } : {}),
    spacing: { before: opts?.spaceBeforeTwips ?? 0, after: 480, line: 240 },
    children: [pptaTextRun(text.toUpperCase(), { sizePt: 14, bold: true })],
  });
}

function emptyLine(count = 1): Paragraph[] {
  return Array.from({ length: count }, () =>
    new Paragraph({
      spacing: { before: 0, after: 0, line: 240 },
      children: [pptaTextRun('', { sizePt: 12 })],
    }),
  );
}

function listEntryParagraph(
  num: string,
  caption: string,
  pageHint: string,
  rightTabTwips: number,
): Paragraph {
  const numIndentTwips = 420;
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    indent: { left: numIndentTwips, hanging: numIndentTwips, right: 620 },
    spacing: { before: 0, after: 60, line: 240 },
    tabStops: [
      { type: TabStopType.LEFT, position: numIndentTwips },
      { type: TabStopType.RIGHT, position: rightTabTwips, leader: LeaderType.NONE },
    ],
    children: [
      pptaTextRun(num, { sizePt: 12 }),
      new TextRun({ children: [new Tab()], font: FONT, size: ptToHalfPoints(12), color: '000000' }),
      pptaTextRun(caption, { sizePt: 12 }),
      new TextRun({ children: [new Tab()], font: FONT, size: ptToHalfPoints(12), color: '000000' }),
      pptaTextRun(pageHint, { sizePt: 12 }),
    ],
  });
}

// ==================== PUZZLE BLOCK BUILDERS ====================

function formatAuthorNamesUpper(ctx: BlockBuildContext): string {
  const { data, tpl } = ctx;
  if (tpl.isGroup && data.groupMembers.length > 0) {
    const names = data.groupMembers
      .map((m) => m.name.trim().toUpperCase())
      .filter(Boolean);
    if (names.length > 0) return names.join(', ');
  }
  return data.authorName.toUpperCase();
}

export function buildCoverBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn, tpl, workTitle, primaryTitle, facultyDisplay, logoBytes } = ctx;
  const authorLines: Paragraph[] = tpl.isGroup
    ? data.groupMembers.map(
        (m) =>
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 40, line: 240 },
            children: [
              pptaTextRun(`${m.name.toUpperCase()} (${m.nim.toUpperCase()})`, {
                sizePt: 14,
                bold: true,
              }),
            ],
          }),
      )
    : [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40, line: 240 },
          children: [pptaTextRun(data.authorName.toUpperCase(), { sizePt: 14, bold: true })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 0, line: 240 },
          children: [pptaTextRun(data.nim.toUpperCase(), { sizePt: 14, bold: true })],
        }),
      ];

  const children: DocChild[] = [
    ...(logoBytes
      ? [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 240, after: 280 },
            children: [
              new ImageRun({
                data: logoBytes,
                transformation: { width: 95, height: 95 }, // 2.5 cm exact IPB Statuta logo
                type: 'png',
              }),
            ],
          }),
        ]
      : emptyLine(2)),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 720, line: 240 },
      children: [pptaTextRun(isEn ? 'IPB UNIVERSITY' : 'INSTITUT PERTANIAN BOGOR', { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360, line: 240 },
      children: [pptaTextRun(primaryTitle.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360, line: 240 },
      children: [pptaTextRun(workTitle.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    ...emptyLine(2),
    ...authorLines,
    ...emptyLine(5),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun(facultyDisplay.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    ...(data.department.trim()
      ? [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 40, line: 240 },
            children: [pptaTextRun(data.department.toUpperCase(), { sizePt: 14, bold: true })],
          }),
        ]
      : []),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun(data.studyProgram.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun('BOGOR', { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0, line: 240 },
      children: [pptaTextRun(data.year, { sizePt: 14, bold: true })],
    }),
  ];

  return {
    id: 'cover',
    label: 'Sampul',
    breakPolicy: 'start',
    pageNumberMode: 'none',
    hideFirstPageNumber: false,
    render: () => children,
  };
}

export function buildDeclarationBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn, tpl, workTitle, primaryTitle } = ctx;
  const isGroup = Boolean(tpl.isGroup && data.groupMembers.length > 0);
  const pronounId = isGroup ? 'kami' : 'saya';
  const pronounEn = isGroup ? 'We' : 'I';
  const possEn = isGroup ? 'our' : 'my';

  const signatureNodes: Paragraph[] = isGroup
    ? data.groupMembers.flatMap((m, idx) => [
        ...emptyLine(idx === 0 ? 3 : 2),
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { line: 240 },
          children: [pptaTextRun(m.name, { sizePt: 12 })],
        }),
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { line: 240 },
          children: [
            pptaTextRun(`${isEn ? 'Student ID (NIM)' : 'NIM'} ${m.nim}`, { sizePt: 12 }),
          ],
        }),
      ])
    : [
        ...emptyLine(3),
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { line: 240 },
          children: [pptaTextRun(data.authorName, { sizePt: 12 })],
        }),
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { line: 240 },
          children: [
            pptaTextRun(`${isEn ? 'Student ID (NIM)' : 'NIM'} ${data.nim}`, { sizePt: 12 }),
          ],
        }),
      ];

  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(
      isEn
        ? `DECLARATION ON ${workTitle}, INFORMATION SOURCES, USE OF AI, AND COPYRIGHT TRANSFER`
        : `PERNYATAAN MENGENAI ${workTitle}, SUMBER INFORMASI, PENGGUNAAN AI, DAN PELIMPAHAN HAK CIPTA`,
      { includeInToc: false, pageBreakBefore: opts?.pageBreakBefore },
    ),
    bodyParagraph(
      isEn
        ? `${pronounEn} hereby declare that the ${workTitle.toLowerCase()} entitled "${primaryTitle}" is one of the requirements to obtain the degree of ${data.degreeName}. This work is ${possEn} own, completed under the guidance of ${possEn} supervisor(s), and has not been submitted in any form to any other higher education institution. Sources of information derived or quoted from published or unpublished works by other authors have been cited in the text and included in the References at the end of this ${workTitle.toLowerCase()}.`
        : `Dengan ini ${pronounId} menyatakan bahwa ${workTitle.toLowerCase()} dengan judul "${primaryTitle}" merupakan salah satu syarat untuk memperoleh gelar ${data.degreeName}. Karya ini adalah karya ${pronounId} dengan arahan dari dosen pembimbing dan belum diajukan dalam bentuk apa pun kepada perguruan tinggi mana pun. Sumber informasi yang berasal atau dikutip dari karya yang diterbitkan maupun tidak diterbitkan dari penulis lain telah disebutkan dalam teks dan dicantumkan dalam Daftar Pustaka di bagian akhir ${workTitle.toLowerCase()} ini.`,
      240,
      true,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? data.usedAi
          ? `In the preparation of this work, the author(s) used generative artificial intelligence (Generative AI) and AI-assisted technologies, specifically ${data.aiToolsUsed}, for ${data.aiUsageReason}. After using that tool/service, the author(s) reviewed and edited the content as necessary and take full responsibility for the content of this publication.`
          : 'In the preparation of this work, the author(s) did not use generative artificial intelligence (Generative AI) or AI-assisted technologies. The author(s) take full responsibility for the entire content of this publication.'
        : data.usedAi
          ? `Dalam penyusunan karya ini, penulis menggunakan kecerdasan buatan generatif (Generative AI) dan teknologi berbantuan AI, yaitu ${data.aiToolsUsed}, untuk ${data.aiUsageReason}. Setelah menggunakan alat/layanan tersebut, penulis meninjau dan menyunting konten sesuai kebutuhan serta bertanggung jawab penuh atas isi publikasi ini.`
          : 'Dalam penyusunan karya ini, penulis tidak menggunakan kecerdasan buatan generatif (Generative AI) maupun teknologi berbantuan AI. Penulis bertanggung jawab penuh atas seluruh isi publikasi ini.',
      240,
      true,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? `${pronounEn} hereby transfer the copyright of ${possEn} written work to IPB University.`
        : `Dengan ini ${pronounId} melimpahkan hak cipta dari karya tulis ${pronounId} kepada Institut Pertanian Bogor.`,
      240,
      true,
    ),
    ...emptyLine(3),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(`Bogor, ${data.graduationMonthYear}`, { sizePt: 12 })],
    }),
    ...signatureNodes,
  ];

  return {
    id: 'declaration',
    label: 'Pernyataan AI & Pelimpahan Hak Cipta',
    breakPolicy: 'page',
    pageNumberMode: 'none',
    hideFirstPageNumber: false,
    render,
  };
}

export function buildCopyrightBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn } = ctx;
  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      ...(opts?.pageBreakBefore ? { pageBreakBefore: true } : {}),
      spacing: { before: 960, after: 80, line: 240 },
      children: [
        pptaTextRun(
          isEn ? `© Copyright by IPB, ${data.year}` : `© Hak Cipta milik IPB, ${data.year}`,
          { sizePt: 14, bold: true },
        ),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240, line: 240 },
      children: [
        pptaTextRun(
          isEn ? 'Copyright protected by Law' : 'Hak Cipta dilindungi Undang-Undang',
          { sizePt: 14, bold: true },
        ),
      ],
    }),
    bodyParagraph(
      isEn
        ? 'It is prohibited to quote part or all of this written work without citing or stating the source. Quotation is only for the interest of education, research, scientific paper writing, report preparation, writing criticism, or review of a problem, and such quotation does not harm the interests of IPB.'
        : 'Dilarang mengutip sebagian atau seluruh karya tulis ini tanpa mencantumkan atau menyebutkan sumbernya. Pengutipan hanya untuk kepentingan pendidikan, penelitian, penulisan karya ilmiah, penyusunan laporan, penulisan kritik, atau tinjauan suatu masalah, dan pengutipan tersebut tidak merugikan kepentingan IPB.',
      240,
      false,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? 'It is prohibited to publish and reproduce part or the entirety of this written work in any form without permission from IPB.'
        : 'Dilarang mengumumkan dan memperbanyak sebagian atau seluruh karya tulis ini dalam bentuk apa pun tanpa izin IPB.',
      240,
      false,
    ),
  ];

  return {
    id: 'copyright',
    label: 'Hak Cipta IPB',
    breakPolicy: 'page',
    pageNumberMode: 'none',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Official PPTA 2026: SOROTAN + HIGHLIGHTS share ONE single page (max 1 page combined).
 */
export function buildHighlightsBlock(
  ctx: BlockBuildContext,
  overrides?: Partial<Pick<DocBlock, 'breakPolicy' | 'pageNumberMode'>>,
): DocBlock {
  const { data, isEn, absTitleId, absTitleEn, supListId, supListEn } = ctx;
  const authorUpper = formatAuthorNamesUpper(ctx);
  const primaryPoints = (isEn ? data.highlightsEn : data.highlightsId).filter((h) => h.trim());
  const secondaryPoints = (isEn ? data.highlightsId : data.highlightsEn).filter((h) => h.trim());

  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(isEn ? 'HIGHLIGHTS' : 'SOROTAN', {
      includeInToc: false,
      pageBreakBefore: opts?.pageBreakBefore,
    }),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 120, line: 240 },
      children: [
        pptaTextRun(`${authorUpper}. `, { sizePt: 12, bold: true }),
        pptaTextRun(
          isEn
            ? `${absTitleEn}. Supervised by ${supListEn}.`
            : `${absTitleId}. Dibimbing oleh ${supListId}.`,
          { sizePt: 12 },
        ),
      ],
    }),
    ...primaryPoints.map(
      (point) =>
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { left: cmToTwips(0.5), hanging: cmToTwips(0.3) },
          spacing: { after: 60, line: 240 },
          children: [pptaTextRun(`• ${point.trim()}`, { sizePt: 12 })],
        }),
    ),

    // Secondary language on the SAME page (per official IPB .dotx: max 1 page combined!)
    ...(secondaryPoints.length > 0
      ? [
          majorHeading(isEn ? 'SOROTAN' : 'HIGHLIGHTS', {
            includeInToc: false,
            spaceBeforeTwips: 480,
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            spacing: { after: 120, line: 240 },
            children: [
              pptaTextRun(`${authorUpper}. `, {
                sizePt: 12,
                bold: true,
                italics: true,
              }),
              pptaTextRun(
                isEn
                  ? `${absTitleId}. Dibimbing oleh ${supListId}.`
                  : `${absTitleEn}. Supervised by ${supListEn}.`,
                { sizePt: 12, italics: true },
              ),
            ],
          }),
          ...secondaryPoints.map(
            (point) =>
              new Paragraph({
                alignment: AlignmentType.BOTH,
                indent: { left: cmToTwips(0.5), hanging: cmToTwips(0.3) },
                spacing: { after: 60, line: 240 },
                children: [pptaTextRun(`• ${point.trim()}`, { sizePt: 12, italics: true })],
              }),
          ),
        ]
      : []),
  ];

  return {
    id: 'highlights',
    label: 'Sorotan & Highlights',
    breakPolicy: overrides?.breakPolicy ?? 'section_next',
    pageNumberMode: overrides?.pageNumberMode ?? 'roman_start',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Dedicated 1-page ABSTRAK GRAFIS / RINGKASAN VISUAL (primary document language).
 */
export function buildGraphicalAbstractBlock(
  ctx: BlockBuildContext,
  overrides?: Partial<Pick<DocBlock, 'breakPolicy' | 'pageNumberMode'>>,
): DocBlock {
  const { data, isEn, tpl } = ctx;
  const heading = isEn
    ? tpl.usesGraphicalSummary
      ? 'GRAPHICAL SUMMARY'
      : 'GRAPHICAL ABSTRACT'
    : tpl.usesGraphicalSummary
      ? 'RINGKASAN VISUAL'
      : 'ABSTRAK GRAFIS';

  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(heading, { includeInToc: false, pageBreakBefore: opts?.pageBreakBefore }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: {
                top: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                bottom: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                left: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                right: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
              },
              children: [
                ...emptyLine(7),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    pptaTextRun(
                      isEn
                        ? '[Insert High-Resolution Graphical Abstract Image Here, Minimum 300 DPI]'
                        : '[Sisipkan Gambar Abstrak Grafis / Ringkasan Visual di Sini, Minimal 300 DPI]',
                      { sizePt: 11, italics: true, color: '64748B' },
                    ),
                  ],
                }),
                ...emptyLine(7),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 240, after: 0, line: 240 },
      children: [
        pptaTextRun(
          isEn ? data.graphicalAbstractTitleEn : data.graphicalAbstractTitleId,
          { sizePt: 12, bold: true },
        ),
      ],
    }),
  ];

  return {
    id: 'graphical_abstract',
    label: heading,
    breakPolicy: overrides?.breakPolicy ?? 'page',
    pageNumberMode: overrides?.pageNumberMode ?? 'roman_continue',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Official PPTA 2026 Skripsi rule: ABSTRAK (<=200 words) + ABSTRACT (italic, <=200 words)
 * share ONE page seamlessly (no forced page break between them).
 */
export function buildAbstractPairedBlock(
  ctx: BlockBuildContext,
  overrides?: Partial<Pick<DocBlock, 'breakPolicy' | 'pageNumberMode'>>,
): DocBlock {
  const { data, isEn, absTitleId, absTitleEn, supListId, supListEn, sortedKwId, sortedKwEn } = ctx;
  const authorUpper = formatAuthorNamesUpper(ctx);
  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(isEn ? 'ABSTRACT' : 'ABSTRAK', {
      includeInToc: false,
      pageBreakBefore: opts?.pageBreakBefore,
    }),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 120, line: 240 },
      children: [
        pptaTextRun(`${authorUpper}. `, { sizePt: 12, bold: true }),
        pptaTextRun(
          isEn
            ? `${absTitleEn}. Supervised by ${supListEn}.`
            : `${absTitleId}. Dibimbing oleh ${supListId}.`,
          { sizePt: 12 },
        ),
      ],
    }),
    bodyParagraph(isEn ? data.abstractEn : data.abstractId, 240, true, false),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 120, after: 0, line: 240 },
      children: [
        pptaTextRun(isEn ? 'Keywords: ' : 'Kata kunci: ', { sizePt: 12, bold: true }),
        pptaTextRun((isEn ? sortedKwEn : sortedKwId).join(', '), { sizePt: 12 }),
      ],
    }),

    // Foreign-language abstract on the SAME page, italicized per PPTA 2026!
    majorHeading(isEn ? 'ABSTRAK' : 'ABSTRACT', {
      includeInToc: false,
      spaceBeforeTwips: 480,
    }),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 120, line: 240 },
      children: [
        pptaTextRun(`${authorUpper}. `, {
          sizePt: 12,
          bold: true,
          italics: true,
        }),
        pptaTextRun(
          isEn
            ? `${absTitleId}. Dibimbing oleh ${supListId}.`
            : `${absTitleEn}. Supervised by ${supListEn}.`,
          { sizePt: 12, italics: true },
        ),
      ],
    }),
    bodyParagraph(isEn ? data.abstractId : data.abstractEn, 240, true, true),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 120, after: 0, line: 240 },
      children: [
        pptaTextRun(isEn ? 'Kata kunci: ' : 'Keywords: ', {
          sizePt: 12,
          bold: true,
          italics: true,
        }),
        pptaTextRun((isEn ? sortedKwId : sortedKwEn).join(', '), { sizePt: 12, italics: true }),
      ],
    }),
  ];

  return {
    id: 'abstract_paired',
    label: 'Abstrak & Abstract',
    breakPolicy: overrides?.breakPolicy ?? 'page',
    pageNumberMode: overrides?.pageNumberMode ?? 'roman_continue',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Tesis / Disertasi / Prototipe / Proyek: RINGKASAN (1-2 pages) and SUMMARY (1-2 pages, italic)
 * are separate puzzle blocks so each starts cleanly on its own page.
 */
export function buildSummaryBlock(
  ctx: BlockBuildContext,
  which: 'primary' | 'secondary',
  overrides?: Partial<Pick<DocBlock, 'breakPolicy' | 'pageNumberMode'>>,
): DocBlock {
  const { data, isEn, absTitleId, absTitleEn, supListId, supListEn, sortedKwId, sortedKwEn } = ctx;
  const authorUpper = formatAuthorNamesUpper(ctx);
  const isItalic = which === 'secondary';
  const showEnglish = (isEn && which === 'primary') || (!isEn && which === 'secondary');
  const heading = showEnglish ? 'SUMMARY' : 'RINGKASAN';
  const bodyText = showEnglish
    ? data.ringkasanEn?.trim() || data.abstractEn
    : data.ringkasanId?.trim() || data.abstractId;

  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(heading, { includeInToc: false, pageBreakBefore: opts?.pageBreakBefore }),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 160, line: 240 },
      children: [
        pptaTextRun(`${authorUpper}. `, {
          sizePt: 12,
          bold: true,
          italics: isItalic,
        }),
        pptaTextRun(
          showEnglish
            ? `${absTitleEn}. Supervised by ${supListEn}.`
            : `${absTitleId}. Dibimbing oleh ${supListId}.`,
          { sizePt: 12, italics: isItalic },
        ),
      ],
    }),
    ...bodyText
      .split(/\n+/)
      .filter((x) => x.trim())
      .map((pText) => bodyParagraph(pText.trim(), 240, true, isItalic)),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 160, line: 240 },
      children: [
        pptaTextRun(showEnglish ? 'Keywords: ' : 'Kata kunci: ', {
          sizePt: 12,
          bold: true,
          italics: isItalic,
        }),
        pptaTextRun((showEnglish ? sortedKwEn : sortedKwId).join(', '), {
          sizePt: 12,
          italics: isItalic,
        }),
      ],
    }),
  ];

  return {
    id: which === 'primary' ? 'summary_primary' : 'summary_secondary',
    label: heading,
    breakPolicy: overrides?.breakPolicy ?? 'page',
    pageNumberMode: overrides?.pageNumberMode ?? 'roman_continue',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Official PPTA 2026 Suplemen 1 P15:
 * Tim Penguji MUST sit on an EVEN (left) page, NO page number, directly facing Lembar Pengesahan.
 */
export function buildExaminersBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn, workTitleCase } = ctx;
  const children: DocChild[] = [
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 600, after: 160, line: 240 },
      children: [
        pptaTextRun(
          data.templateId.startsWith('disertasi')
            ? isEn
              ? 'External Examiners in the Closed Doctoral Examination:'
              : 'Penguji Luar Komisi Pembimbing pada Ujian Tertutup Disertasi:'
            : isEn
              ? `Examiner Panel in the ${workTitleCase} Exam:`
              : `Tim Penguji pada Ujian ${workTitleCase}:`,
          { sizePt: 12 },
        ),
      ],
    }),
    new Paragraph({
      indent: { left: cmToTwips(0.5) },
      spacing: { after: 80, line: 240 },
      children: [pptaTextRun(`1  ${data.examiner1Name}`, { sizePt: 12 })],
    }),
    ...(data.examiner2Name.trim()
      ? [
          new Paragraph({
            indent: { left: cmToTwips(0.5) },
            spacing: { after: 80, line: 240 },
            children: [pptaTextRun(`2  ${data.examiner2Name}`, { sizePt: 12 })],
          }),
        ]
      : []),
  ];

  return {
    id: 'examiners',
    label: 'Tim Penguji (Halaman Genap)',
    breakPolicy: 'section_even',
    pageNumberMode: 'none',
    hideFirstPageNumber: false,
    render: () => children,
  };
}

/**
 * Official PPTA 2026 Suplemen 1 P15:
 * Lembar Pengesahan MUST sit on an ODD (right) page, NO page number, facing Tim Penguji.
 */
export function buildApprovalBlock(
  ctx: BlockBuildContext,
  overrides?: Partial<Pick<DocBlock, 'breakPolicy'>>,
): DocBlock {
  const { data, isEn, tpl, workTitleCase, primaryTitle, hasSecondSup, hasThirdSup } = ctx;
  const isGroup = Boolean(tpl.isGroup && data.groupMembers.length > 0);
  const nameParagraphs = isGroup
    ? data.groupMembers.map(
        (m, idx) =>
          new Paragraph({
            spacing: { after: idx === data.groupMembers.length - 1 ? 80 : 40, line: 240 },
            children: [pptaTextRun(`${idx + 1}. ${m.name}`, { sizePt: 12 })],
          }),
      )
    : [
        new Paragraph({
          spacing: { after: 80, line: 240 },
          children: [pptaTextRun(data.authorName, { sizePt: 12 })],
        }),
      ];
  const nimParagraphs = isGroup
    ? data.groupMembers.map(
        (m, idx) =>
          new Paragraph({
            spacing: { after: idx === data.groupMembers.length - 1 ? 160 : 40, line: 240 },
            children: [pptaTextRun(`${idx + 1}. ${m.nim}`, { sizePt: 12 })],
          }),
      )
    : [
        new Paragraph({
          spacing: { after: 160, line: 240 },
          children: [pptaTextRun(data.nim, { sizePt: 12 })],
        }),
      ];

  const children: DocChild[] = [
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 24, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [
                    pptaTextRun(isEn ? `${workTitleCase} Title` : `Judul ${workTitleCase}`, {
                      sizePt: 12,
                    }),
                  ],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [pptaTextRun(':', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 73, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [pptaTextRun(primaryTitle, { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 24, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [pptaTextRun(isEn ? 'Name' : 'Nama', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [pptaTextRun(':', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 73, type: WidthType.PERCENTAGE },
              children: nameParagraphs,
            }),
          ],
        }),
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 24, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 160, line: 240 },
                  children: [pptaTextRun(isEn ? 'Student ID (NIM)' : 'NIM', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 160, line: 240 },
                  children: [pptaTextRun(':', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 73, type: WidthType.PERCENTAGE },
              children: nimParagraphs,
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 280, after: 200, line: 240 },
      children: [pptaTextRun(isEn ? 'Approved by' : 'Disetujui oleh', { sizePt: 12 })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  spacing: { before: 120, after: 40, line: 240 },
                  children: [pptaTextRun(isEn ? '1st supervisor:' : 'Pembimbing 1:', { sizePt: 12 })],
                }),
                new Paragraph({
                  spacing: { after: 180, line: 240 },
                  children: [pptaTextRun(data.supervisor1Name, { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 180, line: 240 },
                  children: [pptaTextRun('__________________', { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        ...(hasSecondSup
          ? [
              new TableRow({
                children: [
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 58, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        spacing: { before: 120, after: 40, line: 240 },
                        children: [
                          pptaTextRun(isEn ? '2nd supervisor:' : 'Pembimbing 2:', { sizePt: 12 }),
                        ],
                      }),
                      new Paragraph({
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun(data.supervisor2Name, { sizePt: 12 })],
                      }),
                    ],
                  }),
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 42, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun('__________________', { sizePt: 12 })],
                      }),
                    ],
                  }),
                ],
              }),
            ]
          : []),
        ...(hasThirdSup
          ? [
              new TableRow({
                children: [
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 58, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        spacing: { before: 120, after: 40, line: 240 },
                        children: [
                          pptaTextRun(isEn ? '3rd supervisor:' : 'Pembimbing 3:', { sizePt: 12 }),
                        ],
                      }),
                      new Paragraph({
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun(data.supervisor3Name || '', { sizePt: 12 })],
                      }),
                    ],
                  }),
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 42, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun('__________________', { sizePt: 12 })],
                      }),
                    ],
                  }),
                ],
              }),
            ]
          : []),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 280, after: 200, line: 240 },
      children: [pptaTextRun(isEn ? 'Acknowledged by' : 'Diketahui oleh', { sizePt: 12 })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  spacing: { before: 120, after: 40, line: 240 },
                  children: [
                    pptaTextRun(
                      isEn
                        ? `Head of ${data.studyProgram} Study Program:`
                        : `Ketua Program Studi ${data.studyProgram}:`,
                      { sizePt: 12 },
                    ),
                  ],
                }),
                new Paragraph({
                  spacing: { after: 20, line: 240 },
                  children: [pptaTextRun(data.headOfProdiName, { sizePt: 12 })],
                }),
                new Paragraph({
                  spacing: { after: 180, line: 240 },
                  children: [
                    pptaTextRun(`${isEn ? 'Employee ID (NIP)' : 'NIP'} ${data.headOfProdiNip}`, {
                      sizePt: 12,
                    }),
                  ],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 240, line: 240 },
                  children: [pptaTextRun('__________________', { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        ...(data.showSecondOfficial !== false
          ? [
              new TableRow({
                children: [
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 58, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        spacing: { before: 120, after: 40, line: 240 },
                        children: [pptaTextRun(`${data.headOfDeptTitle}:`, { sizePt: 12 })],
                      }),
                      new Paragraph({
                        spacing: { after: 20, line: 240 },
                        children: [pptaTextRun(data.headOfDeptName, { sizePt: 12 })],
                      }),
                      new Paragraph({
                        spacing: { after: 180, line: 240 },
                        children: [
                          pptaTextRun(
                            `${isEn ? 'Employee ID (NIP)' : 'NIP'} ${data.headOfDeptNip}`,
                            { sizePt: 12 },
                          ),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 42, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { after: 240, line: 240 },
                        children: [pptaTextRun('__________________', { sizePt: 12 })],
                      }),
                    ],
                  }),
                ],
              }),
            ]
          : []),
      ],
    }),
    ...emptyLine(2),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              children: data.templateId.startsWith('disertasi')
                ? [
                    new Paragraph({
                      spacing: { after: 40, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Closed Exam Date' : 'Tanggal Ujian Tertutup'}: ${data.examDate}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                    new Paragraph({
                      spacing: { after: 0, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Promotion Exam Date' : 'Tanggal Ujian Promosi'}: ${data.graduationMonthYear}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                  ]
                : [
                    new Paragraph({
                      spacing: { after: 0, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Exam Date' : 'Tanggal Ujian'}: ${data.examDate}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                  ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 0, line: 240 },
                  children: [
                    pptaTextRun(
                      `${isEn ? 'Completion Date' : 'Tanggal Lulus'}: ${data.graduationMonthYear}`,
                      { sizePt: 12 },
                    ),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
  ];

  return {
    id: 'approval',
    label: 'Lembar Pengesahan (Halaman Ganjil)',
    breakPolicy: overrides?.breakPolicy ?? 'section_odd',
    pageNumberMode: 'none',
    hideFirstPageNumber: false,
    render: () => children,
  };
}

export function buildPrefaceBlock(
  ctx: BlockBuildContext,
  overrides?: Partial<Pick<DocBlock, 'breakPolicy' | 'pageNumberMode'>>,
): DocBlock {
  const { data, isEn, lineVal } = ctx;
  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(isEn ? 'PREFACE' : 'PRAKATA', {
      includeInToc: false,
      pageBreakBefore: opts?.pageBreakBefore,
    }),
    ...data.prakata
      .split(/\n+/)
      .filter((p) => p.trim())
      .map((p) => bodyParagraph(p.trim(), lineVal, true)),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(`Bogor, ${data.graduationMonthYear}`, { sizePt: 12 })],
    }),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(data.authorName, { sizePt: 12 })],
    }),
  ];

  return {
    id: 'preface',
    label: 'Prakata',
    breakPolicy: overrides?.breakPolicy ?? 'section_next',
    pageNumberMode: overrides?.pageNumberMode ?? 'roman_continue',
    hideFirstPageNumber: false,
    render,
  };
}

export function buildTocBlock(ctx: BlockBuildContext): DocBlock {
  const { isEn } = ctx;
  return {
    id: 'toc',
    label: 'Daftar Isi',
    breakPolicy: 'page',
    pageNumberMode: 'roman_continue',
    hideFirstPageNumber: false,
    render: (opts) => [
      majorHeading(isEn ? 'TABLE OF CONTENTS' : 'DAFTAR ISI', {
        includeInToc: false,
        pageBreakBefore: opts?.pageBreakBefore,
      }),
      new TableOfContents(isEn ? 'Table of Contents' : 'Daftar Isi', {
        hyperlink: true,
        headingStyleRange: '1-3',
      }),
    ],
  };
}

/**
 * Official PPTA 2026: DAFTAR TABEL, DAFTAR GAMBAR, DAFTAR LAMPIRAN flow sequentially on ONE page
 * with hanging indent + right-aligned page number (no dot leader). Omits DAFTAR TABEL if exactly 1 table.
 */
export function buildIllustrationListsBlock(
  ctx: BlockBuildContext,
  opts?: { includeAppendicesList?: boolean },
): DocBlock {
  const { data, isEn, printableWidthTwips } = ctx;
  const userTables = data.tables || [];
  const showTableList = userTables.length === 0 || userTables.length >= 2;
  const includeApp = opts?.includeAppendicesList !== false;

  const render = (renderOpts?: { pageBreakBefore?: boolean }): DocChild[] => {
    const children: DocChild[] = [];
    if (showTableList) {
      children.push(
        majorHeading(isEn ? 'LIST OF TABLES' : 'DAFTAR TABEL', {
          includeInToc: true,
          pageBreakBefore: renderOpts?.pageBreakBefore,
        }),
      );
      if (userTables.length >= 2) {
        userTables.forEach((tbl, ti) => {
          const num = tbl.tableNumber.replace(/[.:]+$/, '') || String(ti + 1);
          children.push(
            listEntryParagraph(
              num,
              normalizeTableCaptionPpta(tbl.caption),
              String(ti + 3),
              printableWidthTwips,
            ),
          );
        });
      } else {
        children.push(
          listEntryParagraph(
            '1',
            isEn
              ? 'Summary of primary evaluation parameters (omit list if only 1 table)'
              : 'Ringkasan parameter evaluasi utama penelitian (jika tabel hanya satu tidak perlu dibuat daftar)',
            '5',
            printableWidthTwips,
          ),
        );
      }
    }

    children.push(
      majorHeading(isEn ? 'LIST OF FIGURES' : 'DAFTAR GAMBAR', {
        includeInToc: true,
        pageBreakBefore: !showTableList ? renderOpts?.pageBreakBefore : false,
        spaceBeforeTwips: showTableList ? 480 : 0,
      }),
      listEntryParagraph(
        '1',
        isEn
          ? 'Research methodology flowchart (omit list if only 1 figure)'
          : 'Bagan alir tahapan penelitian (jika gambar hanya satu tidak perlu dibuat daftar)',
        '3',
        printableWidthTwips,
      ),
    );

    if (includeApp) {
      children.push(
        majorHeading(isEn ? 'LIST OF APPENDICES' : 'DAFTAR LAMPIRAN', {
          includeInToc: true,
          spaceBeforeTwips: 480,
        }),
        listEntryParagraph(
          '1',
          isEn
            ? 'Supporting research instruments and data (omit list if only 1 appendix)'
            : 'Instrumen dan data pendukung penelitian (jika lampiran hanya satu tidak perlu dibuat daftar)',
          '9',
          printableWidthTwips,
        ),
      );
    }

    return children;
  };

  return {
    id: 'illustration_lists',
    label: 'Daftar Tabel, Gambar & Lampiran',
    breakPolicy: 'page',
    pageNumberMode: 'roman_continue',
    hideFirstPageNumber: false,
    render,
  };
}

/**
 * Self-contained modular chapter block — scales to any number of subchapters & embedded tables,
 * and can also be composed standalone if the user exports a single chapter!
 */
export function buildChapterBlock(
  ctx: BlockBuildContext,
  ch: ChapterContent,
  chapterIndex: number,
  tablesForChapter: AttachedPptaTable[],
): DocBlock {
  const { lineVal } = ctx;
  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => {
    const children: DocChild[] = [
      majorHeading(`${ch.roman} ${ch.title.toUpperCase()}`, {
        includeInToc: true,
        pageBreakBefore: opts?.pageBreakBefore,
      }),
    ];

    for (const sub of ch.subchapters) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_2,
          keepNext: true,
          keepLines: true,
          spacing: { before: 480, after: 240, line: lineVal },
          children: [pptaTextRun(`${sub.number} ${sub.title}`, { sizePt: 12, bold: true })],
        }),
      );
      for (const pText of sub.body.split(/\n+/).map((x) => x.trim()).filter(Boolean)) {
        children.push(bodyParagraph(pText, lineVal, true));
      }
    }

    for (const tbl of tablesForChapter) {
      children.push(...buildPptaTableDocxNodes(tbl));
    }

    return children;
  };

  return {
    id: `chapter_${ch.id}`,
    label: `${ch.roman} ${ch.title}`,
    breakPolicy: 'section_next',
    pageNumberMode: chapterIndex === 0 ? 'arabic_start' : 'arabic_continue',
    hideFirstPageNumber: true,
    render,
  };
}

export function buildReferencesBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn } = ctx;
  const sortedRefs = [...data.references].sort((a, b) =>
    a.authors.localeCompare(b.authors, 'id', { sensitivity: 'base' }),
  );
  const render = (opts?: { pageBreakBefore?: boolean }): DocChild[] => [
    majorHeading(isEn ? 'REFERENCES' : 'DAFTAR PUSTAKA', {
      includeInToc: true,
      pageBreakBefore: opts?.pageBreakBefore,
    }),
    ...sortedRefs.map((ref) => {
      const formatted = formatBibliographyCSE(ref, data.language, true);
      return new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: {
          left: PPTA_SPECS.indent.hangingBibTwips,
          hanging: PPTA_SPECS.indent.hangingBibTwips,
        },
        spacing: { before: 0, after: 80, line: 240 },
        children: formatted.segments.map((seg) =>
          pptaTextRun(seg.text, { sizePt: 12, italics: seg.italic }),
        ),
      });
    }),
  ];

  return {
    id: 'references',
    label: 'Daftar Pustaka',
    breakPolicy: 'section_next',
    pageNumberMode: 'arabic_continue',
    hideFirstPageNumber: true,
    render,
  };
}

export function buildAppendicesBlock(ctx: BlockBuildContext): DocBlock {
  const { isEn } = ctx;
  return {
    id: 'appendices',
    label: 'Lampiran',
    breakPolicy: 'section_next',
    pageNumberMode: 'arabic_continue',
    hideFirstPageNumber: true,
    render: (opts) => [
      majorHeading(isEn ? 'APPENDICES' : 'LAMPIRAN', {
        includeInToc: true,
        pageBreakBefore: opts?.pageBreakBefore,
      }),
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: 120, after: 120, line: 240 },
        children: [
          pptaTextRun(
            isEn
              ? 'Appendix 1 Supporting research instruments and data'
              : 'Lampiran 1 Instrumen dan data pendukung penelitian',
            { sizePt: 12 },
          ),
        ],
      }),
    ],
  };
}

export function buildBiographyBlock(ctx: BlockBuildContext): DocBlock {
  const { data, isEn, tpl, lineVal } = ctx;
  const isGroup = Boolean(tpl.isGroup && data.groupMembers.length > 0);
  return {
    id: 'biography',
    label: 'Riwayat Hidup',
    breakPolicy: 'section_next',
    pageNumberMode: 'arabic_continue',
    hideFirstPageNumber: true,
    render: (opts) => {
      const children: DocChild[] = [
        majorHeading(isEn ? 'BIOGRAPHY' : 'RIWAYAT HIDUP', {
          includeInToc: true,
          pageBreakBefore: opts?.pageBreakBefore,
        }),
      ];

      if (isGroup) {
        const bioParts = data.biography
          .split(/\n\s*---+\s*\n/)
          .map((s) => s.trim())
          .filter(Boolean);
        data.groupMembers.forEach((m, idx) => {
          children.push(
            new Paragraph({
              alignment: AlignmentType.LEFT,
              keepNext: true,
              keepLines: true,
              spacing: { before: idx === 0 ? 120 : 360, after: 120, line: lineVal },
              children: [
                pptaTextRun(
                  `${isEn ? 'Author' : 'Penulis'} ${idx + 1}: ${m.name} (${m.nim})`,
                  { sizePt: 12, bold: true },
                ),
              ],
            }),
          );
          const memberBio =
            bioParts[idx] ||
            (idx === 0 && bioParts.length === 1
              ? bioParts[0]
              : isEn
                ? `[Write brief biography for ${m.name} (${m.nim}) here.]`
                : `[Tulis riwayat hidup singkat ${m.name} (${m.nim}) di sini.]`);
          for (const p of memberBio.split(/\n+/).map((x) => x.trim()).filter(Boolean)) {
            children.push(bodyParagraph(p, lineVal, true));
          }
        });
      } else {
        for (const p of data.biography.split(/\n+/).map((x) => x.trim()).filter(Boolean)) {
          children.push(bodyParagraph(p, lineVal, true));
        }
      }

      return children;
    },
  };
}

// ==================== TEMPLATE RECIPES & COMPOSER ====================

function distributeTablesToChapters(
  chapters: ChapterContent[],
  tables: AttachedPptaTable[],
): AttachedPptaTable[][] {
  const buckets: AttachedPptaTable[][] = chapters.map(() => []);
  const placed = new Set<string>();
  const matchesHint = (ch: ChapterContent, hint: AttachedPptaTable['targetChapterHint']) => {
    const key = `${ch.id} ${ch.title}`.toLowerCase();
    if (hint === 'pendahuluan') return /pendahuluan|introduction/.test(key);
    if (hint === 'metode') return /metode|method/.test(key);
    return /hasil|result|deskripsi|description|kasus|case|topik|topic/.test(key);
  };

  for (let i = 0; i < chapters.length; i++) {
    for (const tbl of tables) {
      if (!placed.has(tbl.id) && matchesHint(chapters[i], tbl.targetChapterHint)) {
        buckets[i].push(tbl);
        placed.add(tbl.id);
      }
    }
  }
  if (chapters.length > 0) {
    for (const tbl of tables) {
      if (!placed.has(tbl.id)) {
        buckets[chapters.length - 1].push(tbl);
        placed.add(tbl.id);
      }
    }
  }
  return buckets;
}

/**
 * Selects the exact modular puzzle-piece recipe for each IPB PPTA 2026 template track.
 */
export function assembleBlocksForTemplate(ctx: BlockBuildContext): DocBlock[] {
  const { data, tpl } = ctx;
  const tableBuckets = distributeTablesToChapters(data.chapters, data.tables || []);
  const chapterBlocks = data.chapters.map((ch, idx) =>
    buildChapterBlock(ctx, ch, idx, tableBuckets[idx] || []),
  );

  // Recipe A: Proposal Kolokium / Sempro (clean pre-defense: no Copyright, no Examiners, no Biography)
  if (data.templateId === 'kolokium_sempro') {
    return [
      buildCoverBlock(ctx),
      buildAbstractPairedBlock(ctx, { breakPolicy: 'section_next', pageNumberMode: 'roman_start' }),
      buildApprovalBlock(ctx, { breakPolicy: 'section_odd' }),
      buildPrefaceBlock(ctx, { breakPolicy: 'section_next', pageNumberMode: 'roman_continue' }),
      buildTocBlock(ctx),
      buildIllustrationListsBlock(ctx, { includeAppendicesList: false }),
      ...chapterBlocks,
      buildReferencesBlock(ctx),
    ];
  }

  // Recipe B: Makalah Seminar Hasil (concise paper: Cover, Abstract, Chapters, References)
  if (data.templateId === 'makalah_semhas') {
    return [
      buildCoverBlock(ctx),
      buildAbstractPairedBlock(ctx, { breakPolicy: 'section_next', pageNumberMode: 'roman_start' }),
      ...chapterBlocks,
      buildReferencesBlock(ctx),
    ];
  }

  const includeHighlights = data.includeHighlights !== false;
  const includeGraphical = data.includeGraphicalAbstract !== false;

  const frontRomanBlocks: DocBlock[] = [];
  const nextRomanOverrides = () =>
    frontRomanBlocks.length === 0
      ? ({ breakPolicy: 'section_next', pageNumberMode: 'roman_start' } as const)
      : ({ breakPolicy: 'page', pageNumberMode: 'roman_continue' } as const);

  if (includeHighlights) {
    frontRomanBlocks.push(buildHighlightsBlock(ctx, nextRomanOverrides()));
  }
  if (includeGraphical) {
    frontRomanBlocks.push(buildGraphicalAbstractBlock(ctx, nextRomanOverrides()));
  }

  // Recipe C: Tesis, Disertasi, Prototipe, Proyek, TA Kelompok (RINGKASAN + SUMMARY separate pages)
  if (tpl.usesGraphicalSummary) {
    frontRomanBlocks.push(buildSummaryBlock(ctx, 'primary', nextRomanOverrides()));
    frontRomanBlocks.push(buildSummaryBlock(ctx, 'secondary', nextRomanOverrides()));
    return [
      buildCoverBlock(ctx),
      buildDeclarationBlock(ctx),
      buildCopyrightBlock(ctx),
      ...frontRomanBlocks,
      buildExaminersBlock(ctx),
      buildApprovalBlock(ctx),
      buildPrefaceBlock(ctx),
      buildTocBlock(ctx),
      buildIllustrationListsBlock(ctx),
      ...chapterBlocks,
      buildReferencesBlock(ctx),
      buildAppendicesBlock(ctx),
      buildBiographyBlock(ctx),
    ];
  }

  // Recipe D: Skripsi (Sain-Tek-Kes & Sos-Eko-Hum, ABSTRAK + ABSTRACT paired on 1 page)
  frontRomanBlocks.push(buildAbstractPairedBlock(ctx, nextRomanOverrides()));
  return [
    buildCoverBlock(ctx),
    buildDeclarationBlock(ctx),
    buildCopyrightBlock(ctx),
    ...frontRomanBlocks,
    buildExaminersBlock(ctx),
    buildApprovalBlock(ctx),
    buildPrefaceBlock(ctx),
    buildTocBlock(ctx),
    buildIllustrationListsBlock(ctx),
    ...chapterBlocks,
    buildReferencesBlock(ctx),
    buildAppendicesBlock(ctx),
    buildBiographyBlock(ctx),
  ];
}

function makeNumberedHeaders(withEmptyFirst: boolean) {
  return {
    default: new Header({
      children: [
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [
            new TextRun({
              children: [PageNumber.CURRENT],
              font: FONT,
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
              font: FONT,
              size: ptToHalfPoints(12),
              color: '000000',
            }),
          ],
        }),
      ],
    }),
    ...(withEmptyFirst ? { first: new Header({ children: [] }) } : {}),
  };
}

function makeEmptyHeaders() {
  return {
    default: new Header({ children: [] }),
    even: new Header({ children: [] }),
    first: new Header({ children: [] }),
  };
}

function isNumberModeCompatible(prev: BlockPageNumberMode, next: BlockPageNumberMode): boolean {
  if (prev === 'none' && next === 'none') return true;
  if ((prev === 'roman_start' || prev === 'roman_continue') && next === 'roman_continue') {
    return true;
  }
  if ((prev === 'arabic_start' || prev === 'arabic_continue') && next === 'arabic_continue') {
    return true;
  }
  return false;
}

/**
 * Deterministic Composer: merges puzzle blocks into Word Sections cleanly.
 * - Compatible 'page' blocks stay in the same Section with an explicit page-break paragraph.
 * - Blocks changing numbering, parity (EVEN/ODD), or titlePage automatically open a new Section.
 */
export function composeBlocksIntoSections(
  blocks: DocBlock[],
  ctx: BlockBuildContext,
): ISectionOptions[] {
  interface SectionGroup {
    breakPolicy: BlockBreakPolicy;
    pageNumberMode: BlockPageNumberMode;
    hideFirstPageNumber: boolean;
    children: DocChild[];
  }

  const groups: SectionGroup[] = [];

  for (const block of blocks) {
    const prev = groups[groups.length - 1];
    const canMergeIntoPrev =
      prev !== undefined &&
      block.breakPolicy === 'page' &&
      block.hideFirstPageNumber === prev.hideFirstPageNumber &&
      isNumberModeCompatible(prev.pageNumberMode, block.pageNumberMode);

    if (canMergeIntoPrev) {
      // Put <w:pageBreakBefore/> directly on the first paragraph of the merged block:
      // zero blank top lines and zero blank-page overflow traps.
      prev.children.push(...block.render({ pageBreakBefore: true }));
    } else {
      groups.push({
        breakPolicy: groups.length === 0 ? 'start' : block.breakPolicy,
        pageNumberMode: block.pageNumberMode,
        hideFirstPageNumber: block.hideFirstPageNumber,
        children: [...block.render({ pageBreakBefore: false })],
      });
    }
  }

  return groups.map((g, idx): ISectionOptions => {
    const sectionType =
      idx === 0
        ? undefined
        : g.breakPolicy === 'section_even'
          ? SectionType.EVEN_PAGE
          : g.breakPolicy === 'section_odd'
            ? SectionType.ODD_PAGE
            : SectionType.NEXT_PAGE;

    const pageNumbers =
      g.pageNumberMode === 'roman_start'
        ? { start: 1, formatType: NumberFormat.LOWER_ROMAN }
        : g.pageNumberMode === 'roman_continue'
          ? { formatType: NumberFormat.LOWER_ROMAN }
          : g.pageNumberMode === 'arabic_start'
            ? { start: 1, formatType: NumberFormat.DECIMAL }
            : g.pageNumberMode === 'arabic_continue'
              ? { formatType: NumberFormat.DECIMAL }
              : undefined;

    const headers =
      g.pageNumberMode === 'none'
        ? makeEmptyHeaders()
        : makeNumberedHeaders(g.hideFirstPageNumber);

    return {
      properties: {
        ...(sectionType ? { type: sectionType } : {}),
        ...(g.hideFirstPageNumber ? { titlePage: true } : {}),
        page: {
          size: ctx.pageSize,
          margin: ctx.pageMargins,
          ...(pageNumbers ? { pageNumbers } : {}),
        },
      },
      headers,
      children: g.children,
    };
  });
}
