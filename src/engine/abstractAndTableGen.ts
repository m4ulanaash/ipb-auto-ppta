import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import {
  type DocumentLanguage,
  PPTA_SPECS,
  cmToTwips,
  countWords,
  ptToHalfPoints,
  sortKeywordsAlphabetically,
} from './pptaRules';
import { getElementsByWName, getParagraphText, parseXml, serializeXml } from './xmlUtils';

export interface AbstractBuilderFields {
  language: DocumentLanguage;
  authorName: string;
  title: string;
  supervisors: string;
  background: string;
  objective: string;
  method: string;
  results: string;
  implication: string;
}

export interface GeneratedAbstractBundle {
  paragraph: string;
  wordCount: number;
  isWithin200Limit: boolean;
  warnings: string[];
  suggestedKeywords: string[];
  highlights: string[];
}

const STOPWORDS_ID = new Set([
  'yang', 'dan', 'di', 'ke', 'dari', 'pada', 'dalam', 'untuk', 'dengan', 'oleh', 'sebagai',
  'adalah', 'ialah', 'merupakan', 'ini', 'itu', 'tersebut', 'dapat', 'telah', 'akan', 'secara',
  'bahwa', 'atau', 'serta', 'juga', 'namun', 'tetapi', 'karena', 'sehingga', 'agar', 'supaya',
  'melalui', 'antara', 'terhadap', 'hingga', 'sampai', 'lebih', 'kurang', 'sangat', 'masih',
  'sudah', 'belum', 'tidak', 'bukan', 'hanya', 'semua', 'seluruh', 'berbagai', 'beberapa',
  'penelitian', 'kajian', 'studi', 'hasil', 'menunjukkan', 'bertujuan', 'menggunakan', 'dilakukan',
  'berdasarkan', 'metode', 'analisis', 'data', 'nilai', 'tingkat', 'jumlah', 'bagian', 'proses',
  'pengaruh', 'hubungan', 'perbandingan', 'evaluasi', 'pengembangan', 'penerapan', 'implementasi',
  'diharapkan', 'memberikan', 'menjadi', 'memiliki', 'mempunyai', 'terdiri', 'atas', 'bagi',
  'setiap', 'masing', 'satu', 'dua', 'tiga', 'empat', 'lima', 'tahun', 'bulan', 'hari', 'waktu',
  'tempat', 'lokasi', 'secara', 'utama', 'baru', 'tinggi', 'rendah', 'besar', 'kecil', 'baik',
]);

const STOPWORDS_EN = new Set([
  'the', 'and', 'of', 'to', 'in', 'a', 'an', 'for', 'with', 'on', 'by', 'from', 'as', 'at', 'is',
  'are', 'was', 'were', 'be', 'been', 'being', 'this', 'that', 'these', 'those', 'it', 'its',
  'or', 'but', 'not', 'can', 'could', 'will', 'would', 'should', 'may', 'might', 'has', 'have',
  'had', 'also', 'more', 'most', 'very', 'such', 'than', 'into', 'over', 'under', 'between',
  'through', 'during', 'across', 'study', 'research', 'results', 'showed', 'show', 'aims',
  'aimed', 'using', 'used', 'based', 'method', 'methods', 'analysis', 'data', 'findings',
  'expected', 'provide', 'significant', 'significantly', 'development', 'evaluation', 'high', 'low',
]);

function ensurePeriod(s: string): string {
  const t = s.trim();
  if (!t) return '';
  return /[.!?]$/.test(t) ? t : `${t}.`;
}

function truncateAtLimit(s: string, maxChars: number): string {
  const clean = s.trim().replace(/\s+/g, ' ');
  if (clean.length <= maxChars) return clean;
  const cut = clean.slice(0, maxChars - 1);
  const lastSpace = cut.lastIndexOf(' ');
  const base = lastSpace > maxChars * 0.6 ? cut.slice(0, lastSpace) : cut;
  return `${base.replace(/[,;:\s]+$/, '')}.`;
}

/**
 * Extracts up to 5 candidate academic keywords from title + abstract and sorts alphabetically per PPTA 2026.
 */
export function extractKeywordsPpta(
  title: string,
  abstractText: string,
  lang: DocumentLanguage,
  maxCount = 5,
): string[] {
  const stop = lang === 'en' ? STOPWORDS_EN : STOPWORDS_ID;
  const source = `${title} ${title} ${abstractText}`; // Weight title 2x
  const tokens = source
    .replace(/[^a-zA-Z0-9À-ÿ\-/\s]/g, ' ')
    .split(/\s+/)
    .map((w) => w.trim())
    .filter((w) => w.length >= 3 && !/^\d+$/.test(w));

  const freq = new Map<string, { display: string; score: number }>();

  // Unigrams
  for (const tok of tokens) {
    const low = tok.toLowerCase();
    if (stop.has(low)) continue;
    const isAcronym = /^[A-Z0-9]{2,8}$/.test(tok);
    const prev = freq.get(low);
    freq.set(low, {
      display: isAcronym ? tok : prev?.display || low,
      score: (prev?.score || 0) + (isAcronym ? 2.2 : 1),
    });
  }

  // Meaningful bigrams (e.g. "validasi format", "machine learning", "kelembapan tanah")
  for (let i = 0; i < tokens.length - 1; i++) {
    const w1 = tokens[i];
    const w2 = tokens[i + 1];
    const l1 = w1.toLowerCase();
    const l2 = w2.toLowerCase();
    if (stop.has(l1) || stop.has(l2)) continue;
    if (l1 === l2) continue;
    const key = `${l1} ${l2}`;
    const disp = `${/^[A-Z0-9]{2,8}$/.test(w1) ? w1 : l1} ${/^[A-Z0-9]{2,8}$/.test(w2) ? w2 : l2}`;
    const prev = freq.get(key);
    freq.set(key, {
      display: prev?.display || disp,
      score: (prev?.score || 0) + 1.6,
    });
  }

  const ranked = Array.from(freq.entries())
    .sort((a, b) => b[1].score - a[1].score)
    .map(([, v]) => v.display);

  // Deduplicate overlapping terms (avoid picking both "validasi" and "validasi format")
  const selected: string[] = [];
  for (const cand of ranked) {
    if (selected.length >= maxCount) break;
    const candLow = cand.toLowerCase();
    const overlaps = selected.some((s) => {
      const sLow = s.toLowerCase();
      return sLow.includes(candLow) || candLow.includes(sLow);
    });
    if (!overlaps) selected.push(cand);
  }

  return sortKeywordsAlphabetically(selected.join(', '));
}

/**
 * Composes a 1-paragraph PPTA 2026 Abstract (<=200 words) + alphabetically sorted keywords + <=100-char Highlights!
 */
export function composeAbstract2026(fields: AbstractBuilderFields): GeneratedAbstractBundle {
  const parts = [
    fields.background,
    fields.objective,
    fields.method,
    fields.results,
    fields.implication,
  ]
    .map(ensurePeriod)
    .filter(Boolean);

  const paragraph = parts.join(' ').replace(/\s+/g, ' ').trim();
  const wordCount = countWords(paragraph);
  const warnings: string[] = [];

  if (wordCount > PPTA_SPECS.limits2026.abstractMaxWords) {
    warnings.push(
      `Jumlah kata ${wordCount} melebihi batas resmi PPTA 2026 (maks. 200 kata). Padatkan sekitar ${wordCount - 200} kata.`,
    );
  }
  if (/\([A-Z][A-Za-zÀ-ÿ\s.&-]+(?:19|20)\d{2}[a-z]?\)/.test(paragraph)) {
    warnings.push('Terdeteksi sitasi pustaka di dalam abstrak, PPTA melarang sitasi pada abstrak.');
  }
  if (/\b(Tabel|Table|Gambar|Figure)\s+\d+/i.test(paragraph)) {
    warnings.push('Terdeteksi acuan Tabel/Gambar di dalam abstrak, tidak diperbolehkan oleh PPTA.');
  }

  const suggestedKeywords = extractKeywordsPpta(fields.title, paragraph, fields.language, 5);

  const rawHighlights = [
    fields.objective,
    fields.method,
    fields.results,
    fields.implication,
  ]
    .filter((x) => x.trim().length > 0)
    .map((x) => truncateAtLimit(ensurePeriod(x), PPTA_SPECS.limits2026.highlightsMaxCharsPerPoint));

  return {
    paragraph,
    wordCount,
    isWithin200Limit: wordCount > 0 && wordCount <= PPTA_SPECS.limits2026.abstractMaxWords,
    warnings,
    suggestedKeywords,
    highlights: rawHighlights,
  };
}

export async function generateAbstractOnlyDocx(params: {
  authorName: string;
  titleId: string;
  titleEn: string;
  supervisorsId: string;
  supervisorsEn: string;
  abstractId: string;
  keywordsId: string;
  abstractEn: string;
  keywordsEn: string;
  highlightsId: string[];
}): Promise<Blob> {
  const FONT = PPTA_SPECS.font.primary;
  const supIdClean = params.supervisorsId.replace(/\.+$/, '');
  const supEnClean = params.supervisorsEn.replace(/\.+$/, '');
  const kwId = sortKeywordsAlphabetically(params.keywordsId).join(', ');
  const kwEn = sortKeywordsAlphabetically(params.keywordsEn).join(', ');

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: PPTA_SPECS.paper.widthTwips,
              height: PPTA_SPECS.paper.heightTwips,
            },
            margin: {
              top: cmToTwips(3),
              bottom: cmToTwips(3),
              left: cmToTwips(4),
              right: cmToTwips(3),
            },
          },
        },
        children: [
          // SOROTAN
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 360, line: 240 },
            children: [
              new TextRun({ text: 'SOROTAN', font: FONT, size: ptToHalfPoints(14), bold: true }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            spacing: { after: 160, line: 240 },
            children: [
              new TextRun({ text: `${params.authorName.toUpperCase()}. `, font: FONT, size: 24, bold: true }),
              new TextRun({
                text: `${params.titleId}. Dibimbing oleh ${supIdClean}.`,
                font: FONT,
                size: 24,
              }),
            ],
          }),
          ...params.highlightsId
            .filter((h) => h.trim())
            .map(
              (h) =>
                new Paragraph({
                  alignment: AlignmentType.BOTH,
                  indent: { left: cmToTwips(0.5), hanging: cmToTwips(0.3) },
                  spacing: { after: 80, line: 240 },
                  children: [new TextRun({ text: `• ${h.trim()}`, font: FONT, size: 24 })],
                }),
            ),

          // ABSTRAK ID
          new Paragraph({
            pageBreakBefore: true,
            alignment: AlignmentType.CENTER,
            spacing: { after: 360, line: 240 },
            children: [
              new TextRun({ text: 'ABSTRAK', font: FONT, size: ptToHalfPoints(14), bold: true }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            spacing: { after: 160, line: 240 },
            children: [
              new TextRun({ text: `${params.authorName.toUpperCase()}. `, font: FONT, size: 24, bold: true }),
              new TextRun({
                text: `${params.titleId}. Dibimbing oleh ${supIdClean}.`,
                font: FONT,
                size: 24,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { firstLine: PPTA_SPECS.indent.firstLineTwips },
            spacing: { after: 160, line: 240 },
            children: [new TextRun({ text: params.abstractId, font: FONT, size: 24 })],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { line: 240 },
            children: [
              new TextRun({ text: 'Kata kunci: ', font: FONT, size: 24, bold: true }),
              new TextRun({ text: kwId, font: FONT, size: 24 }),
            ],
          }),

          // ABSTRACT EN (Italic per PPTA 2026)
          ...(params.abstractEn.trim()
            ? [
                new Paragraph({
                  pageBreakBefore: true,
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 360, line: 240 },
                  children: [
                    new TextRun({ text: 'ABSTRACT', font: FONT, size: ptToHalfPoints(14), bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.BOTH,
                  spacing: { after: 160, line: 240 },
                  children: [
                    new TextRun({
                      text: `${params.authorName.toUpperCase()}. `,
                      font: FONT,
                      size: 24,
                      bold: true,
                      italics: true,
                    }),
                    new TextRun({
                      text: `${params.titleEn}. Supervised by ${supEnClean}.`,
                      font: FONT,
                      size: 24,
                      italics: true,
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.BOTH,
                  indent: { firstLine: PPTA_SPECS.indent.firstLineTwips },
                  spacing: { after: 160, line: 240 },
                  children: [
                    new TextRun({ text: params.abstractEn, font: FONT, size: 24, italics: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.LEFT,
                  spacing: { line: 240 },
                  children: [
                    new TextRun({ text: 'Keywords: ', font: FONT, size: 24, bold: true, italics: true }),
                    new TextRun({ text: kwEn, font: FONT, size: 24, italics: true }),
                  ],
                }),
              ]
            : []),
        ],
      },
    ],
  });

  return Packer.toBlob(doc);
}

// ================= SUPPLEMENT 5: PPTA OPEN / THREE-LINE SCIENTIFIC TABLE GENERATOR =================

export type ColumnAlign = 'left' | 'center' | 'right';

export interface PptaTableSpec {
  language: DocumentLanguage;
  tableNumber: string; // e.g. "1" or "2.1"
  caption: string; // Sentence case, no trailing period!
  headers: string[];
  alignments: ColumnAlign[];
  rows: string[][];
  sourceNote: string; // Placed BEFORE other footnotes per Suplemen 5!
  footnotes: string[]; // Superscript a, b, c...
  fontSizePt: 10 | 11 | 12;
}

export function normalizeTableCaptionPpta(caption: string): string {
  const t = caption.trim().replace(/\.+$/, '');
  if (!t) return '';
  return t.charAt(0).toUpperCase() + t.slice(1);
}

/**
 * Parses pasted Excel/Google Sheets (TSV) or CSV text into table headers + rows.
 */
export function parseSpreadsheetPaste(raw: string): {
  headers: string[];
  rows: string[][];
  alignments: ColumnAlign[];
} | null {
  const lines = raw
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((l) => l.trimEnd())
    .filter((l) => l.trim().length > 0);
  if (lines.length < 2) return null;

  const useTab = lines[0].includes('\t');
  const splitLine = (line: string) =>
    useTab
      ? line.split('\t').map((c) => c.trim())
      : line.split(/,(?=(?:(?:[^"]*"){2})*[^"]*$)/).map((c) => c.trim().replace(/^"|"$/g, ''));

  const headers = splitLine(lines[0]);
  const colCount = headers.length;
  if (colCount < 2) return null;

  const rows = lines.slice(1).map((l) => {
    const cells = splitLine(l);
    while (cells.length < colCount) cells.push('');
    return cells.slice(0, colCount);
  });

  // Auto-detect numeric columns -> right/center align; col 0 always left per Suplemen 5!
  const alignments: ColumnAlign[] = headers.map((_, ci) => {
    if (ci === 0) return 'left';
    const numericCount = rows.filter((r) => /^[\d.,±%\-–\s()]+$/.test(r[ci] || '') && /\d/.test(r[ci] || '')).length;
    return numericCount >= rows.length * 0.6 ? 'right' : 'left';
  });

  return { headers, rows, alignments };
}

export const PPTA_TABLE_PRESETS: Record<string, PptaTableSpec> = {
  statistik: {
    language: 'id',
    tableNumber: '1',
    caption: 'Variasi panjang kepala (HB) dan panjang paruh (BK) spesies burung pada tiga lokasi pengamatan',
    headers: ['Spesies', 'HSBT (mm)', 'CMP (mm)', 'SHB (mm)'],
    alignments: ['left', 'right', 'right', 'right'],
    rows: [
      ['Pycnonotus brunneus', '33,55', '34,50', '36,15'],
      ['Arachnothera longirostra', '47,50', '57,96', '59,40'],
      ['Lanius tigrinus', '39,40', '40,85', '36,65'],
    ],
    sourceNote: 'Dimodifikasi dari Susanto (2015)',
    footnotes: ['HSBT = hutan sekunder bekas tebangan; CMP = hutan sekitar camp; SHB = semak belukar'],
    fontSizePt: 11,
  },
  evaluasi_sistem: {
    language: 'id',
    tableNumber: '2',
    caption: 'Perbandingan kinerja algoritma klasifikasi pada data uji lapangan',
    headers: ['Model', 'Akurasi (%)', 'Presisi (%)', 'Recall (%)', 'F1-Score (%)'],
    alignments: ['left', 'right', 'right', 'right', 'right'],
    rows: [
      ['Random Forest', '88,40', '87,90', '88,10', '88,00'],
      ['XGBoost', '91,25', '90,80', '91,50', '91,15'],
      ['LightGBM (Usulan)', '94,60', '94,20', '94,85', '94,52'],
    ],
    sourceNote: '',
    footnotes: ['Pengujian menggunakan validasi silang 5-lipat pada 1200 citra daun padi'],
    fontSizePt: 11,
  },
  ekonomi: {
    language: 'id',
    tableNumber: '3',
    caption: 'Perkembangan volume dan nilai ekspor komoditas pertanian Indonesia tahun 2021–2025',
    headers: ['Tahun', 'Volume ekspor (ton)', 'Pertumbuhan (%)', 'Nilai ekspor (ribu US$)'],
    alignments: ['left', 'right', 'right', 'right'],
    rows: [
      ['2021', '115', '3,10', '5,69'],
      ['2022', '106', '3,09', '5,43'],
      ['2023', '124', '16,98', '6,41'],
      ['2024', '138', '11,29', '7,12'],
      ['2025', '151', '9,42', '7,95'],
    ],
    sourceNote: 'BPS (2025)',
    footnotes: ['Angka tahun 2025 merupakan angka sementara'],
    fontSizePt: 11,
  },
};

const toDocxAlign = (a: ColumnAlign) =>
  a === 'center' ? AlignmentType.CENTER : a === 'right' ? AlignmentType.RIGHT : AlignmentType.LEFT;

/**
 * Generates an official Supplement 5 PPTA IPB Open / Three-Line Scientific Table .docx:
 * - Centered caption above table (no period after number, no period at end)
 * - Top rule (1 pt), header bottom rule (0.5 pt), table bottom rule (1 pt), ZERO vertical lines
 * - 10 pt Times New Roman source & superscript footnotes (a, b, c) 3 pt below bottom rule
 */
/**
 * Builds reusable docx nodes (Caption Paragraph + Open Table + 10pt Footnotes)
 * strictly conforming to Supplement 5 PPTA IPB — used both for standalone table export
 * and for direct embedding inside full Thesis/Prototype/Project templates!
 */
export function buildPptaTableDocxNodes(spec: PptaTableSpec): (Paragraph | Table)[] {
  const FONT = PPTA_SPECS.font.primary;
  const labelPrefix = spec.language === 'en' ? 'Table' : 'Tabel';
  const cleanNum = spec.tableNumber.trim().replace(/[.:]+$/, '') || '1';
  const cleanCaption = normalizeTableCaptionPpta(spec.caption);
  const cellSizeHp = ptToHalfPoints(spec.fontSizePt);

  const NONE_BORDER = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const TOP_RULE = { style: BorderStyle.SINGLE, size: 8, color: '000000' }; // 1 pt
  const MID_RULE = { style: BorderStyle.SINGLE, size: 4, color: '000000' }; // 0.5 pt
  const BOTTOM_RULE = { style: BorderStyle.SINGLE, size: 8, color: '000000' }; // 1 pt

  const headerRow = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: spec.headers.map((h, ci) =>
      new TableCell({
        borders: {
          top: TOP_RULE,
          bottom: MID_RULE,
          left: NONE_BORDER,
          right: NONE_BORDER,
        },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [
          new Paragraph({
            alignment: toDocxAlign(spec.alignments[ci] || 'left'),
            indent: { firstLine: 0, left: 0 },
            spacing: { before: 0, after: 0, line: 240 },
            children: [
              new TextRun({ text: h, font: FONT, size: cellSizeHp, bold: true, color: '000000' }),
            ],
          }),
        ],
      }),
    ),
  });

  const dataRows = spec.rows.map((row, ri) => {
    const isLast = ri === spec.rows.length - 1;
    return new TableRow({
      cantSplit: true,
      children: spec.headers.map((_, ci) =>
        new TableCell({
          borders: {
            top: NONE_BORDER,
            bottom: isLast ? BOTTOM_RULE : NONE_BORDER,
            left: NONE_BORDER,
            right: NONE_BORDER,
          },
          margins: { top: 45, bottom: isLast ? 60 : 45, left: 100, right: 100 },
          children: [
            new Paragraph({
              alignment: toDocxAlign(spec.alignments[ci] || 'left'),
              indent: { firstLine: 0, left: 0 },
              spacing: { before: 0, after: 0, line: 240 },
              children: [
                new TextRun({ text: row[ci] || '', font: FONT, size: cellSizeHp, color: '000000' }),
              ],
            }),
          ],
        }),
      ),
    });
  });

  const footnoteParas: Paragraph[] = [];
  let letterIdx = 0;
  const letters = 'abcdefghijklmnopqrstuvwxyz';

  const ensureFnPeriod = (raw: string) => {
    const t = raw.trim();
    return /[.!?]$/.test(t) ? t : `${t}.`;
  };

  if (spec.sourceNote.trim()) {
    const marker = letters[letterIdx++];
    footnoteParas.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { firstLine: 0, left: 0 },
        spacing: { before: 60, after: 20, line: 240 },
        children: [
          new TextRun({ text: marker, font: FONT, size: ptToHalfPoints(10), superScript: true }),
          new TextRun({
            text: ` ${spec.language === 'en' ? 'Source' : 'Sumber'}: ${ensureFnPeriod(spec.sourceNote)}`,
            font: FONT,
            size: ptToHalfPoints(10),
          }),
        ],
      }),
    );
  }

  for (const fn of spec.footnotes.filter((f) => f.trim())) {
    const marker = letters[letterIdx++] || '*';
    footnoteParas.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { firstLine: 0, left: 0 },
        spacing: { before: footnoteParas.length === 0 ? 60 : 0, after: 20, line: 240 },
        children: [
          new TextRun({ text: marker, font: FONT, size: ptToHalfPoints(10), superScript: true }),
          new TextRun({ text: ` ${ensureFnPeriod(fn)}`, font: FONT, size: ptToHalfPoints(10) }),
        ],
      }),
    );
  }

  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      keepNext: true,
      keepLines: true,
      indent: { firstLine: 0, left: 0 },
      spacing: { before: 240, after: 60, line: 240 },
      children: [
        new TextRun({
          text: `${labelPrefix} ${cleanNum}  ${cleanCaption}`,
          font: FONT,
          size: ptToHalfPoints(12),
          color: '000000',
        }),
      ],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: TOP_RULE,
        bottom: BOTTOM_RULE,
        left: NONE_BORDER,
        right: NONE_BORDER,
        insideHorizontal: NONE_BORDER,
        insideVertical: NONE_BORDER,
      },
      rows: [headerRow, ...dataRows],
    }),
    ...footnoteParas,
    new Paragraph({
      spacing: { before: 0, after: 180, line: 240 },
      children: [new TextRun({ text: '', font: FONT, size: 24 })],
    }),
  ];
}

export async function generatePptaTableDocx(spec: PptaTableSpec): Promise<Blob> {
  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: PPTA_SPECS.paper.widthTwips,
              height: PPTA_SPECS.paper.heightTwips,
            },
            margin: {
              top: cmToTwips(3),
              bottom: cmToTwips(3),
              left: cmToTwips(4),
              right: cmToTwips(3),
            },
          },
        },
        children: buildPptaTableDocxNodes(spec),
      },
    ],
  });

  return Packer.toBlob(doc);
}

export type TableInsertPosition =
  | 'after_hasil'
  | 'after_metode'
  | 'before_daftar_pustaka'
  | 'end_of_doc';

/**
 * Directly injects the Supplement 5 PPTA Open Table (caption + table + footnotes)
 * into an existing user .docx file without requiring manual copy-paste!
 */
export async function injectPptaTableIntoExistingDocx(
  targetDocxBuffer: ArrayBuffer,
  spec: PptaTableSpec,
  position: TableInsertPosition,
  originalFileName = 'draft.docx',
): Promise<{ blob: Blob; outputFileName: string; insertedNear: string }> {
  // 1. Generate clean OOXML nodes for the table via docx library
  const tempTableBlob = await generatePptaTableDocx(spec);
  const tempZip = await JSZip.loadAsync(await tempTableBlob.arrayBuffer());
  const tempDocXml = await tempZip.file('word/document.xml')!.async('string');
  const tempDoc = parseXml(tempDocXml);
  const tempBody = getElementsByWName(tempDoc, 'body')[0];
  const tableNodes = Array.from(tempBody.childNodes).filter(
    (n) => n.nodeType === 1 && (n as Element).localName !== 'sectPr',
  );

  // 2. Open user's existing .docx
  const targetZip = await JSZip.loadAsync(targetDocxBuffer);
  const targetDocFile = targetZip.file('word/document.xml');
  if (!targetDocFile) {
    throw new Error('File .docx tujuan tidak valid (word/document.xml tidak ditemukan).');
  }
  const targetDoc = parseXml(await targetDocFile.async('string'));
  const targetBody = getElementsByWName(targetDoc, 'body')[0];
  const bodyChildren = Array.from(targetBody.childNodes).filter((n) => n.nodeType === 1) as Element[];

  // Locate insertion anchor element
  let anchorNode: Element | null = null;
  let insertedNear = 'Akhir Dokumen';

  const findHeadingIndex = (regex: RegExp): number =>
    bodyChildren.findIndex((el) => {
      if (el.localName !== 'p') return false;
      const t = getParagraphText(el).trim();
      return t.length > 0 && t.length < 110 && regex.test(t);
    });

  const findNextChapterAfter = (startIdx: number): Element | null => {
    for (let i = startIdx + 1; i < bodyChildren.length; i++) {
      const el = bodyChildren[i];
      if (el.localName === 'sectPr') return el;
      if (el.localName === 'p') {
        const t = getParagraphText(el).trim();
        if (
          /^(?:(?:BAB|CHAPTER)\s+)?[IVX]{1,4}\s+[A-Z]|^(DAFTAR\s+PUSTAKA|REFERENCES|SIMPULAN|CONCLUSIONS|LAMPIRAN|APPENDICES)$/i.test(
            t,
          ) &&
          t.length < 110
        ) {
          return el;
        }
      }
    }
    return bodyChildren.find((el) => el.localName === 'sectPr') || null;
  };

  if (position === 'after_hasil') {
    const idx = findHeadingIndex(/(HASIL\s+DAN\s+PEMBAHASAN|RESULTS?\s+AND\s+DISCUSSION|DESKRIPSI\s+DAN\s+ANALISIS|DESKRIPSI\s+)/i);
    if (idx !== -1) {
      anchorNode = findNextChapterAfter(idx);
      insertedNear = 'Akhir Bab Hasil & Pembahasan / Deskripsi';
    }
  } else if (position === 'after_metode') {
    const idx = findHeadingIndex(/(?:^|\s)(METODE|METHODS?|METODOLOGI)/i);
    if (idx !== -1) {
      anchorNode = findNextChapterAfter(idx);
      insertedNear = 'Akhir Bab Metode';
    }
  } else if (position === 'before_daftar_pustaka') {
    const idx = findHeadingIndex(/^(DAFTAR\s+PUSTAKA|REFERENCES)$/i);
    if (idx !== -1) {
      anchorNode = bodyChildren[idx];
      insertedNear = 'Sebelum Daftar Pustaka';
    }
  }

  if (!anchorNode) {
    anchorNode = bodyChildren.find((el) => el.localName === 'sectPr') || null;
  }

  for (const node of tableNodes) {
    const imported = targetDoc.importNode(node, true);
    if (anchorNode) {
      targetBody.insertBefore(imported, anchorNode);
    } else {
      targetBody.appendChild(imported);
    }
  }

  targetZip.file('word/document.xml', serializeXml(targetDoc));
  const outBuf = await targetZip.generateAsync({ type: 'arraybuffer' });
  const blob = new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const base = originalFileName.replace(/\.docx$/i, '');
  return {
    blob,
    outputFileName: `${base}_dengan_Tabel_${spec.tableNumber.replace(/[^0-9.]/g, '') || '1'}.docx`,
    insertedNear,
  };
}
