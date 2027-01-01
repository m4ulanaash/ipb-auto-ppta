import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  PageOrientation,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';

(globalThis as unknown as Record<string, unknown>).DOMParser = DOMParser;
(globalThis as unknown as Record<string, unknown>).XMLSerializer = XMLSerializer;

import { extractDocxContext } from '../src/engine/checker/docxExtractor';
import { segmentDocumentBlocks } from '../src/engine/checker/sectionSegmenter';
import {
  buildKbbiDictionaryFromText,
  checkTextWithKbbi,
  isValidKbbiWord,
  lookupWordInKbbi,
  suggestKbbiCorrections,
} from '../src/engine/kbbiSpellchecker';
import { checkDocxCompliance } from '../src/engine/pptaChecker';
import { formatDocxToPpta, formatPlainTextToPpta } from '../src/engine/pptaFormatter';
import {
  generatePptaTemplateDocx,
  getDefaultChaptersForTemplate,
  getDefaultTemplateData,
} from '../src/engine/pptaGenerator';
import {
  PPTA_TEMPLATES,
  formatBibliographyCSE,
  type DocumentTemplateId,
} from '../src/engine/pptaRules';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

interface TestFailure {
  suite: string;
  message: string;
}

const failures: TestFailure[] = [];
let passCount = 0;

function expect(suite: string, cond: boolean, message: string) {
  if (cond) {
    passCount++;
  } else {
    failures.push({ suite, message });
    console.log(`  [FAIL] (${suite}) ${message}`);
  }
}

const DEFAULT_FMT_OPTS = {
  templateId: 'skripsi_saintek' as const,
  language: 'id' as const,
  spacingMode: 'final_1.0' as const,
  marginMode: 'mirror_4333' as const,
  fixCitations: true,
  fixSupplement4: true,
  fixEydTypo: true,
  normalizeChapterHeadings: true,
  fixCaptions: true,
  cleanDoubleSpaces: true,
  formatOpenTables: true,
  fixBibliographySup9: true,
  sortKeywords: true,
};

async function runAdversarialEdgeCaseTests() {
  console.log('\n=== SUITE 1: ADVERSARIAL ANTI-DESTRUCTION & IDEMPOTENCY ===');

  const openTableBorders = {
    top: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
    left: { style: BorderStyle.NONE, size: 0, color: 'auto' },
    right: { style: BorderStyle.NONE, size: 0, color: 'auto' },
    insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'auto' },
    insideVertical: { style: BorderStyle.NONE, size: 0, color: 'auto' },
  };

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 1701, bottom: 1701, left: 2268, right: 1701 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'ABSTRACT', font: 'Times New Roman', size: 28, bold: true })],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { firstLine: 567 },
            children: [
              new TextRun({
                text: 'This study measured 1.250 mg of chlorophyll at 20 °C and evaluated resiko-free outcomes in standard English prose.',
                font: 'Times New Roman',
                size: 24,
                italics: true,
              }),
            ],
          }),
          new Paragraph({
            pageBreakBefore: true,
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'I PENDAHULUAN', font: 'Times New Roman', size: 28, bold: true })],
          }),
          new Paragraph({
            children: [new TextRun({ text: '1.1. Latar Belakang', font: 'Times New Roman', size: 24, bold: true })],
          }),
          new Paragraph({
            children: [
              new TextRun({ text: '1.1', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: '.1 Sub-subbab Valid Tanpa Titik Akhir', font: 'Times New Roman', size: 24 }),
            ],
          }),
          new Paragraph({
            children: [new TextRun({ text: '1.1.2. Sub-subbab Dengan Titik Setelah Nomor', font: 'Times New Roman', size: 24 })],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { firstLine: 567 },
            children: [
              new TextRun({ text: 'Tanaman ', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: 'Oryza sativa', font: 'Times New Roman', size: 24, italics: true }),
              new TextRun({ text: ' menyerap CO', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: '2', font: 'Times New Roman', size: 24, subScript: true }),
              new TextRun({ text: ' dan Zn', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: '2+', font: 'Times New Roman', size: 24, superScript: true }),
              new TextRun({
                text: ' sesuai data pada https://analisa.ipb.ac.id/2000an dan doi:10.1000/100N secara konsisten.',
                font: 'Times New Roman',
                size: 24,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [
              new TextRun({
                text: 'SELECT * FROM sensor_data WHERE temp_c >= 20 AND analisa_id = 1000;',
                font: 'Courier New',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({
                text: 'Tabel 1  Hasil pengukuran pertumbuhan tanaman selada hidroponik',
                font: 'Times New Roman',
                size: 24,
              }),
            ],
          }),
          new Table({
            width: { size: 7937, type: WidthType.DXA },
            borders: openTableBorders,
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Perlakuan', font: 'Times New Roman', size: 22, bold: true })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Bobot (g)', font: 'Times New Roman', size: 22, bold: true })] })] }),
                ],
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'P0', font: 'Times New Roman', size: 22 })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: '125,40', font: 'Times New Roman', size: 22 })] })] }),
                ],
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [
              new TextRun({ text: 'a', font: 'Times New Roman', size: 20, superScript: true }),
              new TextRun({
                text: ' Sumber: Data primer hasil pengukuran lapangan di Bogor pada tahun 2026.',
                font: 'Times New Roman',
                size: 20,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { firstLine: 567 },
            children: [
              new TextRun({ text: 'Pengujian dilakukan pada suhu 20', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: 'oC mengikuti metode (Wijaya, ', font: 'Times New Roman', size: 24 }),
              new TextRun({ text: '2024) dengan hasil yang terukur baik.', font: 'Times New Roman', size: 24 }),
            ],
          }),
        ],
      },
      {
        properties: {
          page: {
            size: { width: 16838, height: 11906, orientation: PageOrientation.LANDSCAPE },
            margin: { top: 1701, bottom: 1701, left: 2268, right: 1701 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'LAMPIRAN', font: 'Times New Roman', size: 28, bold: true })],
          }),
          new Paragraph({
            children: [new TextRun({ text: 'Lampiran 1 Peta lebar pada halaman lanskap', font: 'Times New Roman', size: 24 })],
          }),
        ],
      },
    ],
  });

  const ab = (await Packer.toBuffer(doc)).buffer as ArrayBuffer;
  const pass1 = await formatDocxToPpta(ab, DEFAULT_FMT_OPTS);
  const pass1Buf = await pass1.blob.arrayBuffer();
  const ctx1 = segmentDocumentBlocks(await extractDocxContext(pass1Buf, DEFAULT_FMT_OPTS));

  expect('Adversarial', ctx1.paragraphs.some((p) => p.trimmed === '1.1 Latar Belakang'), '1.1. Latar Belakang -> 1.1 Latar Belakang');
  expect('Adversarial', ctx1.paragraphs.some((p) => p.trimmed === '1.1.1 Sub-subbab Valid Tanpa Titik Akhir'), 'Split-run 1.1.1 MUST NOT be corrupted into "1.1 1"');
  expect('Adversarial', ctx1.paragraphs.some((p) => p.trimmed === '1.1.2 Sub-subbab Dengan Titik Setelah Nomor'), '1.1.2. -> 1.1.2');

  const speciesPara = ctx1.paragraphs.find((p) => p.trimmed.includes('Oryza sativa'));
  expect('Adversarial', Boolean(speciesPara), 'Oryza sativa paragraph exists');
  if (speciesPara) {
    expect('Adversarial', speciesPara.runs.some((r) => r.text.includes('Oryza sativa') && r.italic), 'Inline italic on "Oryza sativa" preserved');
    expect('Adversarial', speciesPara.runs.some((r) => r.text === '2' && r.vertAlign === 'subscript'), 'Subscript CO2 preserved');
    expect('Adversarial', speciesPara.runs.some((r) => r.text === '2+' && r.vertAlign === 'superscript'), 'Superscript Zn2+ preserved');
    expect('Adversarial', speciesPara.trimmed.includes('https://analisa.ipb.ac.id/2000an'), 'URL untouched by EYD/Sup4');
    expect('Adversarial', speciesPara.trimmed.includes('doi:10.1000/100N'), 'DOI untouched by Sup4');
  }

  const fnPara = ctx1.paragraphs.find((p) => p.trimmed.includes('Sumber: Data primer'));
  expect('Adversarial', Boolean(fnPara), 'Table footnote exists');
  if (fnPara) {
    expect('Adversarial', fnPara.dominantSizePt <= 10.5, `Table footnote stays 10 pt (got ${fnPara.dominantSizePt} pt)`);
    expect('Adversarial', fnPara.firstLineTwips === 0, `Table footnote has 0 indent (got ${fnPara.firstLineTwips})`);
    expect('Adversarial', fnPara.firstNonEmptyRunIsSuperscript, 'Table footnote leading superscript "a" preserved');
  }

  const codePara = ctx1.paragraphs.find((p) => p.trimmed.includes('SELECT * FROM'));
  expect('Adversarial', Boolean(codePara), 'Courier New code block exists');
  if (codePara) {
    expect('Adversarial', codePara.dominantFont.toLowerCase().includes('courier new'), `Code block stays Courier New (got ${codePara.dominantFont})`);
    expect('Adversarial', codePara.dominantSizePt === 11, `Code block stays 11 pt (got ${codePara.dominantSizePt})`);
    expect('Adversarial', codePara.trimmed.includes('analisa_id'), 'Code block SQL identifier untouched');
  }

  const sec2 = ctx1.sections[1];
  expect('Adversarial', Boolean(sec2 && sec2.isLandscape && (sec2.widthCm ?? 0) > 28), 'Landscape section remains landscape A4');

  const capPara = ctx1.paragraphs.find((p) => p.trimmed.startsWith('Tabel 1'));
  expect('Adversarial', capPara?.trimmed === 'Tabel 1  Hasil pengukuran pertumbuhan tanaman selada hidroponik', 'Double-space table caption preserved');

  const enAbsPara = ctx1.paragraphs.find((p) => p.trimmed.includes('This study measured'));
  expect('Adversarial', Boolean(enAbsPara), 'English ABSTRACT paragraph exists');
  if (enAbsPara) {
    expect('Adversarial', enAbsPara.trimmed.includes('1.250 mg'), 'English decimal 1.250 in ABSTRACT untouched');
    expect('Adversarial', enAbsPara.isAllItalic, 'English ABSTRACT italic preserved');
  }

  const splitPara = ctx1.paragraphs.find((p) => p.trimmed.includes('Pengujian dilakukan'));
  expect('Adversarial', Boolean(splitPara && splitPara.trimmed.includes('20 °C') && splitPara.trimmed.includes('(Wijaya 2024)')), 'Split-run citation and Celsius fixed');

  const pass2 = await formatDocxToPpta(pass1Buf, DEFAULT_FMT_OPTS);
  const pass2Buf = await pass2.blob.arrayBuffer();
  const ctx2 = segmentDocumentBlocks(await extractDocxContext(pass2Buf, DEFAULT_FMT_OPTS));
  const textDriftCount = ctx1.paragraphs.filter((p, idx) => p.trimmed !== ctx2.paragraphs[idx]?.trimmed).length;
  expect('Idempotency', textDriftCount === 0, `Pass 2 drifted ${textDriftCount} paragraphs`);
  expect('Idempotency', pass2.afterReport.overallScore === pass1.afterReport.overallScore, `Pass 2 score drifted: ${pass1.afterReport.overallScore}% -> ${pass2.afterReport.overallScore}%`);

  // Verify keepNext on subheading and table caption in pass1 XML
  const z1 = await JSZip.loadAsync(pass1Buf);
  const xml1 = await z1.file('word/document.xml')!.async('string');
  const d1 = new DOMParser().parseFromString(xml1, 'application/xml');
  const ps1 = Array.from(d1.getElementsByTagName('w:p'));
  const capNode = ps1.find((n) => (n.textContent || '').includes('Tabel 1  Hasil pengukuran'));
  const subNode = ps1.find((n) => (n.textContent || '').trim() === '1.1 Latar Belakang');
  expect('KeepNext', Boolean(capNode && capNode.getElementsByTagName('w:keepNext').length > 0), 'Table caption MUST have <w:keepNext/>');
  expect('KeepNext', Boolean(subNode && subNode.getElementsByTagName('w:keepNext').length > 0), 'Subheading MUST have <w:keepNext/>');
}

async function runCheckerSymmetryTests() {
  console.log('\n=== SUITE 2: CHECKER AUTOFIXABLE SYMMETRY & CHARCOAL COLOR ===');

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 1701, bottom: 1701, left: 2268, right: 1701 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'ABSTRAK', font: 'Times New Roman', size: 28, bold: true, color: '222222' })],
          }),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { firstLine: 567 },
            children: [
              new TextRun({
                text: 'Penelitian ini menguji sistem nutrisi hidroponik berbasis limbah organik pada skala rumah kaca. Hasil menunjukkan peningkatan biomassa daun yang konsisten pada perlakuan optimum.',
                font: 'Times New Roman',
                size: 24,
                color: '222222',
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [new TextRun({ text: 'Kata kunci: selada, hidroponik, biomassa.', font: 'Times New Roman', size: 24, color: '222222' })],
          }),
          // Missing page break before Chapter I + only Level-4 violation in subheadings
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'I PENDAHULUAN', font: 'Times New Roman', size: 28, bold: true, color: '222222' })],
          }),
          new Paragraph({
            children: [new TextRun({ text: '1.1.1.1 Subjudul Empat Tingkat', font: 'Times New Roman', size: 24, color: '222222' })],
          }),
          new Paragraph({
            pageBreakBefore: true,
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'DAFTAR PUSTAKA', font: 'Times New Roman', size: 28, bold: true, color: '222222' })],
          }),
          // Missing hanging indent
          new Paragraph({
            alignment: AlignmentType.BOTH,
            children: [new TextRun({ text: 'Wijaya A. 2024. Budidaya hidroponik modern. IPB Pr.', font: 'Times New Roman', size: 24, color: '222222' })],
          }),
        ],
      },
    ],
  });

  const ab = (await Packer.toBuffer(doc)).buffer as ArrayBuffer;
  const before = await checkDocxCompliance(ab, DEFAULT_FMT_OPTS);

  const colorCheck = before.checks.find((c) => c.id === 'text-color-black');
  expect('Symmetry', colorCheck?.status === 'warning', `Charcoal #222222 should be warning, got ${colorCheck?.status}`);

  const breaksCheck = before.checks.find((c) => c.id === 'breaks-and-facing-pages');
  expect('Symmetry', breaksCheck?.autoFixable === true, 'Missing page break marks breaks-and-facing-pages autoFixable=true');

  const chCheck = before.checks.find((c) => c.id === 'chapter-format');
  expect('Symmetry', chCheck?.status === 'fail' && chCheck?.autoFixable === false, 'Level-4-only subheading marks chapter-format fail with autoFixable=false');

  const absCheck = before.checks.find((c) => c.id === 'abstract-keywords-2026');
  expect('Symmetry', absCheck?.autoFixable === true, 'Unsorted keywords marks abstract-keywords-2026 autoFixable=true');

  const bibCheck = before.checks.find((c) => c.id === 'bibliography-format-2026');
  expect('Symmetry', bibCheck?.autoFixable === true, 'Missing hanging indent marks bibliography-format-2026 autoFixable=true');

  const formatted = await formatDocxToPpta(ab, DEFAULT_FMT_OPTS);
  expect('Symmetry', formatted.changes.keywordsSorted === 1, 'Formatter sorted keywords alphabetically');
  expect('Symmetry', formatted.afterReport.checks.find((c) => c.id === 'text-color-black')?.status === 'pass', 'Formatter fixed charcoal text to #000000');
  expect('Symmetry', formatted.afterReport.checks.find((c) => c.id === 'bibliography-format-2026')?.status === 'pass', 'Formatter fixed bibliography hanging indent');
}

function runKbbiTests() {
  console.log('\n=== SUITE 3: LOCAL KBBI VI v6.1.0 SPELLCHECKER ===');
  const lemmaPath = path.resolve(__dirname, '../public/data/kbbi-v6-lema.txt');
  const rawText = fs.readFileSync(lemmaPath, 'utf-8');
  const dict = buildKbbiDictionaryFromText(rawText);

  expect('KBBI', dict.count === 118512, `Expected 118512 lemmas, got ${dict.count}`);

  for (const w of ['penelitian', 'mengonsumsi', 'memengaruhi', 'klorofil', 'standardisasi', 'mikrob', 'diperhitungkan', '2000-an']) {
    expect('KBBI', isValidKbbiWord(w, dict), `Valid KBBI word "${w}"`);
  }

  for (const [bad, good] of [
    ['analisa', 'analisis'],
    ['budidaya', 'budi daya'],
    ['mikroba', 'mikrob'],
    ['resiko', 'risiko'],
  ] as const) {
    const res = lookupWordInKbbi(bad, dict);
    expect('KBBI', res.status === 'nonstandard' && res.standardReplacement === good, `Nonstandard "${bad}" -> "${good}"`);
  }

  const sug = suggestKbbiCorrections('laboratorim', dict, 4);
  expect('KBBI', sug.includes('laboratorium'), `Fuzzy suggestion for "laboratorim" includes "laboratorium"`);

  const sampleText = 'Hasil peneltian di Bogor menunjukkan analisa budidaya klorofil pada laboratorim IPB (https://ipb.ac.id).';
  const checkRes = checkTextWithKbbi(sampleText, dict);
  const found = new Set(checkRes.findings.map((f) => f.normalized));
  expect('KBBI', found.has('peneltian') && found.has('analisa') && found.has('budidaya') && found.has('laboratorim'), 'Paragraph KBBI check catches typos & nonstandard words');
  expect('KBBI', !found.has('bogor') && !found.has('ipb') && !found.has('klorofil'), 'Paragraph KBBI check skips proper nouns, acronyms, and valid words');
}

async function runOptionalGoldenFileTest(
  label: string,
  filePath: string,
  templateId: 'skripsi_saintek' | 'kolokium_sempro',
) {
  if (!fs.existsSync(filePath)) {
    console.log(`  [SKIP] Optional golden file not present: ${label}`);
    return;
  }
  console.log(`\n=== SUITE 4: GOLDEN & IDEMPOTENCY (${label}) ===`);
  const raw = fs.readFileSync(filePath);
  const ab = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength) as ArrayBuffer;
  const opts = { ...DEFAULT_FMT_OPTS, templateId, fileName: label };

  const origCtx = segmentDocumentBlocks(await extractDocxContext(ab, opts));
  const pass1 = await formatDocxToPpta(ab, opts);
  const pass1Buf = await pass1.blob.arrayBuffer();
  const ctx1 = segmentDocumentBlocks(await extractDocxContext(pass1Buf, opts));

  const pass2 = await formatDocxToPpta(pass1Buf, opts);
  const pass2Buf = await pass2.blob.arrayBuffer();
  const ctx2 = segmentDocumentBlocks(await extractDocxContext(pass2Buf, opts));

  console.log(
    `  Scores: orig=${pass1.beforeReport?.overallScore}% (fail=${pass1.beforeReport?.failedCount}) -> pass1=${pass1.afterReport.overallScore}% (fail=${pass1.afterReport.failedCount}) -> pass2=${pass2.afterReport.overallScore}% (fail=${pass2.afterReport.failedCount})`,
  );

  expect(label, pass1.afterReport.overallScore >= (pass1.beforeReport?.overallScore ?? 0), 'Score never drops after formatting');
  expect(label, pass1.afterReport.failedCount <= (pass1.beforeReport?.failedCount ?? 99), 'Fail count never increases after formatting');
  expect(label, ctx1.sections.length === origCtx.sections.length, 'Section count preserved');
  expect(label, ctx1.tables.length === origCtx.tables.length, 'Table count preserved');
  expect(label, ctx1.images.length === origCtx.images.length, 'Image count preserved');
  expect(label, pass1.afterReport.stats.hasCoverLogo === pass1.beforeReport?.stats.hasCoverLogo, 'Cover logo preserved');

  let drifted = 0;
  for (let i = 0; i < Math.min(ctx1.paragraphs.length, ctx2.paragraphs.length); i++) {
    if (ctx1.paragraphs[i].trimmed !== ctx2.paragraphs[i].trimmed) drifted++;
  }
  expect(label, drifted === 0, `Pass 2 idempotent (drifted=${drifted})`);
  expect(label, pass2.afterReport.overallScore === pass1.afterReport.overallScore, 'Pass 2 score idempotent');

  // If Rafinda's file, explicitly verify Word Flowchart textboxes (<w:txbxContent>) were NOT stretched to Justify/12pt
  // and "Identitas Responden" + "Tabel 4" received <w:keepNext/>!
  if (label.includes('Rafinda')) {
    const zOrig = await JSZip.loadAsync(ab);
    const zOut = await JSZip.loadAsync(pass1Buf);
    const dOrig = new DOMParser().parseFromString(await zOrig.file('word/document.xml')!.async('string'), 'application/xml');
    const dOut = new DOMParser().parseFromString(await zOut.file('word/document.xml')!.async('string'), 'application/xml');

    const origBoxes = Array.from(dOrig.getElementsByTagName('w:txbxContent'));
    const outBoxes = Array.from(dOut.getElementsByTagName('w:txbxContent'));
    const origFlow = origBoxes.find((b) => (b.textContent || '').includes('Karakteristik Individu (X1)'));
    const outFlow = outBoxes.find((b) => (b.textContent || '').includes('Karakteristik Individu (X1)'));
    const ser = new XMLSerializer();
    expect(label, Boolean(origFlow && outFlow && ser.serializeToString(origFlow) === ser.serializeToString(outFlow)), 'Word flowchart <w:txbxContent> MUST remain 100% untouched');

    const outPs = Array.from(dOut.getElementsByTagName('w:p'));
    const idResp = outPs.find((p) => (p.textContent || '').trim() === 'Identitas Responden');
    const tbl4Cap = outPs.find((p) => (p.textContent || '').trim() === 'Tabel 4  Definisi operasional karakteristik individu');
    expect(label, Boolean(idResp && idResp.getElementsByTagName('w:keepNext').length > 0), '"Identitas Responden" before table MUST have <w:keepNext/>');
    expect(label, Boolean(tbl4Cap && tbl4Cap.getElementsByTagName('w:keepNext').length > 0), '"Tabel 4" caption MUST have <w:keepNext/>');
  }
}

async function runZoteroMendeleyAndOmmlTests() {
  console.log('\n=== SUITE 5: ZOTERO / MENDELEY LIVE FIELDS & OMML EQUATIONS ===');

  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

  // Build a valid baseline .docx via docx Packer, then inject real Word XML for:
  // 1) Complex Zotero/Mendeley CSL_CITATION field (<w:fldChar begin..separate..end> + <w:instrText>)
  // 2) Simple field (<w:fldSimple w:instr="ADDIN ZOTERO_ITEM ...">)
  // 3) Standalone display equation (<m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>) + equation number (1)
  // 4) Inline equation (<m:oMath>...) inside a normal body paragraph with SI/EYD issues around it
  const baseDoc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 1701, bottom: 1701, left: 2268, right: 1701 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'I PENDAHULUAN', font: 'Times New Roman', size: 28, bold: true })],
          }),
          new Paragraph({
            children: [new TextRun({ text: '__INJECT_ZOTERO_AND_MATH__', font: 'Times New Roman', size: 24 })],
          }),
        ],
      },
    ],
  });

  const baseBuf = await Packer.toBuffer(baseDoc);
  const zip = await JSZip.loadAsync(baseBuf);
  let docXml = await zip.file('word/document.xml')!.async('string');

  // Ensure xmlns:m is declared on <w:document>
  if (!docXml.includes('xmlns:m=')) {
    docXml = docXml.replace('<w:document ', `<w:document xmlns:m="${M_NS}" `);
  }

  const zoteroInstr =
    ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"z123","properties":{"formattedCitation":"(Wijaya et al., 2024)"}} ';
  const mendeleyInstr = 'ADDIN Mendeley.Citation.v1 {"formattedCitation":"(Santoso, 2023)"}';

  const injectedParagraphs = `
    <w:p xmlns:w="${W_NS}" xmlns:m="${M_NS}">
      <w:r><w:t xml:space="preserve">Hasil analisa suhu 20oC sesuai penelitian </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve">${zoteroInstr}</w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr><w:t>(Wijaya et al., 2024)</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:t xml:space="preserve"> dan juga </w:t></w:r>
      <w:fldSimple w:instr='${mendeleyInstr}'><w:r><w:t>(Santoso, 2023)</w:t></w:r></w:fldSimple>
      <w:r><w:t> secara konsisten.</w:t></w:r>
    </w:p>
    <w:p xmlns:w="${W_NS}" xmlns:m="${M_NS}">
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <m:oMathPara>
        <m:oMath>
          <m:r>
            <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>
            <m:t>E=mc^2</m:t>
          </m:r>
        </m:oMath>
      </m:oMathPara>
      <w:r><w:t>(1)</w:t></w:r>
    </w:p>
    <w:p xmlns:w="${W_NS}" xmlns:m="${M_NS}">
      <w:r><w:t xml:space="preserve">Nilai resiko energi </w:t></w:r>
      <m:oMath>
        <m:r>
          <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>
          <m:t>x+y=100N</m:t>
        </m:r>
      </m:oMath>
      <w:r><w:t xml:space="preserve"> diukur pada 100N secara akurat.</w:t></w:r>
    </w:p>
  `;

  docXml = docXml.replace(
    /<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?__INJECT_ZOTERO_AND_MATH__[\s\S]*?<\/w:p>/,
    injectedParagraphs,
  );
  zip.file('word/document.xml', docXml);
  const mutatedAb = (await zip.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer;

  const formatted = await formatDocxToPpta(mutatedAb, DEFAULT_FMT_OPTS);
  const outBuf = await formatted.blob.arrayBuffer();
  const outZip = await JSZip.loadAsync(outBuf);
  const outXml = await outZip.file('word/document.xml')!.async('string');
  const outDoc = new DOMParser().parseFromString(outXml, 'application/xml');

  // 1. Zotero complex field intact: begin/separate/end + instrText untouched, display text untouched, control runs have no injected rPr!
  const instrTexts = Array.from(outDoc.getElementsByTagName('w:instrText')).map((n) => n.textContent || '');
  expect('Zotero/OMML', instrTexts.some((t) => t.includes('ADDIN ZOTERO_ITEM CSL_CITATION')), 'Zotero <w:instrText> preserved 100%');
  const fldChars = Array.from(outDoc.getElementsByTagName('w:fldChar'));
  expect('Zotero/OMML', fldChars.length === 3, `All 3 <w:fldChar> (begin/separate/end) preserved (got ${fldChars.length})`);
  const controlRunsWithRPr = fldChars.filter(
    (fc) => fc.parentNode && Array.from((fc.parentNode as Element).childNodes).some((c) => c.nodeType === 1 && (c as Element).localName === 'rPr'),
  );
  expect('Zotero/OMML', controlRunsWithRPr.length === 0, 'Field control runs (<w:fldChar>) have no injected <w:rPr>');

  // Surrounding prose fixed, while Zotero & Mendeley live field display texts stay untouched (live links preserved!)
  expect('Zotero/OMML', outXml.includes('(Wijaya et al., 2024)'), 'Zotero live field display text untouched');
  expect('Zotero/OMML', outXml.includes('ADDIN Mendeley.Citation.v1') && outXml.includes('(Santoso, 2023)'), 'Mendeley <w:fldSimple> preserved intact');
  expect('Zotero/OMML', outXml.includes('Hasil analisis suhu 20 °C'), 'Prose outside Zotero/Mendeley fields still fixed (EYD + SI)');

  // 2. Display OMML equation stays centered (NOT justified or first-line indented!) and math text untouched
  const outPs = Array.from(outDoc.getElementsByTagName('w:p'));
  const eqPara = outPs.find((p) => p.getElementsByTagName('m:oMathPara').length > 0);
  expect('Zotero/OMML', Boolean(eqPara), 'Display <m:oMathPara> preserved');
  if (eqPara) {
    const jcEl = eqPara.getElementsByTagName('w:jc')[0];
    const indEl = eqPara.getElementsByTagName('w:ind')[0];
    expect('Zotero/OMML', jcEl?.getAttribute('w:val') === 'center', `Display equation stays center-aligned (got ${jcEl?.getAttribute('w:val')})`);
    expect('Zotero/OMML', !indEl?.getAttribute('w:firstLine'), 'Display equation NOT given first-line body indent');
    expect('Zotero/OMML', (eqPara.textContent || '').includes('E=mc^2'), 'Display equation formula untouched');
  }

  // 3. Inline OMML math stays Cambria Math & untouched while surrounding prose gets fixed
  const inlineEqPara = outPs.find(
    (p) => p.getElementsByTagName('m:oMath').length > 0 && p.getElementsByTagName('m:oMathPara').length === 0,
  );
  expect('Zotero/OMML', Boolean(inlineEqPara), 'Inline <m:oMath> preserved');
  if (inlineEqPara) {
    const mathEl = inlineEqPara.getElementsByTagName('m:oMath')[0];
    const mathXml = new XMLSerializer().serializeToString(mathEl);
    expect('Zotero/OMML', mathXml.includes('Cambria Math') && mathXml.includes('x+y=100N'), 'Inline <m:oMath> font & formula 100% untouched');
    expect('Zotero/OMML', (inlineEqPara.textContent || '').includes('risiko energi') && (inlineEqPara.textContent || '').includes('100 N'), 'Prose around inline <m:oMath> still fixed');
  }
}

async function runAll16TemplatesRoundTripTests() {
  console.log('\n=== SUITE 6: ALL 16 OFFICIAL TEMPLATES ROUND-TRIP & TA_KELOMPOK ===');

  // Provide local /ipb-logo.png to fetch() so generator embeds real 2.5 cm IPB Statuta logo in Node
  const logoPath = path.resolve(__dirname, '../public/ipb-logo.png');
  const logoBuf = fs.existsSync(logoPath) ? fs.readFileSync(logoPath) : null;
  const origFetch = globalThis.fetch;
  if (logoBuf) {
    globalThis.fetch = (async (input: RequestInfo | URL) => {
      if (String(input).includes('ipb-logo.png')) {
        return new Response(new Uint8Array(logoBuf), { status: 200 });
      }
      return origFetch(input);
    }) as typeof fetch;
  }

  try {
    const templateIds = Object.keys(PPTA_TEMPLATES) as DocumentTemplateId[];
    expect('RoundTrip16', templateIds.length === 16, `Expected 16 templates, found ${templateIds.length}`);

    const base = getDefaultTemplateData();
    for (const templateId of templateIds) {
      const data = {
        ...base,
        templateId,
        chapters: getDefaultChaptersForTemplate(templateId, 'id'),
      };
      const blob = await generatePptaTemplateDocx(data);
      const ab = await blob.arrayBuffer();
      const report = await checkDocxCompliance(ab, {
        fileName: `${templateId}.docx`,
        templateId,
        language: 'id',
        spacingMode: data.spacingMode,
        marginMode: data.marginMode,
      });

      const failedIds = report.checks.filter((c) => c.status === 'fail').map((c) => c.id);
      expect(
        'RoundTrip16',
        report.overallScore >= 85 && failedIds.length === 0,
        `${templateId}: score=${report.overallScore}% failed=[${failedIds.join(', ')}]`,
      );

      if (templateId === 'ta_kelompok') {
        const z = await JSZip.loadAsync(ab);
        const xml = await z.file('word/document.xml')!.async('string');
        expect('TAKelompok', xml.includes('Dengan ini kami menyatakan'), 'ta_kelompok declaration uses "kami"');
        expect('TAKelompok', xml.includes('1. Maulana Syarif Hidayatullah') && xml.includes('2. Aulia Putri Maharani'), 'ta_kelompok approval lists all group members');
        expect('TAKelompok', xml.includes('Penulis 1: Maulana Syarif Hidayatullah') && xml.includes('Penulis 2: Aulia Putri Maharani'), 'ta_kelompok biography lists all group members');
        expect('TAKelompok', xml.includes('MAULANA SYARIF HIDAYATULLAH, AULIA PUTRI MAHARANI.'), 'ta_kelompok abstract/highlights lists all group authors');
      }
    }
  } finally {
    globalThis.fetch = origFetch;
  }
}

function runBab7BibliographyTests() {
  console.log('\n=== SUITE 7: BAB VII §7.2.1 & §7.2.5 CSE 9TH BIBLIOGRAPHY ===');

  // >5 authors -> first 5 + ", et al." (Bab VII §7.2.1.1)
  const sixAuthors = formatBibliographyCSE({
    id: 'r1',
    type: 'journal',
    authors: 'Pezzino V, Berbary C, McKinney C, Sangiorgio C, Moriuchi E, Santoso B',
    year: '2026',
    title: 'Working alliance and subjective engagement',
    source: 'Behav Sci',
    volume: '16',
    issue: '5',
    pages: '1-21',
    doiOrUrl: '10.3390/bs16050719',
  });
  expect(
    'Bab7',
    sixAuthors.plain.includes('Moriuchi E, et al. 2026.') && !sixAuthors.plain.includes('Santoso B'),
    '>5 authors truncates to first 5 + et al. (§7.2.1.1)',
  );

  // Patent (§7.2.5a)
  const patent = formatBibliographyCSE({
    id: 'r2',
    type: 'patent',
    authors: 'Ramadhan W, Santoso J',
    year: '2025',
    accessedDate: 'Mar 10',
    title: 'Proses pembuatan surimi kering beku',
    source: 'Institut Pertanian Bogor',
    doiOrUrl: 'Paten Indonesia ID S000010062',
  });
  expect(
    'Bab7',
    patent.plain === 'Ramadhan W, Santoso J, penemu; Institut Pertanian Bogor. 2025 Mar 10. Proses pembuatan surimi kering beku. Paten Indonesia ID S000010062.',
    `Patent format matches §7.2.5a (got: ${patent.plain})`,
  );

  // Newspaper without author -> title leads, never "Anonim" (§7.2.5c)
  const newsNoAuthor = formatBibliographyCSE({
    id: 'r3',
    type: 'newspaper',
    authors: '',
    year: '2025',
    volume: 'Jan 5',
    title: 'Melepas Aceh dari ketergantungan',
    source: 'Kompas',
    issue: 'Fokus',
    pages: '33 (kol. 1-7)',
  });
  expect(
    'Bab7',
    newsNoAuthor.plain.startsWith('Melepas Aceh dari ketergantungan. 2025 Jan 5.') && !/anonim/i.test(newsNoAuthor.plain),
    `Newspaper without author leads with title (§7.2.5c)`,
  );

  // Legal document (§7.2.5f)
  const legal = formatBibliographyCSE({
    id: 'r4',
    type: 'legal',
    authors: '',
    year: '2025',
    title: 'Permen Pendidikan Tinggi, Sains, dan Teknologi Republik Indonesia Nomor 39 Tahun 2025 Tentang Penjaminan Mutu Pendidikan Tinggi',
    source: '',
  });
  expect(
    'Bab7',
    legal.plain.endsWith('Tentang Penjaminan Mutu Pendidikan Tinggi. 2025.'),
    `Legal document format matches §7.2.5f (got: ${legal.plain})`,
  );

  // Regression: empty optional fields must never produce trailing double dots ("..")
  const journalBare = formatBibliographyCSE({
    id: 'r5',
    type: 'journal',
    authors: 'Wijaya A',
    year: '2024',
    title: 'Pengujian End-to-End Aplikasi',
    source: 'Jurnal IPB',
  });
  expect(
    'Bab7',
    !journalBare.plain.includes('..') && journalBare.plain.endsWith('Jurnal IPB.'),
    `Journal without volume/pages has no double dots (got: ${journalBare.plain})`,
  );

  const patentBare = formatBibliographyCSE({
    id: 'r6',
    type: 'patent',
    authors: 'Santoso B',
    year: '2025',
    title: 'Metode Ekstraksi',
    source: '',
  });
  expect(
    'Bab7',
    !patentBare.plain.includes('..') && patentBare.plain.endsWith('Metode Ekstraksi.'),
    `Patent without patent number has no double dots (got: ${patentBare.plain})`,
  );
}

async function runReleaseConsistencyTests() {
  console.log('\n=== SUITE 8: RELEASE CONSISTENCY (PLAIN-TEXT DIFF & DEFAULT SAMPLE) ===');

  const pt = await formatPlainTextToPpta(
    '# BAB I PENDAHULUAN\n\n## 1.1. Latar Belakang\nPada bab ke 4 suhu 20oC dengan gaya 100N.',
    {
      ...DEFAULT_FMT_OPTS,
      fileName: 'uji-teks',
    },
  );
  const improvedRows = pt.diff.checkDiffs.filter(
    (c) => c.beforeStatus === 'fail' && c.afterStatus !== 'fail',
  ).length;
  expect(
    'Consistency',
    pt.diff.improvedChecksCount === improvedRows && pt.diff.improvedChecksCount > 0,
    `Plain-text improvedChecksCount matches improved rows (${pt.diff.improvedChecksCount} === ${improvedRows})`,
  );

  const base = getDefaultTemplateData();
  const stdBlob = await generatePptaTemplateDocx({
    ...base,
    chapters: getDefaultChaptersForTemplate('skripsi_saintek', 'id', base.includeTinjauanPustaka),
  });
  const stdBuf = await stdBlob.arrayBuffer();
  const stdReport = await checkDocxCompliance(stdBuf, {
    fileName: 'contoh-standar-skripsi_saintek.docx',
    templateId: 'skripsi_saintek',
    language: 'id',
    spacingMode: 'final_1.0',
    marginMode: 'mirror_4333',
  });
  // In Node (without browser fetch('/ipb-logo.png')), cover-logo-and-layout is skipped; every other check must have 0 fails.
  const nonLogoFails = stdReport.checks.filter(
    (c) => c.status === 'fail' && c.id !== 'cover-logo-and-layout',
  );
  const eydCheck = stdReport.checks.find((c) => c.id === 'eyd-academic-style');
  expect(
    'Consistency',
    nonLogoFails.length === 0 && stdReport.overallScore >= 85,
    `Draf Standar has 0 non-logo fails and score >= 85% (got ${stdReport.overallScore}%, nonLogoFails=${nonLogoFails.length})`,
  );
  expect(
    'Consistency',
    Boolean(eydCheck && (!eydCheck.findings?.length || eydCheck.actual.includes(`${eydCheck.findings.length} titik`) || eydCheck.actual.includes('catatan'))),
    `eyd-academic-style actual count aligns with findings (${eydCheck?.actual})`,
  );
  const stdHighlights = base.highlightsId.join(' ');
  expect(
    'Consistency',
    stdHighlights.includes('16 jenis templat') && stdHighlights.includes('18 parameter'),
    'Default highlights state 16 templates and 18 parameters accurately',
  );
}

async function main() {
  await runAdversarialEdgeCaseTests();
  await runCheckerSymmetryTests();
  runKbbiTests();
  await runZoteroMendeleyAndOmmlTests();
  await runAll16TemplatesRoundTripTests();
  runBab7BibliographyTests();
  await runReleaseConsistencyTests();

  const workspaceRoot = path.resolve(__dirname, '../..');
  await runOptionalGoldenFileTest(
    'Skripsi_Realistis_IPB_2026.docx',
    path.join(workspaceRoot, 'contoh-hasil-templat/Skripsi_Realistis_IPB_2026.docx'),
    'skripsi_saintek',
  );
  await runOptionalGoldenFileTest(
    'Rafinda_Proposal_Terbaru.docx',
    path.join(
      workspaceRoot,
      'REFERENSI UTAMA PPTA DARI IPB/REFERENSI SKRIPSI CONTOH/[Terbaru] Proposal Penelitian_Rafinda Mutiara Putri_I3401231124.docx',
    ),
    'kolokium_sempro',
  );

  console.log(`\n=== SUMMARY: ${passCount} passed, ${failures.length} failed ===`);
  if (failures.length > 0) {
    process.exit(1);
  }
  console.log('ALL_ENGINE_TESTS_PASSED=true');
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
