import type { CheckStatus, ComplianceReport } from '../pptaChecker';
import { PPTA_SPECS } from '../pptaRules';
import {
  getDirectChildByLocalName,
  getElementsByWName,
  getOrCreateWChild,
  getParagraphText,
  getWAttr,
  parseXml,
  removeWAttr,
  serializeXml,
  setWAttr,
} from '../xmlUtils';
import type {
  CheckStatusDiff,
  FormatChangeSummary,
  FormatDiffReport,
  LayoutPropertyDiff,
  ParagraphTextDiff,
} from './types';

const STATUS_RANK: Record<CheckStatus, number> = {
  fail: 0,
  warning: 1,
  pass: 2,
};

export function roleToDisplayLabel(role: string, inTable: boolean): string {
  if (inTable) return 'Sel Tabel';
  switch (role) {
    case 'chapter_heading':
      return 'Judul Bab';
    case 'front_back_heading':
      return 'Judul Bagian';
    case 'subheading':
      return 'Subbab';
    case 'caption_table':
      return 'Caption Tabel';
    case 'caption_figure':
      return 'Caption Gambar';
    case 'bibliography':
      return 'Daftar Pustaka';
    case 'cover_meta':
      return 'Sampul / Awal';
    default:
      return 'Paragraf Isi';
  }
}

export function buildLayoutAndCheckDiffs(
  beforeReport: ComplianceReport | undefined,
  afterReport: ComplianceReport,
  changes: FormatChangeSummary,
  spacingMultiplier: number,
  textDiffs: ParagraphTextDiff[],
): FormatDiffReport {
  const layoutDiffs: LayoutPropertyDiff[] = [];

  if (beforeReport) {
    const bStats = beforeReport.stats;
    const aStats = afterReport.stats;

    layoutDiffs.push({
      id: 'paper',
      label: 'Ukuran Kertas',
      before: bStats.detectedPaper,
      after: aStats.detectedPaper,
      changed: bStats.detectedPaper !== aStats.detectedPaper,
    });

    const bMargin = `${bStats.detectedMargins} • ${bStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`;
    const aMargin = `${aStats.detectedMargins} • ${aStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`;
    layoutDiffs.push({
      id: 'margins',
      label: 'Margin & Mode Bolak-Balik',
      before: bMargin,
      after: aMargin,
      changed: bMargin !== aMargin,
    });

    const bFonts = bStats.detectedFonts.join(', ') || '-';
    const aFonts = aStats.detectedFonts.join(', ') || '-';
    layoutDiffs.push({
      id: 'fonts',
      label: 'Jenis Huruf (Font)',
      before: bFonts,
      after: aFonts,
      changed: bFonts !== aFonts || changes.fontsStandardized > 0,
    });

    layoutDiffs.push({
      id: 'font-size',
      label: 'Ukuran Huruf Badan Teks',
      before: bStats.detectedBodySizePt,
      after: aStats.detectedBodySizePt,
      changed: bStats.detectedBodySizePt !== aStats.detectedBodySizePt,
    });

    layoutDiffs.push({
      id: 'spacing',
      label: 'Jarak Baris (Spasi)',
      before: bStats.detectedSpacing,
      after: aStats.detectedSpacing,
      changed: bStats.detectedSpacing !== aStats.detectedSpacing,
    });

    const bIndent = beforeReport.checks.find((c) => c.id === 'paragraph-indent-justify')?.actual || '-';
    const aIndent = afterReport.checks.find((c) => c.id === 'paragraph-indent-justify')?.actual || '-';
    layoutDiffs.push({
      id: 'indent-justify',
      label: 'Perataan & Indentasi 1 cm',
      before: bIndent,
      after: aIndent,
      changed: bIndent !== aIndent,
    });

    if (changes.stylesUpdated) {
      layoutDiffs.push({
        id: 'styles-xml',
        label: 'Gaya Dasar Dokumen Word',
        before: 'Definisi bawaan dokumen asal',
        after: `Normal 12 pt Times New Roman, Heading1 14 pt, Spasi ${spacingMultiplier}`,
        changed: true,
      });
    }
  } else {
    const aStats = afterReport.stats;
    layoutDiffs.push(
      {
        id: 'paper',
        label: 'Ukuran Kertas',
        before: 'Teks mentah (tanpa tata letak)',
        after: aStats.detectedPaper,
        changed: true,
      },
      {
        id: 'margins',
        label: 'Margin & Mode Bolak-Balik',
        before: 'Belum diatur',
        after: `${aStats.detectedMargins} • ${aStats.mirrorMarginsEnabled ? 'Mirror ON' : 'Mirror OFF'}`,
        changed: true,
      },
      {
        id: 'typography',
        label: 'Tipografi & Spasi',
        before: 'Plain Text / Markdown',
        after: `Times New Roman ${aStats.detectedBodySizePt} • ${aStats.detectedSpacing} • Justify + Indent 1 cm`,
        changed: true,
      },
    );
  }

  const checkDiffs: CheckStatusDiff[] = [];
  let improvedChecksCount = 0;
  let remainingManualCount = 0;

  if (beforeReport) {
    const beforeMap = new Map(beforeReport.checks.map((c) => [c.id, c]));
    for (const afterCheck of afterReport.checks) {
      const beforeCheck = beforeMap.get(afterCheck.id);
      const bStatus: CheckStatus = beforeCheck ? beforeCheck.status : 'fail';
      const aStatus: CheckStatus = afterCheck.status;
      if (STATUS_RANK[aStatus] > STATUS_RANK[bStatus]) {
        improvedChecksCount++;
      }
      if (aStatus !== 'pass') {
        remainingManualCount++;
      }
      checkDiffs.push({
        id: afterCheck.id,
        category: afterCheck.category,
        title: afterCheck.title,
        beforeStatus: bStatus,
        afterStatus: aStatus,
        beforeActual: beforeCheck?.actual || '-',
        afterActual: afterCheck.actual,
        autoFixable: afterCheck.autoFixable,
        recommendation: afterCheck.recommendation,
      });
    }
  } else {
    for (const afterCheck of afterReport.checks) {
      const aStatus: CheckStatus = afterCheck.status;
      if (STATUS_RANK[aStatus] > STATUS_RANK.fail) {
        improvedChecksCount++;
      }
      if (aStatus !== 'pass') remainingManualCount++;
      checkDiffs.push({
        id: afterCheck.id,
        category: afterCheck.category,
        title: afterCheck.title,
        beforeStatus: 'fail',
        afterStatus: aStatus,
        beforeActual: 'Teks mentah',
        afterActual: afterCheck.actual,
        autoFixable: afterCheck.autoFixable,
        recommendation: afterCheck.recommendation,
      });
    }
  }

  return {
    textDiffs,
    layoutDiffs,
    checkDiffs,
    improvedChecksCount,
    remainingManualCount,
  };
}

/**
 * Converts main-body data tables to official PPTA 2026 Open Three-Line Tables (Suplemen 5):
 * removes vertical borders, keeps horizontal top / header-bottom / table-bottom lines,
 * sets repeat header row (<w:tblHeader/>) & <w:cantSplit/>, and applies 3 pt top/bottom cell padding.
 * Preserves untouched:
 * - Signature / approval layout tables (borderless or containing Pembimbing/NIP/______)
 * - Borderless forms (top/bottom = none/nil or no visible borders at all)
 * - 1-column / 1-row placeholder or callout boxes
 * - All tables inside LAMPIRAN / APPENDICES (questionnaires, FGD forms, Gantt schedules)
 */
export function formatOpenTablesSupplement5(doc: globalThis.Document): number {
  let formattedCount = 0;
  const body = getElementsByWName(doc, 'body')[0];
  if (!body) return 0;

  // Walk body direct children so we stop converting tables once LAMPIRAN / APPENDICES begins
  let inAppendixSection = false;
  const isBorderHidden = (val: string | null): boolean =>
    !val || val === 'none' || val === 'nil';

  for (let c = 0; c < body.childNodes.length; c++) {
    const child = body.childNodes[c];
    if (child.nodeType !== 1) continue;
    const el = child as Element;

    if (el.localName === 'p') {
      const txt = getParagraphText(el).trim();
      if (/^(?:LAMPIRAN|APPENDICES)$/i.test(txt)) {
        inAppendixSection = true;
      }
      continue;
    }

    if (el.localName !== 'tbl') continue;
    if (inAppendixSection) continue; // Never alter questionnaire / FGD / Gantt tables in Lampiran!

    const tbl = el;
    const rows = getElementsByWName(tbl, 'tr').filter((tr) => tr.parentNode === tbl);
    if (rows.length < 2) continue;

    // Skip single-column callout / placeholder boxes
    const firstRowCells = getElementsByWName(rows[0], 'tc').filter(
      (tc) => tc.parentNode === rows[0],
    );
    if (firstRowCells.length < 2) continue;

    // Skip signature / approval layout tables (borderless or containing Pembimbing/NIP/______)
    const tblText = getElementsByWName(tbl, 't')
      .map((t) => t.textContent || '')
      .join(' ');
    if (
      /pembimbing\s*[12:]|ketua\s+program\s+studi|ketua\s+departemen|wakil\s+dekan|dekan\s+fakultas|disetujui\s+oleh|diketahui\s+oleh|approved\s+by|_____|sisipkan\s+gambar/i.test(
        tblText,
      )
    ) {
      continue;
    }

    const tblPr = getOrCreateWChild(doc, tbl, 'tblPr', true);
    const existingBorders = getDirectChildByLocalName(tblPr, 'tblBorders');
    // Check whether the table or any of its cells actually have visible borders; skip borderless layout tables
    let hasAnyVisibleBorder = false;
    if (existingBorders) {
      for (const side of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV']) {
        const v = getWAttr(getDirectChildByLocalName(existingBorders, side), 'val');
        if (!isBorderHidden(v)) {
          hasAnyVisibleBorder = true;
          break;
        }
      }
    }
    if (!hasAnyVisibleBorder) {
      const anyTcBorder = getElementsByWName(tbl, 'tcBorders').some((tb) =>
        ['top', 'bottom', 'left', 'right'].some(
          (side) => !isBorderHidden(getWAttr(getDirectChildByLocalName(tb, side), 'val')),
        ),
      );
      if (!anyTcBorder) continue; // Intentionally borderless layout/form table
    }

    // Apply Suplemen 5 open three-line table borders
    const tblBorders = getOrCreateWChild(doc, tblPr, 'tblBorders');
    const setBorder = (parent: Element, side: string, val: string, sz: string, color: string) => {
      const bEl = getOrCreateWChild(doc, parent, side);
      setWAttr(bEl, 'val', val);
      setWAttr(bEl, 'sz', sz);
      setWAttr(bEl, 'space', '0');
      setWAttr(bEl, 'color', color);
    };
    setBorder(tblBorders, 'top', 'single', '4', '000000');
    setBorder(tblBorders, 'bottom', 'single', '4', '000000');
    setBorder(tblBorders, 'left', 'none', '0', 'auto');
    setBorder(tblBorders, 'right', 'none', '0', 'auto');
    setBorder(tblBorders, 'insideV', 'none', '0', 'auto');
    setBorder(tblBorders, 'insideH', 'none', '0', 'auto');

    // Suplemen 5 padding: 3 pt (60 twips) top & bottom
    const tblCellMar = getOrCreateWChild(doc, tblPr, 'tblCellMar');
    for (const [side, w] of [
      ['top', '60'],
      ['bottom', '60'],
      ['left', '90'],
      ['right', '90'],
    ]) {
      const mEl = getOrCreateWChild(doc, tblCellMar, side);
      setWAttr(mEl, 'w', w);
      setWAttr(mEl, 'type', 'dxa');
    }

    // Header row repeat + bottom rule; strip vertical cell-level borders on all rows
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tr = rows[rIdx];
      const trPr = getOrCreateWChild(doc, tr, 'trPr', true);
      getOrCreateWChild(doc, trPr, 'cantSplit');
      if (rIdx === 0) {
        getOrCreateWChild(doc, trPr, 'tblHeader');
      }

      const cells = getElementsByWName(tr, 'tc').filter((tc) => tc.parentNode === tr);
      for (const tc of cells) {
        const tcPr = getOrCreateWChild(doc, tc, 'tcPr', true);
        const tcBorders = getOrCreateWChild(doc, tcPr, 'tcBorders');
        setBorder(tcBorders, 'left', 'none', '0', 'auto');
        setBorder(tcBorders, 'right', 'none', '0', 'auto');
        if (rIdx === 0) {
          setBorder(tcBorders, 'top', 'single', '4', '000000');
          setBorder(tcBorders, 'bottom', 'single', '4', '000000');
        } else if (rIdx === rows.length - 1) {
          setBorder(tcBorders, 'top', 'none', '0', 'auto');
          setBorder(tcBorders, 'bottom', 'single', '4', '000000');
        } else {
          setBorder(tcBorders, 'top', 'none', '0', 'auto');
          setBorder(tcBorders, 'bottom', 'none', '0', 'auto');
        }
      }
    }

    formattedCount++;
  }

  return formattedCount;
}

export function readStyleFontAndSizeDefaults(stylesXml: string | null): {
  defaultFont: string;
  defaultSizePt: number;
  styleFontMap: Map<string, string>;
  styleSizeMap: Map<string, number>;
} {
  let defaultFont = 'Calibri (default Word)';
  let defaultSizePt = 11;
  const styleFontMap = new Map<string, string>();
  const styleSizeMap = new Map<string, number>();
  if (!stylesXml) return { defaultFont, defaultSizePt, styleFontMap, styleSizeMap };
  try {
    const sDoc = parseXml(stylesXml);
    const docDefaults = getElementsByWName(sDoc, 'docDefaults')[0];
    if (docDefaults) {
      const rPrDefault = getDirectChildByLocalName(docDefaults, 'rPrDefault');
      const rPr = rPrDefault ? getDirectChildByLocalName(rPrDefault, 'rPr') : null;
      if (rPr) {
        const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
        const f = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || getWAttr(rFonts, 'cs');
        if (f) defaultFont = f;
        const sz = getDirectChildByLocalName(rPr, 'sz');
        const szVal = getWAttr(sz, 'val');
        if (szVal && Number(szVal) > 0) defaultSizePt = Number(szVal) / 2;
      }
    }
    for (const st of getElementsByWName(sDoc, 'style')) {
      const id = (getWAttr(st, 'styleId') || '').toLowerCase();
      const rPr = getDirectChildByLocalName(st, 'rPr');
      if (!id || !rPr) continue;
      const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
      const f = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || getWAttr(rFonts, 'cs');
      if (f) styleFontMap.set(id, f);
      const sz = getDirectChildByLocalName(rPr, 'sz');
      const szVal = getWAttr(sz, 'val');
      if (szVal && Number(szVal) > 0) styleSizeMap.set(id, Number(szVal) / 2);
      if (id === 'normal') {
        if (f) defaultFont = f;
        if (szVal && Number(szVal) > 0) defaultSizePt = Number(szVal) / 2;
      }
    }
  } catch {
    // fallback to defaults
  }
  return { defaultFont, defaultSizePt, styleFontMap, styleSizeMap };
}

export function updateStylesXml(stylesXml: string, spacingLineVal: number): string {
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
