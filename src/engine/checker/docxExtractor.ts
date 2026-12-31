import JSZip from 'jszip';
import { halfPointsToPt, twipsToCm } from '../pptaRules';
import {
  getDirectChildByLocalName,
  getElementsByWName,
  getParagraphNumberingLevel,
  getParagraphStyleId,
  getParagraphText,
  getWAttr,
  isListParagraph,
  parseXml,
} from '../xmlUtils';
import type {
  BorderInfo,
  CheckerOptions,
  ParsedDocxContext,
  ParsedHeaderFooter,
  ParsedImage,
  ParsedParagraph,
  ParsedRun,
  ParsedSection,
  ParsedTable,
  ResolvedStyle,
} from './types';

const EMU_PER_CM = 360000;
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Reads pixel dimensions (width x height) directly from PNG or JPEG binary header bytes.
 */
export function inspectImagePixelSize(
  bytes: Uint8Array,
): { width: number; height: number; format: 'PNG' | 'JPEG' } | null {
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

function normalizeColorHex(val: string | null): string | null {
  if (!val) return null;
  const clean = val.trim().replace(/^#/, '');
  if (clean.toLowerCase() === 'auto') return 'auto';
  if (/^[0-9a-f]{6}$/i.test(clean)) return clean.toUpperCase();
  return clean.toUpperCase();
}

function parseBoolToggle(el: Element | null): boolean | null {
  if (!el) return null;
  const val = getWAttr(el, 'val');
  if (val === '0' || val === 'false') return false;
  return true;
}

interface RawStyleDef extends ResolvedStyle {
  styleId: string;
  basedOn: string | null;
}

function extractStyleSystem(stylesDoc: Document | null): {
  docDefaults: ResolvedStyle;
  resolveStyle: (styleId: string) => ResolvedStyle;
} {
  const empty: ResolvedStyle = {
    font: null,
    sizePt: null,
    bold: null,
    italic: null,
    colorHex: null,
    lineVal: null,
    jc: null,
    firstLineTwips: null,
    hangingTwips: null,
    spaceBeforeTwips: null,
    spaceAfterTwips: null,
  };

  if (!stylesDoc) {
    return { docDefaults: empty, resolveStyle: () => empty };
  }

  const readPropsFromNode = (node: Element | null): ResolvedStyle => {
    const out: ResolvedStyle = { ...empty };
    if (!node) return out;
    const rPr = getDirectChildByLocalName(node, 'rPr') || (node.localName === 'rPr' ? node : null);
    if (rPr) {
      const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
      out.font =
        getWAttr(rFonts, 'ascii') ||
        getWAttr(rFonts, 'hAnsi') ||
        getWAttr(rFonts, 'cs') ||
        null;
      const sz = getDirectChildByLocalName(rPr, 'sz');
      const szVal = getWAttr(sz, 'val');
      if (szVal) out.sizePt = halfPointsToPt(Number(szVal));
      out.bold = parseBoolToggle(getDirectChildByLocalName(rPr, 'b'));
      out.italic = parseBoolToggle(getDirectChildByLocalName(rPr, 'i'));
      const color = getDirectChildByLocalName(rPr, 'color');
      out.colorHex = normalizeColorHex(getWAttr(color, 'val'));
    }
    const pPr = getDirectChildByLocalName(node, 'pPr') || (node.localName === 'pPr' ? node : null);
    if (pPr) {
      const spacing = getDirectChildByLocalName(pPr, 'spacing');
      const lineStr = getWAttr(spacing, 'line');
      if (lineStr) out.lineVal = Number(lineStr);
      const beforeStr = getWAttr(spacing, 'before');
      if (beforeStr) out.spaceBeforeTwips = Number(beforeStr);
      const afterStr = getWAttr(spacing, 'after');
      if (afterStr) out.spaceAfterTwips = Number(afterStr);
      const jc = getDirectChildByLocalName(pPr, 'jc');
      out.jc = getWAttr(jc, 'val');
      const ind = getDirectChildByLocalName(pPr, 'ind');
      const fl = getWAttr(ind, 'firstLine');
      if (fl) out.firstLineTwips = Number(fl);
      const hg = getWAttr(ind, 'hanging');
      if (hg) out.hangingTwips = Number(hg);
    }
    return out;
  };

  const docDefaults: ResolvedStyle = { ...empty };
  const docDefEl = getElementsByWName(stylesDoc, 'docDefaults')[0];
  if (docDefEl) {
    const rPrDefault = getDirectChildByLocalName(docDefEl, 'rPrDefault');
    const pPrDefault = getDirectChildByLocalName(docDefEl, 'pPrDefault');
    const rDef = readPropsFromNode(rPrDefault);
    const pDef = readPropsFromNode(pPrDefault);
    Object.assign(docDefaults, {
      font: rDef.font,
      sizePt: rDef.sizePt,
      bold: rDef.bold,
      italic: rDef.italic,
      colorHex: rDef.colorHex,
      lineVal: pDef.lineVal,
      jc: pDef.jc,
      firstLineTwips: pDef.firstLineTwips,
      hangingTwips: pDef.hangingTwips,
      spaceBeforeTwips: pDef.spaceBeforeTwips,
      spaceAfterTwips: pDef.spaceAfterTwips,
    });
  }

  const rawMap = new Map<string, RawStyleDef>();
  let normalId = 'normal';
  const styleEls = getElementsByWName(stylesDoc, 'style');
  for (const s of styleEls) {
    const sid = (getWAttr(s, 'styleId') || '').toLowerCase();
    if (!sid) continue;
    const isDefaultPara =
      getWAttr(s, 'type') === 'paragraph' && getWAttr(s, 'default') === '1';
    if (isDefaultPara) normalId = sid;
    const basedOnEl = getDirectChildByLocalName(s, 'basedOn');
    const basedOn = (getWAttr(basedOnEl, 'val') || '').toLowerCase() || null;
    const props = readPropsFromNode(s);
    rawMap.set(sid, { styleId: sid, basedOn, ...props });
  }

  // Merge Normal into docDefaults baseline
  const normalDef = rawMap.get(normalId) || rawMap.get('normal');
  const baseline: ResolvedStyle = {
    font: normalDef?.font ?? docDefaults.font,
    sizePt: normalDef?.sizePt ?? docDefaults.sizePt,
    bold: normalDef?.bold ?? docDefaults.bold,
    italic: normalDef?.italic ?? docDefaults.italic,
    colorHex: normalDef?.colorHex ?? docDefaults.colorHex,
    lineVal: normalDef?.lineVal ?? docDefaults.lineVal,
    jc: normalDef?.jc ?? docDefaults.jc,
    firstLineTwips: normalDef?.firstLineTwips ?? docDefaults.firstLineTwips,
    hangingTwips: normalDef?.hangingTwips ?? docDefaults.hangingTwips,
    spaceBeforeTwips: normalDef?.spaceBeforeTwips ?? docDefaults.spaceBeforeTwips,
    spaceAfterTwips: normalDef?.spaceAfterTwips ?? docDefaults.spaceAfterTwips,
  };

  const cache = new Map<string, ResolvedStyle>();
  const resolveStyle = (styleId: string): ResolvedStyle => {
    const key = styleId.toLowerCase();
    if (!key) return baseline;
    const cached = cache.get(key);
    if (cached) return cached;

    // Walk basedOn chain up to depth 10 (avoid cycles)
    const chain: RawStyleDef[] = [];
    const visited = new Set<string>();
    let currKey: string | null = key;
    while (currKey && !visited.has(currKey) && chain.length < 10) {
      visited.add(currKey);
      const def = rawMap.get(currKey);
      if (!def) break;
      chain.push(def);
      currKey = def.basedOn;
    }

    const merged: ResolvedStyle = { ...baseline };
    for (let i = chain.length - 1; i >= 0; i--) {
      const d = chain[i];
      if (d.font !== null) merged.font = d.font;
      if (d.sizePt !== null) merged.sizePt = d.sizePt;
      if (d.bold !== null) merged.bold = d.bold;
      if (d.italic !== null) merged.italic = d.italic;
      if (d.colorHex !== null) merged.colorHex = d.colorHex;
      if (d.lineVal !== null) merged.lineVal = d.lineVal;
      if (d.jc !== null) merged.jc = d.jc;
      if (d.firstLineTwips !== null) merged.firstLineTwips = d.firstLineTwips;
      if (d.hangingTwips !== null) merged.hangingTwips = d.hangingTwips;
      if (d.spaceBeforeTwips !== null) merged.spaceBeforeTwips = d.spaceBeforeTwips;
      if (d.spaceAfterTwips !== null) merged.spaceAfterTwips = d.spaceAfterTwips;
    }

    cache.set(key, merged);
    return merged;
  };

  return { docDefaults: baseline, resolveStyle };
}

function parseBorderElement(el: Element | null): BorderInfo {
  if (!el) {
    return { style: 'none', size: 0, color: 'auto', visible: false };
  }
  const style = (getWAttr(el, 'val') || 'none').toLowerCase();
  const size = Number(getWAttr(el, 'sz') || 0);
  const color = (getWAttr(el, 'color') || 'auto').toUpperCase();
  const visible =
    style !== 'none' &&
    style !== 'nil' &&
    color !== 'FFFFFF' &&
    (size > 0 || style === 'single' || style === 'double' || style === 'thick');
  return { style, size, color, visible };
}

function parseRelationshipMap(relsXml: string): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  try {
    const doc = parseXml(relsXml);
    const rels = Array.from(doc.getElementsByTagName('Relationship'));
    for (const r of rels) {
      const id = r.getAttribute('Id');
      const target = r.getAttribute('Target');
      if (id && target) map.set(id, target);
    }
  } catch {
    // ignore malformed rels
  }
  return map;
}

function resolveWordTargetPath(target: string): string {
  const cleaned = target.replace(/^\/+/, '');
  if (cleaned.startsWith('word/')) return cleaned;
  if (cleaned.startsWith('../')) return cleaned.replace(/^\.\.\//, '');
  return `word/${cleaned}`;
}

function parseCssLengthToCm(styleAttr: string, prop: 'width' | 'height'): number | null {
  const re = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([\\d.]+)\\s*(pt|in|cm|mm|px)`, 'i');
  const m = styleAttr.match(re);
  if (!m) return null;
  const val = Number(m[1]);
  const unit = m[2].toLowerCase();
  if (Number.isNaN(val) || val <= 0) return null;
  if (unit === 'cm') return Number(val.toFixed(2));
  if (unit === 'mm') return Number((val / 10).toFixed(2));
  if (unit === 'in') return Number((val * 2.54).toFixed(2));
  if (unit === 'pt') return Number((val * 0.0352778).toFixed(2));
  if (unit === 'px') return Number((val * 0.0264583).toFixed(2));
  return null;
}

function findElementsByLocalName(root: Element | Document, localName: string): Element[] {
  const all = root.getElementsByTagName('*');
  const out: Element[] = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

/**
 * Stage 1 of the Modular Checker:
 * Parses a .docx archive ONCE into an immutable Document IR (ParsedDocxContext).
 */
export async function extractDocxContext(
  arrayBuffer: ArrayBuffer,
  options: CheckerOptions,
): Promise<ParsedDocxContext> {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error(
      'File tidak valid: word/document.xml tidak ditemukan di dalam arsip .docx.',
    );
  }

  const documentXml = await docXmlFile.async('string');
  const doc = parseXml(documentXml);

  const stylesFile = zip.file('word/styles.xml');
  const stylesDoc = stylesFile ? parseXml(await stylesFile.async('string')) : null;
  const { docDefaults, resolveStyle } = extractStyleSystem(stylesDoc);

  const settingsFile = zip.file('word/settings.xml');
  const settingsXml = settingsFile ? await settingsFile.async('string') : '';
  const mirrorMarginsEnabled = /<w:mirrorMargins\b/i.test(settingsXml);
  const evenAndOddHeaders = /<w:evenAndOddHeaders\b/i.test(settingsXml);

  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relsXml = relsFile ? await relsFile.async('string') : '';
  const relMap = parseRelationshipMap(relsXml);

  // Pre-cache all media image pixel dimensions
  const mediaMetaMap = new Map<
    string,
    { width: number; height: number; format: 'PNG' | 'JPEG' } | null
  >();
  for (const path of Object.keys(zip.files)) {
    if (/^word\/media\/.+$/i.test(path)) {
      if (/\.(png|jpe?g)$/i.test(path)) {
        const bytes = await zip.files[path].async('uint8array');
        mediaMetaMap.set(path.toLowerCase(), inspectImagePixelSize(bytes));
      } else {
        mediaMetaMap.set(path.toLowerCase(), null);
      }
    }
  }

  // Pre-parse all headers & footers
  const hfCache = new Map<
    string,
    { hasPageField: boolean; hasImage: boolean; text: string }
  >();
  let headerFooterFilesCount = 0;
  let hasAnyPageField = false;
  for (const path of Object.keys(zip.files)) {
    if (/^word\/(header|footer)\d*\.xml$/i.test(path)) {
      headerFooterFilesCount++;
      const xml = await zip.files[path].async('string');
      const hasPg =
        /\bPAGE\b/i.test(xml) || /w:pgNum\b/i.test(xml) || /w:fldSimple[^>]*PAGE/i.test(xml);
      if (hasPg) hasAnyPageField = true;
      const hasImg = /<w:drawing\b|<w:pict\b|<a:blip\b/i.test(xml);
      let text = '';
      try {
        const hfDoc = parseXml(xml);
        text = getElementsByWName(hfDoc, 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim();
      } catch {
        text = '';
      }
      hfCache.set(path.toLowerCase(), {
        hasPageField: hasPg,
        hasImage: hasImg,
        text,
      });
    }
  }

  const defaultFont = docDefaults.font || 'Calibri (default Word)';
  const defaultSizePt = docDefaults.sizePt ?? 11;
  const defaultLineVal = docDefaults.lineVal ?? 276;

  const paragraphs: ParsedParagraph[] = [];
  const tables: ParsedTable[] = [];
  const allImages: ParsedImage[] = [];
  const rawSections: { sectPr: Element; startParaIdx: number; endParaIdx: number }[] = [];

  let currentSectionIdx = 0;
  let currentSectionStartPara = 0;

  const extractImagesInParagraph = (
    p: Element,
    paragraphIndex: number,
    sectionIndex: number,
    inTable: boolean,
    tableIndex: number | null,
  ): ParsedImage[] => {
    const found: ParsedImage[] = [];

    // 1. Modern DrawingML (<w:drawing>)
    const drawings = getElementsByWName(p, 'drawing');
    for (const d of drawings) {
      const extent = findElementsByLocalName(d, 'extent')[0];
      const cx = extent ? Number(extent.getAttribute('cx') || 0) : 0;
      const cy = extent ? Number(extent.getAttribute('cy') || 0) : 0;
      const widthCm = cx > 0 ? Number((cx / EMU_PER_CM).toFixed(2)) : null;
      const heightCm = cy > 0 ? Number((cy / EMU_PER_CM).toFixed(2)) : null;

      const blip = findElementsByLocalName(d, 'blip')[0];
      const rId =
        blip?.getAttributeNS(R_NS, 'embed') ||
        blip?.getAttribute('r:embed') ||
        blip?.getAttributeNS(R_NS, 'link') ||
        blip?.getAttribute('r:link') ||
        '';
      const isAnchored = findElementsByLocalName(d, 'anchor').length > 0;
      const target = rId ? relMap.get(rId) : undefined;
      const mediaPath = target ? resolveWordTargetPath(target) : null;
      const dim = mediaPath ? mediaMetaMap.get(mediaPath.toLowerCase()) ?? null : null;
      const effectiveDpi =
        dim && widthCm && widthCm > 0
          ? Math.round(dim.width / (widthCm / 2.54))
          : dim
            ? Math.round(dim.width / 5.51)
            : null;

      // Only record drawings that actually reference an image (<a:blip>), NOT pure textboxes/lines!
      if (rId) {
        const img: ParsedImage = {
          rId,
          mediaPath,
          fileName: mediaPath ? mediaPath.split('/').pop() || 'image' : 'embedded-image',
          widthCm,
          heightCm,
          pixelWidth: dim?.width ?? null,
          pixelHeight: dim?.height ?? null,
          format: dim?.format ?? (mediaPath ? 'OTHER' : null),
          effectiveDpi,
          paragraphIndex,
          sectionIndex,
          inTable,
          tableIndex,
          isAnchored,
        };
        found.push(img);
        allImages.push(img);
      }
    }

    // 2. Legacy VML (<w:pict>) when no DrawingML matched inside same paragraph
    if (found.length === 0) {
      const picts = getElementsByWName(p, 'pict');
      for (const pict of picts) {
        const shape = findElementsByLocalName(pict, 'shape')[0];
        const styleAttr = shape?.getAttribute('style') || '';
        const widthCm = parseCssLengthToCm(styleAttr, 'width');
        const heightCm = parseCssLengthToCm(styleAttr, 'height');
        const imgData = findElementsByLocalName(pict, 'imagedata')[0];
        const rId =
          imgData?.getAttributeNS(R_NS, 'id') ||
          imgData?.getAttribute('r:id') ||
          '';
        const target = rId ? relMap.get(rId) : undefined;
        const mediaPath = target ? resolveWordTargetPath(target) : null;
        const dim = mediaPath ? mediaMetaMap.get(mediaPath.toLowerCase()) ?? null : null;
        const effectiveDpi =
          dim && widthCm && widthCm > 0
            ? Math.round(dim.width / (widthCm / 2.54))
            : dim
              ? Math.round(dim.width / 5.51)
              : null;

        if (rId) {
          const img: ParsedImage = {
            rId,
            mediaPath,
            fileName: mediaPath ? mediaPath.split('/').pop() || 'vml-image' : 'vml-image',
            widthCm,
            heightCm,
            pixelWidth: dim?.width ?? null,
            pixelHeight: dim?.height ?? null,
            format: dim?.format ?? (mediaPath ? 'OTHER' : null),
            effectiveDpi,
            paragraphIndex,
            sectionIndex,
            inTable,
            tableIndex,
            isAnchored: true,
          };
          found.push(img);
          allImages.push(img);
        }
      }
    }

    return found;
  };

  const parseParagraphNode = (
    p: Element,
    inTable: boolean,
    tableIndex: number | null,
  ): { parsed: ParsedParagraph; trailingSectPr: Element | null } => {
    const index = paragraphs.length;
    const styleId = getParagraphStyleId(p);
    const resolved = resolveStyle(styleId);
    const text = getParagraphText(p);
    const trimmed = text.trim();

    // Extract text inside nested DrawingML textboxes (<w:txbxContent>) — avoids duplicates from <mc:Fallback>
    const txbxParts: string[] = [];
    for (const txbx of findElementsByLocalName(p, 'txbxContent')) {
      let insideFallback = false;
      let curr: Node | null = txbx.parentNode;
      while (curr && curr !== p) {
        if (curr.nodeType === 1 && (curr as Element).localName === 'Fallback') {
          insideFallback = true;
          break;
        }
        curr = curr.parentNode;
      }
      if (insideFallback) continue;
      const boxParas = getElementsByWName(txbx, 'p');
      for (const bp of boxParas) {
        const line = getElementsByWName(bp, 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim();
        if (line) txbxParts.push(line);
      }
    }
    const textboxText = txbxParts.join('\n');

    const pPr = getDirectChildByLocalName(p, 'pPr');
    const jcEl = pPr ? getDirectChildByLocalName(pPr, 'jc') : null;
    const jc = getWAttr(jcEl, 'val') ?? resolved.jc;

    const indEl = pPr ? getDirectChildByLocalName(pPr, 'ind') : null;
    const firstLineTwips = Number(
      getWAttr(indEl, 'firstLine') ?? resolved.firstLineTwips ?? 0,
    );
    const hangingTwips = Number(
      getWAttr(indEl, 'hanging') ?? resolved.hangingTwips ?? 0,
    );
    const leftIndTwips = Number(getWAttr(indEl, 'left') ?? getWAttr(indEl, 'start') ?? 0);

    const spacingEl = pPr ? getDirectChildByLocalName(pPr, 'spacing') : null;
    const lineVal = Number(getWAttr(spacingEl, 'line') ?? resolved.lineVal ?? defaultLineVal);
    const spaceBeforeTwips = Number(
      getWAttr(spacingEl, 'before') ?? resolved.spaceBeforeTwips ?? 0,
    );
    const spaceAfterTwips = Number(
      getWAttr(spacingEl, 'after') ?? resolved.spaceAfterTwips ?? 0,
    );

    const hasPageBreakBefore = Boolean(
      pPr && getDirectChildByLocalName(pPr, 'pageBreakBefore'),
    );
    const trailingSectPr = pPr ? getDirectChildByLocalName(pPr, 'sectPr') : null;

    // Detect inline <w:br w:type="page"/> & TOC field instructions
    let hasInlinePageBreak = false;
    for (const br of getElementsByWName(p, 'br')) {
      if (getWAttr(br, 'type') === 'page') {
        hasInlinePageBreak = true;
        break;
      }
    }
    let hasTocField = false;
    for (const instr of getElementsByWName(p, 'instrText')) {
      if (/\bTOC\b/i.test(instr.textContent || '')) {
        hasTocField = true;
        break;
      }
    }
    if (!hasTocField) {
      for (const fld of getElementsByWName(p, 'fldSimple')) {
        if (/\bTOC\b/i.test(getWAttr(fld, 'instr') || '')) {
          hasTocField = true;
          break;
        }
      }
    }

    const images = extractImagesInParagraph(
      p,
      index,
      currentSectionIdx,
      inTable,
      tableIndex,
    );

    // Parse runs with style inheritance
    const runEls = getElementsByWName(p, 'r');
    const runs: ParsedRun[] = [];
    let firstNonEmptyRunIsSuperscript = false;
    let seenNonEmptyRun = false;

    const fontFreq = new Map<string, number>();
    const sizeFreq = new Map<number, number>();

    for (const r of runEls) {
      // Skip runs inside nested drawings/textboxes
      let insideBox = false;
      let curr: Node | null = r.parentNode;
      while (curr && curr !== p) {
        if (curr.nodeType === 1) {
          const ln = (curr as Element).localName;
          if (ln === 'txbxContent' || ln === 'Fallback' || ln === 'drawing' || ln === 'pict') {
            insideBox = true;
            break;
          }
        }
        curr = curr.parentNode;
      }
      if (insideBox) continue;

      // Read only direct <w:t> children of this run (ignore <w:t> nested inside DrawingML textboxes / Fallback)
      const rText = Array.from(r.childNodes)
        .filter((n) => n.nodeType === 1 && (n as Element).localName === 't')
        .map((t) => t.textContent || '')
        .join('');
      const rTrimmed = rText.trim();
      if (!rTrimmed) continue;

      const rPr = getDirectChildByLocalName(r, 'rPr');
      const rStyleEl = rPr ? getDirectChildByLocalName(rPr, 'rStyle') : null;
      const rStyleId = getWAttr(rStyleEl, 'val') || '';
      const charResolved = rStyleId ? resolveStyle(rStyleId) : null;

      const rFonts = rPr ? getDirectChildByLocalName(rPr, 'rFonts') : null;
      const font =
        getWAttr(rFonts, 'ascii') ||
        getWAttr(rFonts, 'hAnsi') ||
        getWAttr(rFonts, 'cs') ||
        charResolved?.font ||
        resolved.font ||
        defaultFont;

      const szEl = rPr ? getDirectChildByLocalName(rPr, 'sz') : null;
      const szVal = getWAttr(szEl, 'val');
      const sizePt = szVal
        ? halfPointsToPt(Number(szVal))
        : charResolved?.sizePt ?? resolved.sizePt ?? defaultSizePt;

      const boldToggle = parseBoolToggle(rPr ? getDirectChildByLocalName(rPr, 'b') : null);
      const bold = boldToggle ?? charResolved?.bold ?? resolved.bold ?? false;

      const italicToggle = parseBoolToggle(rPr ? getDirectChildByLocalName(rPr, 'i') : null);
      const italic = italicToggle ?? charResolved?.italic ?? resolved.italic ?? false;

      const colorEl = rPr ? getDirectChildByLocalName(rPr, 'color') : null;
      const colorHex =
        normalizeColorHex(getWAttr(colorEl, 'val')) ??
        charResolved?.colorHex ??
        resolved.colorHex ??
        'auto';

      const vertEl = rPr ? getDirectChildByLocalName(rPr, 'vertAlign') : null;
      const vertVal = getWAttr(vertEl, 'val');
      const vertAlign =
        vertVal === 'superscript' || vertVal === 'subscript' ? vertVal : null;

      if (!seenNonEmptyRun) {
        seenNonEmptyRun = true;
        if (vertAlign === 'superscript' && rTrimmed.length <= 2) {
          firstNonEmptyRunIsSuperscript = true;
        }
      }

      const weight = rTrimmed.length;
      fontFreq.set(font, (fontFreq.get(font) || 0) + weight);
      sizeFreq.set(sizePt, (sizeFreq.get(sizePt) || 0) + weight);

      runs.push({
        text: rText,
        font,
        sizePt,
        bold,
        italic,
        colorHex,
        vertAlign,
      });
    }

    const dominantFont =
      Array.from(fontFreq.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] ||
      resolved.font ||
      defaultFont;
    const dominantSizePt =
      Array.from(sizeFreq.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] ||
      resolved.sizePt ||
      defaultSizePt;

    const isAllBold = runs.length > 0 && runs.every((r) => r.bold);
    const isAllItalic = runs.length > 0 && runs.every((r) => r.italic);

    const isTableFootnote =
      !inTable &&
      trimmed.length > 0 &&
      (firstNonEmptyRunIsSuperscript ||
        (runs.length > 0 && runs.every((r) => r.sizePt <= 10.5)) ||
        /^(?:[a-z]\s+)?(?:Sumber|Source|Keterangan|Catatan)\s*[:：]/i.test(trimmed));

    const parsed: ParsedParagraph = {
      index,
      sectionIndex: currentSectionIdx,
      text,
      trimmed,
      textboxText,
      styleId,
      isEmpty: trimmed.length === 0 && images.length === 0 && textboxText.length === 0,
      inTable,
      tableIndex,
      isList: isListParagraph(p),
      numLevel: getParagraphNumberingLevel(p),
      jc,
      firstLineTwips,
      hangingTwips,
      leftIndTwips,
      lineVal,
      spaceBeforeTwips,
      spaceAfterTwips,
      hasPageBreakBefore,
      hasInlinePageBreak,
      hasSectionBreakAfter: Boolean(trailingSectPr),
      hasTocField,
      runs,
      images,
      dominantFont,
      dominantSizePt,
      isAllBold,
      isAllItalic,
      firstNonEmptyRunIsSuperscript,
      isTableFootnote,
    };

    paragraphs.push(parsed);
    return { parsed, trailingSectPr };
  };

  // Walk <w:body> direct children in exact document order
  const body = getElementsByWName(doc, 'body')[0];
  let lastOutsideParagraphIdx: number | null = null;
  const pendingTablesNeedNextOutside: ParsedTable[] = [];

  if (body) {
    for (let i = 0; i < body.childNodes.length; i++) {
      const child = body.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      const ln = el.localName;

      if (ln === 'p') {
        const { parsed, trailingSectPr } = parseParagraphNode(el, false, null);
        if (!parsed.isEmpty && pendingTablesNeedNextOutside.length > 0) {
          for (const tbl of pendingTablesNeedNextOutside) {
            tbl.nextOutsideParagraphIdx = parsed.index;
          }
          pendingTablesNeedNextOutside.length = 0;
        }
        if (!parsed.isEmpty) {
          lastOutsideParagraphIdx = parsed.index;
        }
        if (trailingSectPr) {
          rawSections.push({
            sectPr: trailingSectPr,
            startParaIdx: currentSectionStartPara,
            endParaIdx: parsed.index,
          });
          currentSectionIdx++;
          currentSectionStartPara = paragraphs.length;
        }
      } else if (ln === 'tbl') {
        const tableIndex = tables.length;
        const startParagraphIdx = paragraphs.length;
        const tblSectionIdx = currentSectionIdx;

        // Inspect table-level borders (<w:tblPr><w:tblBorders>)
        const tblPr = getDirectChildByLocalName(el, 'tblPr');
        const tblBorders = tblPr ? getDirectChildByLocalName(tblPr, 'tblBorders') : null;
        const borders = {
          top: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'top') : null),
          bottom: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'bottom') : null),
          left: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'left') : null),
          right: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'right') : null),
          insideH: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'insideH') : null),
          insideV: parseBorderElement(tblBorders ? getDirectChildByLocalName(tblBorders, 'insideV') : null),
        };

        // Also inspect cell-level borders (<w:tcPr><w:tcBorders>) because Word/Docs often sets borders per cell!
        const rows = getDirectChildByLocalName(el, 'tr')
          ? Array.from(el.childNodes).filter(
              (n) => n.nodeType === 1 && (n as Element).localName === 'tr',
            ) as Element[]
          : [];
        let maxCols = 0;
        let cellHasVerticalBorder = false;
        let cellHasTopOrBottomBorder = false;
        let bodyRowHasInnerHorizontalBorder = false;
        const cellFonts: string[] = [];
        const cellSizesPt: number[] = [];
        const headerTexts: string[] = [];
        const allCellTexts: string[] = [];

        // Detect multi-row headers (e.g. PPTA Tabel 29 / Suplemen 5 spanning headers with vMerge/gridSpan or tblHeader)
        let headerRowCount = 1;
        for (let rIdx = 0; rIdx < rows.length; rIdx++) {
          const row = rows[rIdx];
          const trPr = getDirectChildByLocalName(row, 'trPr');
          if (trPr && getDirectChildByLocalName(trPr, 'tblHeader')) {
            headerRowCount = Math.max(headerRowCount, rIdx + 1);
          }
          if (rIdx === 0 && rows.length >= 3) {
            const row0Cells = Array.from(row.childNodes).filter(
              (n) => n.nodeType === 1 && (n as Element).localName === 'tc',
            ) as Element[];
            const hasSpan = row0Cells.some((tc) => {
              const tcPr = getDirectChildByLocalName(tc, 'tcPr');
              if (!tcPr) return false;
              const gs = getDirectChildByLocalName(tcPr, 'gridSpan');
              const vm = getDirectChildByLocalName(tcPr, 'vMerge');
              return (gs && Number(getWAttr(gs, 'val') || 1) > 1) || Boolean(vm);
            });
            if (hasSpan) headerRowCount = Math.max(headerRowCount, 2);
          }
        }

        for (let rIdx = 0; rIdx < rows.length; rIdx++) {
          const row = rows[rIdx];
          const cells = Array.from(row.childNodes).filter(
            (n) => n.nodeType === 1 && (n as Element).localName === 'tc',
          ) as Element[];
          if (cells.length > maxCols) maxCols = cells.length;

          for (const tc of cells) {
            const tcPr = getDirectChildByLocalName(tc, 'tcPr');
            const tcBorders = tcPr ? getDirectChildByLocalName(tcPr, 'tcBorders') : null;
            if (tcBorders) {
              const bL = parseBorderElement(getDirectChildByLocalName(tcBorders, 'left'));
              const bR = parseBorderElement(getDirectChildByLocalName(tcBorders, 'right'));
              const bT = parseBorderElement(getDirectChildByLocalName(tcBorders, 'top'));
              const bB = parseBorderElement(getDirectChildByLocalName(tcBorders, 'bottom'));
              if (bL.visible || bR.visible) cellHasVerticalBorder = true;
              if (bT.visible || bB.visible) cellHasTopOrBottomBorder = true;
              // Inner body row horizontal lines (exclude multi-row header & last row bottom)
              if (rIdx >= headerRowCount && rIdx < rows.length - 1 && bB.visible) {
                bodyRowHasInnerHorizontalBorder = true;
              }
            }

            const cellParas = getElementsByWName(tc, 'p');
            for (const cp of cellParas) {
              const { parsed } = parseParagraphNode(cp, true, tableIndex);
              if (parsed.trimmed) {
                allCellTexts.push(parsed.trimmed);
                if (rIdx === 0) headerTexts.push(parsed.trimmed);
                for (const run of parsed.runs) {
                  cellFonts.push(run.font);
                  cellSizesPt.push(run.sizePt);
                }
              }
            }
          }
        }

        const hasVisibleVerticalBorders =
          borders.left.visible ||
          borders.right.visible ||
          borders.insideV.visible ||
          cellHasVerticalBorder;
        const hasVisibleTopBottomBorders =
          borders.top.visible || borders.bottom.visible || cellHasTopOrBottomBorder;
        const hasVisibleInnerHorizontalGrid =
          (borders.insideH.visible && rows.length >= 3) || bodyRowHasInnerHorizontalBorder;

        const allTextJoined = allCellTexts.join(' ');
        const hasAnyBorder =
          hasVisibleVerticalBorders ||
          hasVisibleTopBottomBorders ||
          borders.insideH.visible;
        const looksLikeSignatureOrLayout =
          rows.length <= 1 ||
          maxCols <= 1 ||
          !hasAnyBorder ||
          /disetujui\s+oleh|diketahui\s+oleh|approved\s+by|ketua\s+program\s+studi|pembimbing|nip\.\s*\d|penguji\s+luar|sisipkan\s+gambar/i.test(
            allTextJoined,
          );

        const parsedTable: ParsedTable = {
          index: tableIndex,
          sectionIndex: tblSectionIdx,
          startParagraphIdx,
          endParagraphIdx: Math.max(startParagraphIdx, paragraphs.length - 1),
          prevOutsideParagraphIdx: lastOutsideParagraphIdx,
          nextOutsideParagraphIdx: null,
          rowCount: rows.length,
          colCount: maxCols,
          borders,
          hasVisibleVerticalBorders,
          hasVisibleTopBottomBorders,
          hasVisibleInnerHorizontalGrid,
          isLayoutTable: looksLikeSignatureOrLayout,
          cellFonts,
          cellSizesPt,
          headerRowText: headerTexts.join(' | '),
          allText: allTextJoined,
        };
        tables.push(parsedTable);
        pendingTablesNeedNextOutside.push(parsedTable);
      } else if (ln === 'sdt') {
        // Unwrap Structured Document Tag (e.g. Word built-in Table of Contents!)
        const sdtParas = getElementsByWName(el, 'p');
        for (const sp of sdtParas) {
          const { parsed } = parseParagraphNode(sp, false, null);
          if (!parsed.isEmpty) lastOutsideParagraphIdx = parsed.index;
        }
      } else if (ln === 'sectPr') {
        rawSections.push({
          sectPr: el,
          startParaIdx: currentSectionStartPara,
          endParaIdx: Math.max(currentSectionStartPara, paragraphs.length - 1),
        });
      }
    }
  }

  // Convert rawSections into typed ParsedSection[] with resolved headers/footers
  const sections: ParsedSection[] = rawSections.map((rs, idx) => {
    const sectPr = rs.sectPr;
    const pgSz = getDirectChildByLocalName(sectPr, 'pgSz');
    const wRaw = Number(getWAttr(pgSz, 'w') || 0);
    const hRaw = Number(getWAttr(pgSz, 'h') || 0);
    const widthCm = wRaw > 0 ? twipsToCm(wRaw) : null;
    const heightCm = hRaw > 0 ? twipsToCm(hRaw) : null;
    const isLandscape =
      getWAttr(pgSz, 'orient') === 'landscape' ||
      (widthCm !== null && heightCm !== null && widthCm > heightCm);

    const pgMar = getDirectChildByLocalName(sectPr, 'pgMar');
    const topCm = pgMar ? twipsToCm(Number(getWAttr(pgMar, 'top') || 0)) : null;
    const bottomCm = pgMar ? twipsToCm(Number(getWAttr(pgMar, 'bottom') || 0)) : null;
    const leftCm = pgMar ? twipsToCm(Number(getWAttr(pgMar, 'left') || 0)) : null;
    const gutterCm = pgMar ? twipsToCm(Number(getWAttr(pgMar, 'gutter') || 0)) : 0;
    const effectiveLeftCm =
      leftCm !== null ? Number((leftCm + gutterCm).toFixed(2)) : null;
    const rightCm = pgMar ? twipsToCm(Number(getWAttr(pgMar, 'right') || 0)) : null;

    const typeEl = getDirectChildByLocalName(sectPr, 'type');
    const typeVal = (getWAttr(typeEl, 'val') || 'nextPage') as ParsedSection['sectionType'];

    const pgNumType = getDirectChildByLocalName(sectPr, 'pgNumType');
    const pgNumFmt = getWAttr(pgNumType, 'fmt');
    const pgNumStartRaw = getWAttr(pgNumType, 'start');
    const pgNumStart =
      pgNumStartRaw !== null && pgNumStartRaw !== '' ? Number(pgNumStartRaw) : null;

    const titlePg = Boolean(getDirectChildByLocalName(sectPr, 'titlePg'));

    const headers: ParsedHeaderFooter[] = [];
    const footers: ParsedHeaderFooter[] = [];

    for (let c = 0; c < sectPr.childNodes.length; c++) {
      const node = sectPr.childNodes[c];
      if (node.nodeType !== 1) continue;
      const el = node as Element;
      if (el.localName === 'headerReference' || el.localName === 'footerReference') {
        const kind = el.localName === 'headerReference' ? 'header' : 'footer';
        const refType = (getWAttr(el, 'type') || 'default') as 'default' | 'first' | 'even';
        const rId =
          el.getAttributeNS(R_NS, 'id') || el.getAttribute('r:id') || '';
        const target = rId ? relMap.get(rId) : undefined;
        const fullPath = target ? resolveWordTargetPath(target) : '';
        const info = fullPath ? hfCache.get(fullPath.toLowerCase()) : undefined;
        const entry: ParsedHeaderFooter = {
          target: fullPath,
          kind,
          type: refType,
          hasPageField: info?.hasPageField ?? false,
          hasImage: info?.hasImage ?? false,
          text: info?.text ?? '',
        };
        if (kind === 'header') headers.push(entry);
        else footers.push(entry);
      }
    }

    const hasPageNumInHeader = headers.some((h) => h.hasPageField);
    const hasPageNumInFooter = footers.some((f) => f.hasPageField);

    return {
      index: idx,
      widthCm,
      heightCm,
      isLandscape,
      topCm,
      bottomCm,
      leftCm,
      gutterCm,
      effectiveLeftCm,
      rightCm,
      sectionType: typeVal,
      pgNumFmt,
      pgNumStart,
      titlePg,
      headers,
      footers,
      hasPageNumInHeader,
      hasPageNumInFooter,
      hasAnyPageNum: hasPageNumInHeader || hasPageNumInFooter,
      startParagraphIdx: rs.startParaIdx,
      endParagraphIdx: rs.endParaIdx,
    };
  });

  return {
    options,
    zip,
    mirrorMarginsEnabled,
    evenAndOddHeaders,
    defaultFont,
    defaultSizePt,
    defaultLineVal,
    sections,
    paragraphs,
    tables,
    images: allImages,
    headerFooterFilesCount,
    hasAnyPageField,
    blocks: [],
    paragraphBlockMap: new Map(),
  };
}
