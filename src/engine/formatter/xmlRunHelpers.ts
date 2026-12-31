import { PPTA_SPECS, ptToHalfPoints, sortKeywordsAlphabetically } from '../pptaRules';
import {
  W_NS,
  getDirectChildByLocalName,
  getElementsByWName,
  getOrCreateWChild,
  getParagraphText,
  getWAttr,
  isDisplayMathParagraph,
  isInsideMath,
  isInsideNestedBox,
  isInsideSimpleField,
  removeWAttr,
  setWAttr,
} from '../xmlUtils';

export function isTableFootnoteParagraph(p: Element, trimmed: string): boolean {
  if (!trimmed || trimmed.length > 420) return false;
  if (/^(?:[a-z]\s+)?(?:Sumber|Source|Keterangan|Catatan)\s*[:：]/i.test(trimmed)) {
    return true;
  }
  const runs = getElementsByWName(p, 'r');
  let seenFirst = false;
  let allSmallPt = false;
  let checkedSizes = 0;
  for (const r of runs) {
    const rt = getElementsByWName(r, 't')
      .map((t) => t.textContent || '')
      .join('')
      .trim();
    if (!rt) continue;
    const rPr = getDirectChildByLocalName(r, 'rPr');
    if (!seenFirst) {
      seenFirst = true;
      const va = rPr ? getDirectChildByLocalName(rPr, 'vertAlign') : null;
      if (getWAttr(va, 'val') === 'superscript' && rt.length <= 2) {
        return true;
      }
    }
    const sz = rPr ? getDirectChildByLocalName(rPr, 'sz') : null;
    const szVal = Number(getWAttr(sz, 'val') || 0);
    if (szVal > 0) {
      checkedSizes++;
      allSmallPt = checkedSizes === 1 ? szVal <= 21 : allSmallPt && szVal <= 21;
    }
  }
  return checkedSizes > 0 && allSmallPt;
}

export function isCodeOrMathParagraph(p: Element): boolean {
  if (isDisplayMathParagraph(p, getParagraphText(p).trim())) {
    return true;
  }
  const runs = getElementsByWName(p, 'r');
  let checked = 0;
  for (const r of runs) {
    if (isInsideNestedBox(r, p) || isInsideMath(r, p)) continue;
    const rt = getElementsByWName(r, 't')
      .map((t) => t.textContent || '')
      .join('')
      .trim();
    if (!rt) continue;
    const rPr = getDirectChildByLocalName(r, 'rPr');
    const rFonts = rPr ? getDirectChildByLocalName(rPr, 'rFonts') : null;
    const f = (
      getWAttr(rFonts, 'ascii') ||
      getWAttr(rFonts, 'hAnsi') ||
      getWAttr(rFonts, 'cs') ||
      ''
    ).toLowerCase();
    if (!f) return false;
    if (f.includes('courier') || f.includes('consolas') || f.includes('cambria math')) {
      checked++;
    } else {
      return false;
    }
  }
  return checked > 0;
}

/**
 * Returns true if a <w:r> is a Word field control run (<w:fldChar>, <w:instrText>, <w:delInstrText>)
 * that must never be visually restyled or altered (protects Zotero, Mendeley, EndNote, TOC, REF fields).
 */
export function isFieldControlRun(r: Element): boolean {
  for (let i = 0; i < r.childNodes.length; i++) {
    const child = r.childNodes[i];
    if (child.nodeType !== 1) continue;
    const ln = (child as Element).localName;
    if (ln === 'fldChar' || ln === 'instrText' || ln === 'delInstrText') {
      return true;
    }
  }
  return false;
}

/**
 * Collects all <w:r> elements inside active Word complex fields (<w:fldChar begin..end>)
 * or <w:fldSimple> wrappers (e.g. Zotero, Mendeley, EndNote, Word Citation/REF/SEQ fields).
 * Text regexes & run-splitting MUST skip these runs so live reference-manager links stay 100% intact.
 */
export function collectProtectedFieldRuns(p: Element): Set<Element> {
  const protectedRuns = new Set<Element>();
  let fieldDepth = 0;

  const walk = (container: Element) => {
    for (let i = 0; i < container.childNodes.length; i++) {
      const node = container.childNodes[i];
      if (node.nodeType !== 1) continue;
      const el = node as Element;
      const ln = el.localName;

      if (ln === 'txbxContent' || ln === 'Fallback' || ln === 'pict' || ln === 'drawing' || ln === 'oMath' || ln === 'oMathPara') {
        continue;
      }

      if (ln === 'fldSimple') {
        for (const r of getElementsByWName(el, 'r')) {
          protectedRuns.add(r);
        }
        continue;
      }

      if (ln === 'r') {
        const fldChars = getElementsByWName(el, 'fldChar');
        let startsField = false;
        let endsField = false;
        for (const fc of fldChars) {
          const ft = (getWAttr(fc, 'fldCharType') || '').toLowerCase();
          if (ft === 'begin') {
            fieldDepth++;
            startsField = true;
          } else if (ft === 'end') {
            endsField = true;
          }
        }
        if (fieldDepth > 0 || startsField || endsField || isFieldControlRun(el)) {
          protectedRuns.add(el);
        }
        if (endsField && fieldDepth > 0) {
          fieldDepth--;
        }
        continue;
      }

      if (ln === 'hyperlink' || ln === 'sdt' || ln === 'sdtContent' || ln === 'smartTag' || ln === 'ins') {
        walk(el);
      }
    }
  };

  walk(p);
  return protectedRuns;
}

/**
 * Returns only plain editable <w:t> nodes in paragraph `p`, strictly excluding:
 * - Zotero/Mendeley/Word dynamic fields (<w:fldSimple> and <w:fldChar begin..end>)
 * - Native Word equations (<m:oMath> / <m:oMathPara>)
 * - Nested floating textboxes, drawings, VML picts, and mc:Fallback blocks
 */
export function getEditableTextNodes(p: Element): Element[] {
  const protectedFieldRuns = collectProtectedFieldRuns(p);
  const allTs = getElementsByWName(p, 't');
  const editable: Element[] = [];

  for (const t of allTs) {
    if (isInsideNestedBox(t, p) || isInsideMath(t, p) || isInsideSimpleField(t, p)) {
      continue;
    }
    const parentRun = t.parentNode && t.parentNode.nodeType === 1 ? (t.parentNode as Element) : null;
    if (parentRun && parentRun.localName === 'r' && protectedFieldRuns.has(parentRun)) {
      continue;
    }
    editable.push(t);
  }
  return editable;
}

/**
 * Returns <w:r> runs safe for font/size standardization (excludes nested textboxes/drawings,
 * OMML math equations, and field control runs like <w:fldChar>/<w:instrText>).
 */
export function getStyleableRuns(p: Element): Element[] {
  return getElementsByWName(p, 'r').filter(
    (r) => !isInsideNestedBox(r, p) && !isInsideMath(r, p) && !isFieldControlRun(r),
  );
}

export function setRunFontAndSize(
  doc: globalThis.Document,
  r: Element,
  sizePt: number,
  options?: { bold?: boolean; forceBlack?: boolean },
): boolean {
  if (isFieldControlRun(r) || isInsideMath(r)) {
    return false;
  }
  const rPr = getOrCreateWChild(doc, r, 'rPr', true);
  const rFonts = getOrCreateWChild(doc, rPr, 'rFonts');
  const prevFont = getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || '';
  if (prevFont.toLowerCase().includes('courier new') || prevFont.toLowerCase().includes('cambria math')) {
    return false; // Preserve allowed monospace/math fonts per Suplemen 1 PPTA 2026
  }
  const fontChanged = prevFont.toLowerCase() !== 'times new roman';

  setWAttr(rFonts, 'ascii', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'hAnsi', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'cs', PPTA_SPECS.font.primary);
  setWAttr(rFonts, 'eastAsia', PPTA_SPECS.font.primary);
  removeWAttr(rFonts, 'asciiTheme');
  removeWAttr(rFonts, 'hAnsiTheme');
  removeWAttr(rFonts, 'cstheme');
  removeWAttr(rFonts, 'eastAsiaTheme');

  const hp = String(ptToHalfPoints(sizePt));
  const sz = getOrCreateWChild(doc, rPr, 'sz');
  setWAttr(sz, 'val', hp);
  const szCs = getOrCreateWChild(doc, rPr, 'szCs');
  setWAttr(szCs, 'val', hp);

  if (options?.bold === true) {
    const b = getOrCreateWChild(doc, rPr, 'b');
    removeWAttr(b, 'val');
    const bCs = getOrCreateWChild(doc, rPr, 'bCs');
    removeWAttr(bCs, 'val');
  } else if (options?.bold === false) {
    const b = getOrCreateWChild(doc, rPr, 'b');
    setWAttr(b, 'val', '0');
    const bCs = getOrCreateWChild(doc, rPr, 'bCs');
    setWAttr(bCs, 'val', '0');
  }

  if (options?.forceBlack !== false) {
    const color = getOrCreateWChild(doc, rPr, 'color');
    setWAttr(color, 'val', '000000');
    removeWAttr(color, 'themeColor');
  }

  return fontChanged;
}

export function ensurePreserveSpace(tNode: Element): void {
  const txt = tNode.textContent || '';
  if (/^\s|\s$/.test(txt)) {
    tNode.setAttribute('xml:space', 'preserve');
  }
}

export function getRunVisualSignature(r: Element): string | null {
  // Only coalesce plain text runs (no drawings, tabs, breaks, fields, symbols, footnotes)
  for (let i = 0; i < r.childNodes.length; i++) {
    const child = r.childNodes[i];
    if (child.nodeType !== 1) continue;
    const ln = (child as Element).localName;
    if (ln !== 'rPr' && ln !== 't') return null;
  }
  const rPr = getDirectChildByLocalName(r, 'rPr');
  if (!rPr) return 'plain';
  const isFlagOn = (name: string) => {
    const el = getDirectChildByLocalName(rPr, name);
    if (!el) return '0';
    const val = getWAttr(el, 'val');
    return val === '0' || val === 'false' ? '0' : '1';
  };
  const va = getWAttr(getDirectChildByLocalName(rPr, 'vertAlign'), 'val') || '';
  const u = getWAttr(getDirectChildByLocalName(rPr, 'u'), 'val') || '';
  const rFonts = getDirectChildByLocalName(rPr, 'rFonts');
  const font = (getWAttr(rFonts, 'ascii') || getWAttr(rFonts, 'hAnsi') || '').toLowerCase();
  const sz = getWAttr(getDirectChildByLocalName(rPr, 'sz'), 'val') || '';
  return `b:${isFlagOn('b')}|i:${isFlagOn('i')}|va:${va}|u:${u}|f:${font}|sz:${sz}`;
}

/**
 * Safely merges adjacent sibling <w:r> elements with identical visual formatting
 * so Word's XML run-splitting (w:rsidR / proofErr) never breaks citation, SI, or EYD regex fixes,
 * while strictly preserving italic species names, superscripts, subscripts, tabs, and drawings!
 */
export function coalesceIdenticalAdjacentRuns(p: Element): void {
  const protectedFieldRuns = collectProtectedFieldRuns(p);

  // Strip spellcheck markers (<w:proofErr>) between runs so adjacent identical runs meet cleanly
  const toRemove: ChildNode[] = [];
  for (let i = 0; i < p.childNodes.length; i++) {
    const node = p.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === 'proofErr') {
      toRemove.push(node);
    }
  }
  for (const n of toRemove) p.removeChild(n);

  let prevRun: Element | null = null;
  let prevSig: string | null = null;
  const children = Array.from(p.childNodes);

  for (const node of children) {
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.localName !== 'r' || protectedFieldRuns.has(el)) {
      prevRun = null;
      prevSig = null;
      continue;
    }
    const sig = getRunVisualSignature(el);
    if (sig && prevRun && prevSig === sig) {
      const prevT = getElementsByWName(prevRun, 't')[0];
      const curTs = getElementsByWName(el, 't');
      if (prevT && curTs.length > 0) {
        prevT.textContent = (prevT.textContent || '') + curTs.map((t) => t.textContent || '').join('');
        ensurePreserveSpace(prevT);
        p.removeChild(el);
        continue;
      }
    }
    prevRun = sig ? el : null;
    prevSig = sig;
  }
}

/**
 * Splits any non-italic plain text run containing "et al." so that "et al." is properly
 * formatted in italic (<w:i/>) per IPB PPTA 2026 Supplement 7-8!
 * Strictly skips Zotero/Mendeley/Word field runs so reference-manager fields remain intact.
 */
export function italicizeEtAlInParagraph(doc: globalThis.Document, p: Element): number {
  const protectedFieldRuns = collectProtectedFieldRuns(p);
  let fixedCount = 0;
  const children = Array.from(p.childNodes);

  for (const node of children) {
    if (node.nodeType !== 1) continue;
    const r = node as Element;
    if (r.localName !== 'r' || protectedFieldRuns.has(r)) continue;
    const sig = getRunVisualSignature(r);
    if (!sig) continue;
    const rPr = getDirectChildByLocalName(r, 'rPr');
    const existingI = rPr ? getDirectChildByLocalName(rPr, 'i') : null;
    const alreadyItalic = Boolean(
      existingI && getWAttr(existingI, 'val') !== '0' && getWAttr(existingI, 'val') !== 'false',
    );
    if (alreadyItalic) continue;

    const tNodes = getElementsByWName(r, 't');
    const fullText = tNodes.map((t) => t.textContent || '').join('');
    if (!/\bet\s+al\./i.test(fullText)) continue;

    const parts = fullText.split(/(\bet\s+al\.)/gi);
    if (parts.length <= 1) continue;

    for (const part of parts) {
      if (!part) continue;
      const newRun = doc.createElementNS(W_NS, 'w:r');
      const newRPr = rPr ? (rPr.cloneNode(true) as Element) : doc.createElementNS(W_NS, 'w:rPr');
      if (/^et\s+al\.$/i.test(part)) {
        const iEl = getOrCreateWChild(doc, newRPr, 'i');
        removeWAttr(iEl, 'val');
        const iCsEl = getOrCreateWChild(doc, newRPr, 'iCs');
        removeWAttr(iCsEl, 'val');
        fixedCount++;
      }
      newRun.appendChild(newRPr);
      const newT = doc.createElementNS(W_NS, 'w:t');
      newT.textContent = /^et\s+al\.$/i.test(part) ? 'et al.' : part;
      ensurePreserveSpace(newT);
      newRun.appendChild(newT);
      p.insertBefore(newRun, r);
    }
    p.removeChild(r);
  }

  return fixedCount;
}

/**
 * Sorts "Kata kunci: ..." / "Keywords: ..." alphabetically (A-Z) per PPTA 2026 without
 * destroying bold prefix runs.
 */
export function sortKeywordsInParagraph(p: Element): boolean {
  const fullText = getParagraphText(p);
  const match = fullText.match(/^(\s*(?:Kata\s+kunci|Keywords)\s*[:：]\s*)(.+)$/i);
  if (!match) return false;
  const prefix = match[1];
  const rawList = match[2].trim();
  const hasTrailingDot = /\.$/.test(rawList);
  const cleanRaw = rawList.replace(/\.$/, '').trim();
  const originalItems = cleanRaw
    .split(/[,;]/)
    .map((k) => k.trim())
    .filter(Boolean);
  if (originalItems.length < 2) return false;

  const sortedItems = sortKeywordsAlphabetically(cleanRaw);
  const isSame = originalItems.every((item, idx) => item === sortedItems[idx]);
  if (isSame) return false;

  const separator = cleanRaw.includes(';') ? '; ' : ', ';
  const newValue = sortedItems.join(separator) + (hasTrailingDot ? '.' : '');
  const tNodes = getElementsByWName(p, 't');
  if (tNodes.length === 0) return false;

  // Find the tNode where the colon ends and replace only the keyword list text
  let offset = 0;
  let replaced = false;
  for (const tNode of tNodes) {
    const val = tNode.textContent || '';
    const end = offset + val.length;
    if (!replaced && end >= prefix.length) {
      const localCut = Math.max(0, prefix.length - offset);
      tNode.textContent = val.slice(0, localCut) + newValue;
      ensurePreserveSpace(tNode);
      replaced = true;
    } else if (replaced) {
      tNode.textContent = '';
    }
    offset = end;
  }
  return replaced;
}

/**
 * Removes trailing dot/colon right after a subheading number ("1.1. Latar Belakang" -> "1.1 Latar Belakang",
 * "2.1.1: Analisis" -> "2.1.1 Analisis") while preserving inline formatting runs.
 * IMPORTANT: Requires at least one space after the punctuation so "2.1.1" is NEVER corrupted into "2.1 1"!
 */
export function fixSubheadingNumberingPreservingRuns(p: Element): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  if (tNodes.length === 0) return false;
  const fullText = tNodes.map((t) => t.textContent || '').join('');
  const m = fullText.match(/^(\s*\d+\.\d+(?:\.\d+)?)([\.\:])(\s+)/);
  if (!m) return false;

  const punctIdx = m[1].length;
  let offset = 0;
  for (const tNode of tNodes) {
    const val = tNode.textContent || '';
    if (punctIdx >= offset && punctIdx < offset + val.length) {
      const localIdx = punctIdx - offset;
      tNode.textContent = val.slice(0, localIdx) + val.slice(localIdx + 1);
      ensurePreserveSpace(tNode);
      return true;
    }
    offset += val.length;
  }
  return false;
}

export function stripTrailingPeriodPreservingRuns(p: Element): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  for (let i = tNodes.length - 1; i >= 0; i--) {
    const val = tNodes[i].textContent || '';
    if (!val.trim()) continue;
    if (/\.\s*$/.test(val) && !/\b(?:et\s+al|sp|spp|dkk|dr|prof|s\.p|m\.si)\.\s*$/i.test(val)) {
      tNodes[i].textContent = val.replace(/\.\s*$/, '');
      return true;
    }
    break;
  }
  return false;
}

export function clearAllIndents(ind: Element): void {
  setWAttr(ind, 'firstLine', '0');
  setWAttr(ind, 'left', '0');
  removeWAttr(ind, 'right');
  removeWAttr(ind, 'start');
  removeWAttr(ind, 'end');
  removeWAttr(ind, 'hanging');
  removeWAttr(ind, 'firstLineChars');
  removeWAttr(ind, 'leftChars');
  removeWAttr(ind, 'rightChars');
}

export function paragraphContainsPageOrSectionBreak(p: Element): boolean {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (pPr && getDirectChildByLocalName(pPr, 'sectPr')) return true;
  const brs = getElementsByWName(p, 'br');
  for (const br of brs) {
    const t = getWAttr(br, 'type');
    if (t === 'page' || t === 'column') return true;
  }
  return false;
}

export function paragraphHasDrawing(p: Element): boolean {
  return getElementsByWName(p, 'drawing').length > 0 || getElementsByWName(p, 'pict').length > 0;
}

export function isTocLikeParagraph(p: Element, styleId: string, trimmed: string): boolean {
  if (/^(toc|tableoffigures|listdaftarisi|daftarisi|daftarilustrasi)/i.test(styleId)) {
    return true;
  }
  const instrs = getElementsByWName(p, 'instrText');
  for (const ins of instrs) {
    const txt = ins.textContent || '';
    if (/\b(TOC|PAGEREF|HYPERLINK\s+\\l\s+"_Toc)/i.test(txt)) return true;
  }
  // Tab-separated or dot-leader line ending with page number (Arabic or Roman)
  if (/(?:\.{3,}|\t)\s*(?:[ivxlc]{1,6}|\d{1,4})\s*$/i.test(trimmed)) {
    return true;
  }
  return false;
}

/**
 * Fixes caption prefix ("Tabel 1." -> "Tabel 1  ") and trailing period on table captions
 * WITHOUT flattening runs, so inline italics (e.g. scientific names) and superscripts stay intact!
 */
export function fixCaptionPreservingRuns(p: Element, isTableCaption: boolean): boolean {
  const tNodes = getElementsByWName(p, 't').filter((t) => (t.textContent || '').length > 0);
  if (tNodes.length === 0) return false;

  const fullText = tNodes.map((t) => t.textContent || '').join('');
  let changed = false;

  // 1. Remove period/colon right after "Tabel 1." / "Gambar 2:" and ensure 2 spaces (Bab VI §6.3 & Suplemen 5)
  const prefixMatch = fullText.match(/^(\s*(?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?)([\.\:]?)(\s*)/i);
  if (prefixMatch && (prefixMatch[2].length > 0 || prefixMatch[3].length !== 2)) {
    const startIdx = prefixMatch[1].length;
    const replaceLen = prefixMatch[2].length + prefixMatch[3].length;
    let offset = 0;
    for (const tNode of tNodes) {
      const val = tNode.textContent || '';
      if (startIdx >= offset && startIdx < offset + val.length) {
        const localIdx = startIdx - offset;
        const available = val.length - localIdx;
        const consumeHere = Math.min(replaceLen, available);
        tNode.textContent = val.slice(0, localIdx) + '  ' + val.slice(localIdx + consumeHere);
        ensurePreserveSpace(tNode);
        changed = true;
        break;
      }
      offset += val.length;
    }
  }

  // 2. Remove trailing period on Table captions only (Suplemen 5)
  if (isTableCaption) {
    for (let i = tNodes.length - 1; i >= 0; i--) {
      const val = tNodes[i].textContent || '';
      if (!val.trim()) continue;
      if (/\.\s*$/.test(val)) {
        tNodes[i].textContent = val.replace(/\.\s*$/, '');
        changed = true;
      }
      break;
    }
  }

  return changed;
}
