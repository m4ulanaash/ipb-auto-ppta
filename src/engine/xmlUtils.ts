export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function parseXml(xmlText: string): Document {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, 'application/xml');
  const parserError = doc.getElementsByTagName('parsererror');
  if (parserError.length > 0) {
    throw new Error(`XML parse error: ${parserError[0].textContent || 'Invalid XML'}`);
  }
  return doc;
}

export function serializeXml(doc: Document): string {
  const serializer = new XMLSerializer();
  return serializer.serializeToString(doc);
}

export function getWAttr(el: Element | null | undefined, localName: string): string | null {
  if (!el) return null;
  return (
    el.getAttributeNS(W_NS, localName) ||
    el.getAttribute(`w:${localName}`) ||
    el.getAttribute(localName) ||
    null
  );
}

export function setWAttr(el: Element, localName: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${localName}`, value);
}

export function removeWAttr(el: Element, localName: string): void {
  el.removeAttributeNS(W_NS, localName);
  el.removeAttribute(`w:${localName}`);
  el.removeAttribute(localName);
}

export function getDirectChildByLocalName(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1) {
      const el = node as Element;
      if (el.localName === localName || el.tagName === `w:${localName}`) {
        return el;
      }
    }
  }
  return null;
}

export function getOrCreateWChild(
  doc: Document,
  parent: Element,
  localName: string,
  insertFirst = false,
): Element {
  const existing = getDirectChildByLocalName(parent, localName);
  if (existing) return existing;
  const created = doc.createElementNS(W_NS, `w:${localName}`);
  if (insertFirst && parent.firstChild) {
    parent.insertBefore(created, parent.firstChild);
  } else {
    parent.appendChild(created);
  }
  return created;
}

export function getElementsByWName(root: Document | Element, localName: string): Element[] {
  const byNs = root.getElementsByTagNameNS(W_NS, localName);
  if (byNs.length > 0) return Array.from(byNs);
  return Array.from(root.getElementsByTagName(`w:${localName}`));
}

export function getParagraphText(p: Element): string {
  const texts = getElementsByWName(p, 't');
  let out = '';
  for (const t of texts) {
    // Skip <w:t> inside nested floating textboxes (<w:txbxContent>) or VML <mc:Fallback>
    // so outer paragraphs (e.g. cover title or chapter heading) don't absorb stray textbox text.
    let curr: Node | null = t.parentNode;
    let insideNestedBox = false;
    while (curr && curr !== p) {
      if (curr.nodeType === 1) {
        const tag = (curr as Element).localName;
        if (tag === 'txbxContent' || tag === 'Fallback' || tag === 'pict' || tag === 'drawing') {
          insideNestedBox = true;
          break;
        }
      }
      curr = curr.parentNode;
    }
    if (!insideNestedBox) {
      out += t.textContent || '';
    }
  }
  return out;
}

export function isInsideTable(el: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr) {
    if (curr.nodeType === 1) {
      const tag = (curr as Element).localName;
      if (tag === 'tc' || tag === 'tbl') return true;
    }
    curr = curr.parentNode;
  }
  return false;
}

/**
 * Returns true if the element is inside a Word Shape / DrawingML / VML textbox
 * (<w:txbxContent> or <v:textbox>), such as flowcharts, diagrams, or floating cover frames.
 */
export function isInsideTextbox(el: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr) {
    if (curr.nodeType === 1) {
      const tag = (curr as Element).localName;
      if (tag === 'txbxContent' || tag === 'textbox') return true;
    }
    curr = curr.parentNode;
  }
  return false;
}

/**
 * Returns true if the element sits inside a nested textbox, drawing, VML pict, or mc:Fallback
 * relative to an ancestor paragraph (stopAt).
 */
export function isInsideNestedBox(el: Element, stopAt?: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr && curr !== stopAt) {
    if (curr.nodeType === 1) {
      const tag = (curr as Element).localName;
      if (
        tag === 'txbxContent' ||
        tag === 'textbox' ||
        tag === 'Fallback' ||
        tag === 'pict' ||
        tag === 'drawing'
      ) {
        return true;
      }
    }
    curr = curr.parentNode;
  }
  return false;
}

/**
 * Returns true if the element is inside a native Word OMML math equation (<m:oMath> / <m:oMathPara>).
 */
export function isInsideMath(el: Element, stopAt?: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr && curr !== stopAt) {
    if (curr.nodeType === 1) {
      const tag = (curr as Element).localName;
      if (tag === 'oMath' || tag === 'oMathPara') return true;
    }
    curr = curr.parentNode;
  }
  return false;
}

/**
 * Returns true if a paragraph contains any native Word OMML equation (<m:oMath> / <m:oMathPara>).
 */
export function hasMathElement(p: Element): boolean {
  const all = p.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const tag = all[i].localName;
    if (tag === 'oMath' || tag === 'oMathPara') return true;
  }
  return false;
}

/**
 * Returns true if a paragraph is a display equation block (contains <m:oMathPara>, or contains
 * <m:oMath> with no body prose other than an optional equation number like "(1)" or "(2.3)").
 */
export function isDisplayMathParagraph(p: Element, trimmedNonMathText: string): boolean {
  const all = p.getElementsByTagName('*');
  let hasOMath = false;
  for (let i = 0; i < all.length; i++) {
    const tag = all[i].localName;
    if (tag === 'oMathPara') return true;
    if (tag === 'oMath') hasOMath = true;
  }
  if (!hasOMath) return false;
  return (
    trimmedNonMathText === '' ||
    /^[\(\[]?\d+(?:\.\d+)*[a-z]?[\)\]]?$/i.test(trimmedNonMathText)
  );
}

/**
 * Returns true if the element is inside a Word <w:fldSimple> field (e.g. Zotero/Mendeley/Citation/REF).
 */
export function isInsideSimpleField(el: Element, stopAt?: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr && curr !== stopAt) {
    if (curr.nodeType === 1 && (curr as Element).localName === 'fldSimple') {
      return true;
    }
    curr = curr.parentNode;
  }
  return false;
}

export function isListParagraph(p: Element): boolean {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (!pPr) return false;
  return Boolean(getDirectChildByLocalName(pPr, 'numPr'));
}

export function getParagraphNumberingLevel(p: Element): number | null {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (!pPr) return null;
  const numPr = getDirectChildByLocalName(pPr, 'numPr');
  if (!numPr) return null;
  const ilvl = getDirectChildByLocalName(numPr, 'ilvl');
  const val = getWAttr(ilvl, 'val');
  if (val === null || val === '') return 0;
  const num = Number(val);
  return Number.isNaN(num) ? null : num;
}

export function isLevel3Subheading(p: Element, styleId: string, trimmed: string): boolean {
  // 1. Explicit literal numbering always wins
  if (/^\d+\.\d+\.\d+\.?(?:\s|$)/.test(trimmed)) return true;
  if (/^\d+\.\d+\.?(?:\s|$)/.test(trimmed)) return false;

  // 2. When Word auto-numbering (<w:numPr><w:ilvl>) is present, trust its hierarchy level
  //    (ilvl=1 is Level 2 Subbab like "1.1", ilvl>=2 is Level 3 Sub-subbab like "1.1.1")
  //    even if a PDF converter mapped Subbab "1.1" to style "Heading3"!
  const ilvl = getParagraphNumberingLevel(p);
  if (ilvl !== null) return ilvl >= 2;

  // 3. Fallback to paragraph style name when no <w:numPr> is present
  const lower = styleId.toLowerCase().replace(/\s+/g, '');
  if (
    lower.includes('heading3') ||
    lower === '3' ||
    lower === 'judul3' ||
    lower.includes('sub-subbab') ||
    lower.includes('subsubbab')
  ) {
    return true;
  }
  return false;
}

export function getParagraphStyleId(p: Element): string {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (!pPr) return '';
  const pStyle = getDirectChildByLocalName(pPr, 'pStyle');
  return getWAttr(pStyle, 'val') || '';
}

// Heading classification helpers for PPTA IPB
const FRONT_BACK_HEADING_REGEX =
  /^(ABSTRAK|ABSTRACT|RINGKASAN|SUMMARY|SOROTAN|HIGHLIGHTS|ABSTRAK\s+GRAFIS|GRAPHICAL\s+ABSTRACT|RINGKASAN\s+VISUAL|GRAPHICAL\s+SUMMARY|PRAKATA|KATA\s+PENGANTAR|PREFACE|FOREWORD|DAFTAR\s+ISI|TABLE\s+OF\s+CONTENTS|DAFTAR\s+TABEL|LIST\s+OF\s+TABLES|DAFTAR\s+GAMBAR|LIST\s+OF\s+FIGURES|DAFTAR\s+LAMPIRAN|LIST\s+OF\s+APPENDICES|DAFTAR\s+PUSTAKA|REFERENCES|LAMPIRAN|APPENDICES|RIWAYAT\s+HIDUP|BIOGRAPHY|LEMBAR\s+PENGESAHAN|HALAMAN\s+PENGESAHAN|PERNYATAAN\s+MENGENAI.*|DECLARATION\s+ON\b.*)$/i;

const CHAPTER_HEADING_REGEX =
  /^(?:(?:BAB|CHAPTER)\s+)?([IVX]{1,4})[\.\s]+(PENDAHULUAN|INTRODUCTION|TINJAUAN\s+PUSTAKA|LITERATURE\s+REVIEW|KERANGKA\s+PEMIKIRAN|METODE(?:\s+PENELITIAN|\s+KAJIAN)?|METHODS?|METODOLOGI(?:\s+PENELITIAN)?|METHODOLOGY|KOLEKSI\s+DATA|KEADAAN\s+UMUM.*|HASIL\s+DAN\s+PEMBAHASAN|RESULTS?\s+AND\s+DISCUSSION.*|PEMBAHASAN(?:\s+UMUM)?|GENERAL\s+DISCUSSION|SIMPULAN(?:\s+UMUM)?\s+DAN\s+SARAN|KESIMPULAN\s+DAN\s+SARAN|SIMPULAN|KESIMPULAN|(?:GENERAL\s+)?CONCLUSIONS?.*|JADWAL\s+KEGIATAN|RESEARCH\s+SCHEDULE|DESKRIPSI\s+.*|(?:SOFTWARE|PHYSICAL\s+PROTOTYPE|DESIGN|BUSINESS\s+PLAN|POLICY\s+BRIEF|MULTIMEDIA\s+PRODUCT|CASE)\s+DESCRIPTION.*|JUDUL\s+TOPIK.*|TOPIC\s+TITLE.*)$/i;

const BARE_CHAPTER_TITLE_REGEX =
  /^(PENDAHULUAN|INTRODUCTION|TINJAUAN\s+PUSTAKA|LITERATURE\s+REVIEW|KERANGKA\s+PEMIKIRAN|METODE(?:\s+PENELITIAN|\s+KAJIAN)?|METHODS?|METODOLOGI(?:\s+PENELITIAN)?|METHODOLOGY|KOLEKSI\s+DATA|HASIL\s+DAN\s+PEMBAHASAN|RESULTS?\s+AND\s+DISCUSSION|PEMBAHASAN\s+UMUM|GENERAL\s+DISCUSSION|SIMPULAN\s+DAN\s+SARAN|KESIMPULAN\s+DAN\s+SARAN|SIMPULAN\s+UMUM|GENERAL\s+CONCLUSIONS?|JADWAL\s+KEGIATAN)$/i;

const BARE_CHAPTER_REGEX =
  /^(?:BAB|CHAPTER)\s+[IVX0-9]+\s*$/i;

const SUBHEADING_KEYWORDS_REGEX =
  /^(Latar\s+Belakang|Rumusan\s+Masalah|Perumusan\s+Masalah|Tujuan(?:\s+Penelitian)?|Manfaat(?:\s+Penelitian)?|Ruang\s+Lingkup|Hipotesis|Waktu\s+dan\s+Tempat|Bahan\s+dan\s+Alat|Alat\s+dan\s+Bahan|Prosedur\s+Penelitian|Tahapan\s+Penelitian|Rancangan\s+Penelitian|Analisis\s+Data|Pengolahan\s+Data|Simpulan|Kesimpulan|Saran)$/i;

const NUMBERED_SUBHEADING_REGEX = /^(\d+\.\d+(?:\.\d+){0,2})[\.\:]?\s+\S.{1,95}$/;

const CAPTION_REGEX = /^(Tabel|Gambar)\s+\d+([\.\:]|\s+)/i;

export type ParagraphRole =
  | 'empty'
  | 'front_back_heading'
  | 'chapter_heading'
  | 'subheading'
  | 'caption_table'
  | 'caption_figure'
  | 'bibliography'
  | 'cover_meta'
  | 'body';

export function classifyParagraph(
  text: string,
  styleId: string,
  inBibliography: boolean,
  _indexFromStart: number,
  seenFirstMajorHeading: boolean,
): ParagraphRole {
  const trimmed = text.trim();
  if (!trimmed) return 'empty';

  if (FRONT_BACK_HEADING_REGEX.test(trimmed)) {
    return 'front_back_heading';
  }

  if (CHAPTER_HEADING_REGEX.test(trimmed) || BARE_CHAPTER_REGEX.test(trimmed)) {
    return 'chapter_heading';
  }

  if (inBibliography) {
    return 'bibliography';
  }

  if (CAPTION_REGEX.test(trimmed) && trimmed.length < 220) {
    return /^Tabel\s+/i.test(trimmed) ? 'caption_table' : 'caption_figure';
  }

  // Cover / front-page metadata before the first real major heading (regardless of empty spacer paragraphs!)
  if (!seenFirstMajorHeading && trimmed.length < 240) {
    return 'cover_meta';
  }

  const lowerStyle = styleId.toLowerCase().replace(/\s+/g, '');
  if (lowerStyle === 'judul4' && /^(?:Tabel|Table)\s+\d+/i.test(trimmed)) {
    return 'caption_table';
  }
  if (lowerStyle === 'judul6' && /^(?:Gambar|Figure)\s+\d+/i.test(trimmed)) {
    return 'caption_figure';
  }
  const isExplicitSubStyle =
    lowerStyle.includes('heading2') ||
    lowerStyle.includes('heading3') ||
    lowerStyle === 'judul2' ||
    lowerStyle === 'judul3' ||
    lowerStyle.includes('judulsubbab') ||
    lowerStyle.includes('judulsub-subbab');

  if (
    !isExplicitSubStyle &&
    (lowerStyle.includes('heading1') ||
      lowerStyle === '1' ||
      lowerStyle === 'judul1' ||
      lowerStyle === 'judullevel1' ||
      (BARE_CHAPTER_TITLE_REGEX.test(trimmed) && trimmed === trimmed.toUpperCase()))
  ) {
    return 'chapter_heading';
  }
  if (
    isExplicitSubStyle ||
    SUBHEADING_KEYWORDS_REGEX.test(trimmed) ||
    (NUMBERED_SUBHEADING_REGEX.test(trimmed) && !/[;!?]$/.test(trimmed))
  ) {
    return 'subheading';
  }

  return 'body';
}

export function normalizeChapterTitleToPpta(text: string): string {
  const trimmed = text.trim();
  const match = trimmed.match(/^(?:BAB\s+)?([IVX]{1,4})[\.\s]+(.+)$/i);
  if (match) {
    return `${match[1].toUpperCase()} ${match[2].trim().toUpperCase()}`;
  }
  return trimmed.toUpperCase();
}
