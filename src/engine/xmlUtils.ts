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
  return texts.map((t) => t.textContent || '').join('');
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

export function isListParagraph(p: Element): boolean {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (!pPr) return false;
  return Boolean(getDirectChildByLocalName(pPr, 'numPr'));
}

export function getParagraphStyleId(p: Element): string {
  const pPr = getDirectChildByLocalName(p, 'pPr');
  if (!pPr) return '';
  const pStyle = getDirectChildByLocalName(pPr, 'pStyle');
  return getWAttr(pStyle, 'val') || '';
}

// Heading classification helpers for PPTA IPB
const FRONT_BACK_HEADING_REGEX =
  /^(ABSTRAK|ABSTRACT|RINGKASAN|PRAKATA|KATA\s+PENGANTAR|DAFTAR\s+ISI|DAFTAR\s+TABEL|DAFTAR\s+GAMBAR|DAFTAR\s+LAMPIRAN|DAFTAR\s+PUSTAKA|LAMPIRAN|RIWAYAT\s+HIDUP|LEMBAR\s+PENGESAHAN|HALAMAN\s+PENGESAHAN|PERNYATAAN\s+MENGENAI.*)$/i;

const CHAPTER_HEADING_REGEX =
  /^(?:BAB\s+)?([IVX]{1,4})[\.\s]+(PENDAHULUAN|TINJAUAN\s+PUSTAKA|KERANGKA\s+PEMIKIRAN|METODE(?:\s+PENELITIAN|\s+KAJIAN)?|METODOLOGI(?:\s+PENELITIAN)?|KEADAAN\s+UMUM.*|HASIL\s+DAN\s+PEMBAHASAN|PEMBAHASAN|SIMPULAN\s+DAN\s+SARAN|KESIMPULAN\s+DAN\s+SARAN|SIMPULAN|KESIMPULAN|JADWAL\s+KEGIATAN)$/i;

const BARE_CHAPTER_REGEX =
  /^(BAB\s+[IVX0-9]+)\s*$/i;

const SUBHEADING_KEYWORDS_REGEX =
  /^(Latar\s+Belakang|Rumusan\s+Masalah|Perumusan\s+Masalah|Tujuan(?:\s+Penelitian)?|Manfaat(?:\s+Penelitian)?|Ruang\s+Lingkup|Hipotesis|Waktu\s+dan\s+Tempat|Bahan\s+dan\s+Alat|Alat\s+dan\s+Bahan|Prosedur\s+Penelitian|Tahapan\s+Penelitian|Rancangan\s+Penelitian|Analisis\s+Data|Pengolahan\s+Data|Simpulan|Kesimpulan|Saran)$/i;

const NUMBERED_SUBHEADING_REGEX = /^(\d+\.\d+(?:\.\d+)?)\s+\S.{2,90}$/;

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
  indexFromStart: number,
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

  // Cover / front-page short centered metadata before Abstrak/Pernyataan/Pendahuluan
  if (!seenFirstMajorHeading && indexFromStart < 25 && trimmed.length < 130) {
    return 'cover_meta';
  }

  const lowerStyle = styleId.toLowerCase();
  if (lowerStyle.includes('heading1') || lowerStyle === '1') {
    return 'chapter_heading';
  }
  if (
    lowerStyle.includes('heading2') ||
    lowerStyle.includes('heading3') ||
    SUBHEADING_KEYWORDS_REGEX.test(trimmed) ||
    (NUMBERED_SUBHEADING_REGEX.test(trimmed) && !/[.;!?]$/.test(trimmed))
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
