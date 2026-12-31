import {
  ReferenceEntry,
  ReferenceType,
  abbreviatePublisherSupplement9,
} from './pptaRules';

interface CrossrefAuthor {
  family?: string;
  given?: string;
  name?: string;
}

interface CrossrefWork {
  DOI?: string;
  type?: string;
  title?: string[];
  author?: CrossrefAuthor[];
  'container-title'?: string[];
  publisher?: string;
  'publisher-location'?: string;
  volume?: string;
  issue?: string;
  page?: string;
  issued?: { 'date-parts'?: number[][] };
  published?: { 'date-parts'?: number[][] };
  URL?: string;
}

function formatCrossrefAuthorsToCse(authors?: CrossrefAuthor[]): string {
  if (!authors || authors.length === 0) return '';
  const mapped = authors
    .map((a) => {
      if (a.name) return a.name.trim();
      const family = (a.family || '').trim();
      const initials = (a.given || '')
        .replace(/\./g, ' ')
        .split(/[\s-]+/)
        .filter(Boolean)
        .map((part) => part[0]?.toUpperCase() || '')
        .join('');
      if (family && initials) return `${family} ${initials}`;
      return family || initials || '';
    })
    .filter(Boolean);
  if (mapped.length === 0) return '';
  if (mapped.length > 5) {
    return `${mapped.slice(0, 5).join(', ')}, et al.`;
  }
  return mapped.join(', ');
}

function mapCrossrefType(rawType?: string): ReferenceType {
  const t = (rawType || '').toLowerCase();
  if (t.includes('book') || t.includes('monograph')) return 'book';
  if (t.includes('proceedings') || t.includes('conference')) return 'proceeding';
  if (t.includes('dissertation') || t.includes('thesis')) return 'thesis';
  if (t.includes('journal') || t.includes('article')) return 'journal';
  return 'journal';
}

function mapCrossrefWorkToReference(work: CrossrefWork, idx = 0): ReferenceEntry {
  const type = mapCrossrefType(work.type);
  const yearNum =
    work.issued?.['date-parts']?.[0]?.[0] ||
    work.published?.['date-parts']?.[0]?.[0] ||
    new Date().getFullYear();

  const rawTitle = (work.title?.[0] || 'Tanpa Judul')
    .replace(/<[^>]+>/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  const rawSource =
    type === 'book'
      ? work.publisher || work['container-title']?.[0] || ''
      : work['container-title']?.[0] || work.publisher || '';

  return {
    id: `cr-${Date.now()}-${idx}`,
    type,
    authors: formatCrossrefAuthorsToCse(work.author),
    year: String(yearNum),
    title: rawTitle,
    source: type === 'book' ? abbreviatePublisherSupplement9(rawSource) : rawSource,
    city: work['publisher-location'] || undefined,
    volume: work.volume || undefined,
    issue: work.issue || undefined,
    pages: work.page || undefined,
    doiOrUrl: work.DOI || work.URL || undefined,
  };
}

const CROSSREF_TIMEOUT_MS = 12_000;

async function fetchWithTimeout(url: string, timeoutMs = CROSSREF_TIMEOUT_MS): Promise<Response> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { signal: controller.signal });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      throw new Error('Permintaan ke Crossref melebihi batas waktu (12 detik). Periksa koneksi internet Anda lalu coba lagi.');
    }
    throw new Error('Gagal terhubung ke layanan Crossref. Periksa koneksi internet Anda.');
  } finally {
    clearTimeout(timer);
  }
}

/**
 * Fetches exact bibliographic metadata from Crossref API by DOI (free, CORS-enabled, no key required).
 */
export async function fetchReferenceByDoi(rawDoi: string): Promise<ReferenceEntry> {
  const cleanDoi = rawDoi
    .trim()
    .replace(/^https?:\/\/(dx\.)?doi\.org\//i, '')
    .replace(/^doi:\s*/i, '');
  if (!cleanDoi || !cleanDoi.includes('/')) {
    throw new Error('Format DOI tidak valid. Contoh: 10.1038/s41586-020-2649-2');
  }
  const url = `https://api.crossref.org/works/${encodeURIComponent(cleanDoi)}`;
  const resp = await fetchWithTimeout(url);
  if (!resp.ok) {
    throw new Error(`DOI tidak ditemukan di Crossref (HTTP ${resp.status}).`);
  }
  const json = await resp.json();
  if (!json?.message) {
    throw new Error('Data Crossref kosong untuk DOI ini.');
  }
  return mapCrossrefWorkToReference(json.message as CrossrefWork, 0);
}

/**
 * Searches Crossref API by paper title / keywords and returns top 5 CSE-formatted candidates.
 */
export async function searchReferencesByQuery(query: string): Promise<ReferenceEntry[]> {
  const q = query.trim();
  if (q.length < 3) {
    throw new Error('Masukkan minimal 3 karakter judul atau kata kunci artikel.');
  }
  // If user pasted a DOI directly in the search box, fetch exact DOI first!
  if (/^(https?:\/\/(dx\.)?doi\.org\/|doi:\s*)?10\.\d{4,9}\/\S+$/i.test(q)) {
    const single = await fetchReferenceByDoi(q);
    return [single];
  }

  const url = `https://api.crossref.org/works?query=${encodeURIComponent(q)}&rows=5`;
  const resp = await fetchWithTimeout(url);
  if (!resp.ok) {
    throw new Error(`Pencarian Crossref gagal (HTTP ${resp.status}).`);
  }
  const json = await resp.json();
  const items: CrossrefWork[] = json?.message?.items || [];
  return items.map((item, i) => mapCrossrefWorkToReference(item, i));
}
