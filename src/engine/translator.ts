import { type DocumentLanguage, PPTA_SPECS, sortKeywordsAlphabetically } from './pptaRules';

const TRANSLATE_TIMEOUT_MS = 12_000;

async function fetchWithTimeout(url: string, timeoutMs = TRANSLATE_TIMEOUT_MS): Promise<Response> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { signal: controller.signal });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      throw new Error('Permintaan terjemahan melebihi batas waktu (12 detik).');
    }
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

async function translateViaGoogleGtx(
  text: string,
  from: DocumentLanguage,
  to: DocumentLanguage,
): Promise<string> {
  const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=${from}&tl=${to}&dt=t&q=${encodeURIComponent(text)}`;
  const resp = await fetchWithTimeout(url);
  if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
  const json = await resp.json();
  if (!Array.isArray(json) || !Array.isArray(json[0])) {
    throw new Error('Unexpected translate response');
  }
  return json[0].map((chunk: unknown[]) => String(chunk[0] || '')).join('').trim();
}

async function translateViaMyMemory(
  text: string,
  from: DocumentLanguage,
  to: DocumentLanguage,
): Promise<string> {
  // MyMemory prefers chunks <= 450 chars; split by sentences if longer
  const sentences = text.match(/[^.!?]+[.!?]*\s*/g) || [text];
  const chunks: string[] = [];
  let current = '';
  for (const s of sentences) {
    if ((current + s).length > 420 && current.trim()) {
      chunks.push(current.trim());
      current = s;
    } else {
      current += s;
    }
  }
  if (current.trim()) chunks.push(current.trim());

  const translatedParts: string[] = [];
  for (const chunk of chunks) {
    const url = `https://api.mymemory.translated.net/get?q=${encodeURIComponent(chunk)}&langpair=${from}|${to}`;
    const resp = await fetchWithTimeout(url);
    if (!resp.ok) throw new Error(`MyMemory HTTP ${resp.status}`);
    const data = await resp.json();
    const out = data?.responseData?.translatedText;
    if (!out) throw new Error('Empty MyMemory response');
    translatedParts.push(String(out).trim());
  }
  return translatedParts.join(' ').trim();
}

export async function translateText(
  text: string,
  from: DocumentLanguage,
  to: DocumentLanguage,
): Promise<string> {
  const cleaned = text.trim();
  if (!cleaned || from === to) return cleaned;

  try {
    return await translateViaGoogleGtx(cleaned, from, to);
  } catch {
    try {
      return await translateViaMyMemory(cleaned, from, to);
    } catch {
      throw new Error(
        'Layanan terjemahan otomatis sedang tidak dapat diakses atau melebihi batas waktu. Periksa koneksi internet Anda lalu coba lagi.',
      );
    }
  }
}

export async function translateKeywordsAlphabetically(
  keywords: string[],
  from: DocumentLanguage,
  to: DocumentLanguage,
): Promise<string[]> {
  const clean = keywords.map((k) => k.trim()).filter(Boolean);
  if (clean.length === 0) return [];
  // Translate joined with semicolon to preserve phrase boundaries cleanly
  const joined = clean.join(' ; ');
  const translated = await translateText(joined, from, to);
  const split = translated
    .split(/[;,]/)
    .map((k) => k.trim().replace(/\.$/, ''))
    .filter(Boolean);
  return sortKeywordsAlphabetically(split.join(', '));
}

export async function translateAbstractBundle(params: {
  from: DocumentLanguage;
  to: DocumentLanguage;
  title: string;
  abstractText: string;
  keywords: string[];
  highlights: string[];
}): Promise<{
  title: string;
  abstractText: string;
  keywords: string[];
  highlights: string[];
}> {
  const [title, abstractText, keywords, highlightsRaw] = await Promise.all([
    translateText(params.title, params.from, params.to),
    translateText(params.abstractText, params.from, params.to),
    translateKeywordsAlphabetically(params.keywords, params.from, params.to),
    Promise.all(
      params.highlights
        .filter((h) => h.trim())
        .map(async (h) => {
          const t = await translateText(h, params.from, params.to);
          if (t.length <= PPTA_SPECS.limits2026.highlightsMaxCharsPerPoint) return t;
          const cut = t.slice(0, PPTA_SPECS.limits2026.highlightsMaxCharsPerPoint - 1);
          const idx = cut.lastIndexOf(' ');
          return `${(idx > 60 ? cut.slice(0, idx) : cut).replace(/[,;:\s]+$/, '')}.`;
        }),
    ),
  ]);

  return {
    title,
    abstractText,
    keywords,
    highlights: highlightsRaw,
  };
}
