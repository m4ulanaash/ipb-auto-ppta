/**
 * Full Local KBBI Edisi VI (v6.1.0) Spellchecker & Indonesian Morphological Stemmer
 * - Lazy-loads 118,512 sanitized single-word KBBI VI lemmas from /data/kbbi-v6-lema.txt (~343 KB gzip)
 * - Zero external API / CORS issues, 100% local in browser, O(1) lookup
 * - Prioritizes PPTA IPB 2026 Bab IV (Tabel 21-22) standard forms over non-standard variants
 * - Fast Damerau-Levenshtein fuzzy suggestion engine (<2 ms per word)
 */

export interface KbbiDictionary {
  version: string;
  count: number;
  words: Set<string>;
  byPrefix2: Map<string, string[]>;
  byFirst: Map<string, string[]>;
}

export interface KbbiWordFinding {
  word: string;
  normalized: string;
  occurrences: number;
  kind: 'nonstandard' | 'unknown';
  note: string;
  suggestions: string[];
  kbbiKemdikbudUrl: string;
  kbbiWebUrl: string;
}

export interface KbbiCheckSummary {
  totalWordsChecked: number;
  validWordsCount: number;
  findings: KbbiWordFinding[];
}

/**
 * Single-word non-standard -> standard map aligned with PPTA IPB 2026 Bab IV (Tabel 21-22).
 * Checked BEFORE morphological stemming so non-standard assimilated forms (e.g. "mempengaruhi")
 * are always flagged even though their root ("pengaruh") exists in KBBI.
 */
export const PPTA_NONSTANDARD_WORD_MAP: Record<string, string> = {
  analisa: 'analisis',
  resiko: 'risiko',
  aktifitas: 'aktivitas',
  praktek: 'praktik',
  sistim: 'sistem',
  tehnik: 'teknik',
  kwantitas: 'kuantitas',
  kwalitas: 'kualitas',
  metoda: 'metode',
  sekedar: 'sekadar',
  merubah: 'mengubah',
  merobah: 'mengubah',
  standart: 'standar',
  obyek: 'objek',
  subyek: 'subjek',
  nafas: 'napas',
  negatip: 'negatif',
  aktip: 'aktif',
  propinsi: 'provinsi',
  miliyar: 'miliar',
  milyar: 'miliar',
  triliyun: 'triliun',
  trilyun: 'triliun',
  kementrian: 'kementerian',
  jadual: 'jadwal',
  sintesa: 'sintesis',
  hidrolisa: 'hidrolisis',
  komplex: 'kompleks',
  komplek: 'kompleks',
  taxonomi: 'taksonomi',
  ksilem: 'xilem',
  silem: 'xilem',
  sorghum: 'sorgum',
  khromatographi: 'kromatografi',
  morphologi: 'morfologi',
  morpologi: 'morfologi',
  amuba: 'ameba',
  atmosfir: 'atmosfer',
  atmosfera: 'atmosfer',
  varitas: 'varietas',
  automatis: 'otomatis',
  mikroba: 'mikrob',
  mikrobia: 'mikrob',
  mikrobe: 'mikrob',
  standarisasi: 'standardisasi',
  hipotesa: 'hipotesis',
  diagnosa: 'diagnosis',
  nasehat: 'nasihat',
  budidaya: 'budi daya',
  tandatangan: 'tanda tangan',
  sumberdaya: 'sumber daya',
  tanggungjawab: 'tanggung jawab',
  terimakasih: 'terima kasih',
  kerjasama: 'kerja sama',
  didalam: 'di dalam',
  diantaranya: 'di antaranya',
  kedalam: 'ke dalam',
  dimana: 'di mana',
  mengkarantinakan: 'mengarantinakan',
  mengkilap: 'mengilap',
  mengkelola: 'mengelola',
  mengkolonisasi: 'mengolonisasi',
  mengkombinasikan: 'mengombinasikan',
  mengkonsumsi: 'mengonsumsi',
  mengkoreksi: 'mengoreksi',
  memperinci: 'memerinci',
  mempengaruhi: 'memengaruhi',
  mempublikasikan: 'memublikasikan',
  mensikapi: 'menyikapi',
  mensintesis: 'menyintesis',
  mensukseskan: 'menyukseskan',
  mensucikan: 'menyucikan',
  mensosialisasikan: 'menyosialisasikan',
  mentaati: 'menaati',
  menterjemahkan: 'menerjemahkan',
  mentoleransi: 'menoleransi',
  mensahkan: 'mengesahkan',
  menyolok: 'mencolok',
  menyuci: 'mencuci',
};

const ACADEMIC_ALLOWLIST = new Set([
  'et', 'al', 'sp', 'spp', 'var', 'subsp', 'cv', 'hlm', 'vol', 'no', 'ed', 'supl',
  'dr', 'prof', 'ir', 'drs', 'dra', 'apt', 'drh', 'drg', 'nip', 'nim', 'rp',
  'cm', 'mm', 'km', 'nm', 'um', 'kg', 'mg', 'ug', 'ml', 'dl', 'hz', 'khz', 'mhz', 'ghz',
  'pa', 'kpa', 'mpa', 'gpa', 'mol', 'mmol', 'kj', 'mj', 'kcal', 'mv', 'kv', 'mw', 'kw',
  'kn', 'db', 'rpm', 'dpi', 'ppi', 'ha', 'ton', 'jam', 'detik', 'menit', 'ph', 'ec', 'doi',
]);

let cachedDict: KbbiDictionary | null = null;
let loadingPromise: Promise<KbbiDictionary> | null = null;

export function buildKbbiDictionaryFromText(rawText: string): KbbiDictionary {
  const words = new Set<string>();
  const byPrefix2 = new Map<string, string[]>();
  const byFirst = new Map<string, string[]>();

  const lines = rawText.split(/\r?\n/);
  for (let i = 0; i < lines.length; i++) {
    const w = lines[i].trim().toLowerCase();
    if (w.length < 2) continue;
    words.add(w);
    const p2 = w.slice(0, 2);
    let bucket2 = byPrefix2.get(p2);
    if (!bucket2) {
      bucket2 = [];
      byPrefix2.set(p2, bucket2);
    }
    bucket2.push(w);

    const f1 = w[0];
    let bucket1 = byFirst.get(f1);
    if (!bucket1) {
      bucket1 = [];
      byFirst.set(f1, bucket1);
    }
    bucket1.push(w);
  }

  return {
    version: 'KBBI VI (v6.1.0)',
    count: words.size,
    words,
    byPrefix2,
    byFirst,
  };
}

/**
 * Lazy-loads the full local KBBI VI lemma dictionary once per browser session.
 */
export async function loadKbbiDictionary(): Promise<KbbiDictionary> {
  if (cachedDict) return cachedDict;
  if (!loadingPromise) {
    loadingPromise = fetch('/data/kbbi-v6-lema.txt')
      .then((res) => {
        if (!res.ok) {
          throw new Error(`Gagal memuat kamus KBBI lokal (HTTP ${res.status}).`);
        }
        return res.text();
      })
      .then((txt) => {
        cachedDict = buildKbbiDictionaryFromText(txt);
        return cachedDict;
      })
      .catch((err) => {
        loadingPromise = null;
        throw err;
      });
  }
  return loadingPromise;
}

/**
 * Strips Indonesian clitics, suffixes, & prefixes (including K-P-S-T assimilation)
 * to verify whether an inflected/derived Indonesian word has a valid KBBI VI root.
 */
function hasValidIndonesianStem(word: string, dict: Set<string>): boolean {
  if (dict.has(word)) return true;

  // 1. Strip particles (-lah, -kah, -tah, -pun) and possessive clitics (-nya, -ku, -mu)
  const cliticVariants: string[] = [word];
  const particleStripped = word.replace(/(?:lah|kah|tah|pun)$/, '');
  if (particleStripped !== word && particleStripped.length >= 3) {
    if (dict.has(particleStripped)) return true;
    cliticVariants.push(particleStripped);
  }
  for (const base of [...cliticVariants]) {
    const possStripped = base.replace(/(?:nya|ku|mu)$/, '');
    if (possStripped !== base && possStripped.length >= 3) {
      if (dict.has(possStripped)) return true;
      cliticVariants.push(possStripped);
    }
  }

  // 2. Collect suffix-stripped candidates (-kan, -an, -i)
  const stemCandidates = new Set<string>(cliticVariants);
  for (const v of cliticVariants) {
    for (const suf of ['kan', 'an', 'i']) {
      if (v.endsWith(suf) && v.length - suf.length >= 3) {
        const s = v.slice(0, -suf.length);
        if (dict.has(s)) return true;
        stemCandidates.add(s);
      }
    }
  }

  // 3. Check standard prefixes & K-P-S-T assimilation on every candidate
  for (const cand of stemCandidates) {
    if (cand.length < 4) continue;

    // Simple prefixes
    for (const pre of ['di', 'ke', 'se', 'ter', 'ber', 'per', 'be', 'pe', 'me', 'bel', 'pel']) {
      if (cand.startsWith(pre) && cand.length - pre.length >= 3) {
        const rest = cand.slice(pre.length);
        if (dict.has(rest)) return true;
        // Double prefix: diper-, keter-, keber-, memper-, berke-
        if (pre === 'di' || pre === 'ke' || pre === 'ter' || pre === 'ber') {
          for (const inner of ['per', 'ber', 'ter', 'ke']) {
            if (rest.startsWith(inner) && rest.length - inner.length >= 3) {
              if (dict.has(rest.slice(inner.length))) return true;
            }
          }
        }
      }
    }

    // meN- / peN- assimilation
    if (/^(?:meng|peng)/.test(cand) && cand.length >= 6) {
      const rest = cand.slice(4);
      if (dict.has(rest) || dict.has(`k${rest}`)) return true;
      if (cand.startsWith('menge') || cand.startsWith('penge')) {
        const r1 = cand.slice(5);
        if (r1.length >= 2 && dict.has(r1)) return true;
      }
    }
    if (/^(?:meny|peny)/.test(cand) && cand.length >= 6) {
      const rest = cand.slice(4);
      if (dict.has(`s${rest}`)) return true;
    }
    if (/^(?:mem|pem)/.test(cand) && cand.length >= 5) {
      const rest = cand.slice(3);
      if (dict.has(rest) || dict.has(`p${rest}`)) return true;
      if (rest.startsWith('per') && rest.length >= 6 && dict.has(rest.slice(3))) return true;
    }
    if (/^(?:men|pen)/.test(cand) && cand.length >= 5) {
      const rest = cand.slice(3);
      if (dict.has(rest) || dict.has(`t${rest}`)) return true;
    }
  }

  return false;
}

export function isValidKbbiWord(rawWord: string, dict: KbbiDictionary): boolean {
  const low = rawWord.toLowerCase();
  if (PPTA_NONSTANDARD_WORD_MAP[low]) return false;
  if (ACADEMIC_ALLOWLIST.has(low)) return true;
  if (dict.words.has(low)) return true;

  // Handle hyphenated Indonesian words (reduplication & productive prefixes)
  if (low.includes('-')) {
    const parts = low.split('-').filter(Boolean);
    if (parts.length === 2) {
      const [p1, p2] = parts;
      // Productive prefixes: se-, ke-, non-, pra-, pasca-, antar-, multi-, semi-, sub-, anti-
      if (/^(?:se|ke|non|pra|pasca|antar|multi|semi|sub|anti|ekstra|intra|inter|ultra|bio|agro|eko)$/.test(p1)) {
        if (/^\d+$/.test(p2) || hasValidIndonesianStem(p2, dict.words)) return true;
      }
      // Suffix -an on year/number (2000-an)
      if (/^\d+$/.test(p1) && p2 === 'an') return true;
      // Reduplication (e.g. kata-kata, sebaik-baiknya, terus-menerus, bahan-bahan)
      if (hasValidIndonesianStem(p1, dict.words) && hasValidIndonesianStem(p2, dict.words)) {
        return true;
      }
    }
  }

  return hasValidIndonesianStem(low, dict.words);
}

/**
 * Optimal String Alignment (Damerau-Levenshtein) distance capped at maxDist for fast typo suggestions.
 */
function damerauLevenshtein(a: string, b: string, maxDist = 2): number {
  const la = a.length;
  const lb = b.length;
  if (Math.abs(la - lb) > maxDist) return maxDist + 1;

  const dp: number[][] = Array.from({ length: la + 1 }, () => new Array(lb + 1).fill(0));
  for (let i = 0; i <= la; i++) dp[i][0] = i;
  for (let j = 0; j <= lb; j++) dp[0][j] = j;

  for (let i = 1; i <= la; i++) {
    let rowMin = maxDist + 1;
    for (let j = 1; j <= lb; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      let val = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
        val = Math.min(val, dp[i - 2][j - 2] + 1);
      }
      dp[i][j] = val;
      if (val < rowMin) rowMin = val;
    }
    if (rowMin > maxDist) return maxDist + 1;
  }
  return dp[la][lb];
}

export function suggestKbbiCorrections(
  rawWord: string,
  dict: KbbiDictionary,
  limit = 4,
): string[] {
  const low = rawWord.toLowerCase();
  if (PPTA_NONSTANDARD_WORD_MAP[low]) {
    return [PPTA_NONSTANDARD_WORD_MAP[low]];
  }
  if (low.length < 3) return [];

  const maxDist = low.length <= 4 ? 1 : 2;
  const candidates: { word: string; dist: number }[] = [];
  const seen = new Set<string>();

  // Search primary 2-letter prefix + swapped first 2 letters first (ultra-fast)
  const prefixes = [low.slice(0, 2), `${low[1]}${low[0]}`];
  for (const p2 of prefixes) {
    const list = dict.byPrefix2.get(p2);
    if (!list) continue;
    for (const w of list) {
      if (seen.has(w) || Math.abs(w.length - low.length) > maxDist) continue;
      seen.add(w);
      const d = damerauLevenshtein(low, w, maxDist);
      if (d <= maxDist) candidates.push({ word: w, dist: d });
    }
  }

  // Fallback to same first letter if < limit matches found
  if (candidates.length < limit) {
    const list1 = dict.byFirst.get(low[0]) || [];
    for (const w of list1) {
      if (seen.has(w) || Math.abs(w.length - low.length) > maxDist) continue;
      seen.add(w);
      const d = damerauLevenshtein(low, w, maxDist);
      if (d <= maxDist) candidates.push({ word: w, dist: d });
      if (candidates.length >= 24) break;
    }
  }

  return candidates
    .sort((a, b) => a.dist - b.dist || Math.abs(a.word.length - low.length) - Math.abs(b.word.length - low.length))
    .slice(0, limit)
    .map((c) => c.word);
}

/**
 * Checks a full Indonesian text paragraph/document against the 118,512-word KBBI VI dictionary.
 */
export function checkTextWithKbbi(text: string, dict: KbbiDictionary): KbbiCheckSummary {
  // Strip URLs, emails, and DOIs before tokenizing
  const cleaned = text
    .replace(/https?:\/\/\S+/gi, ' ')
    .replace(/\bdoi:\S+/gi, ' ')
    .replace(/\b[\w.+-]+@[\w.-]+\.[a-z]{2,}\b/gi, ' ');

  const tokenRe = /[A-Za-zÀ-ÿ]+(?:-[A-Za-zÀ-ÿ]+)*/g;
  const findingMap = new Map<string, KbbiWordFinding>();
  let totalWordsChecked = 0;
  let validWordsCount = 0;

  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(cleaned)) !== null) {
    const token = m[0];
    const startIdx = m.index;
    if (token.length < 3) continue;

    // Skip ALL-CAPS acronyms (IPB, PPTA, ANOVA, SPAD, NFT, POC, SNI)
    if (token === token.toUpperCase() && /[A-Z]/.test(token)) continue;

    // Detect if token is mid-sentence capitalized proper noun (e.g. "Bogor", "Suryani", "Indonesia")
    const beforeSlice = cleaned.slice(Math.max(0, startIdx - 4), startIdx);
    const isSentenceStart =
      startIdx === 0 || /(?:[.!?\n:]\s*|["“(\[])$/.test(beforeSlice);
    const isCapitalized = token[0] === token[0].toUpperCase() && token[0] !== token[0].toLowerCase();
    if (isCapitalized && !isSentenceStart && !PPTA_NONSTANDARD_WORD_MAP[token.toLowerCase()]) {
      continue;
    }

    totalWordsChecked++;
    const low = token.toLowerCase();

    if (PPTA_NONSTANDARD_WORD_MAP[low]) {
      const existing = findingMap.get(low);
      if (existing) {
        existing.occurrences++;
      } else {
        const std = PPTA_NONSTANDARD_WORD_MAP[low];
        findingMap.set(low, {
          word: token,
          normalized: low,
          occurrences: 1,
          kind: 'nonstandard',
          note: `Bentuk tidak baku menurut PPTA 2026 / KBBI VI (gunakan "${std}")`,
          suggestions: [std],
          kbbiKemdikbudUrl: `https://kbbi.kemdikbud.go.id/entri/${encodeURIComponent(std)}`,
          kbbiWebUrl: `https://kbbi.web.id/${encodeURIComponent(std)}`,
        });
      }
      continue;
    }

    if (isValidKbbiWord(low, dict)) {
      validWordsCount++;
      continue;
    }

    const existing = findingMap.get(low);
    if (existing) {
      existing.occurrences++;
    } else {
      findingMap.set(low, {
        word: token,
        normalized: low,
        occurrences: 1,
        kind: 'unknown',
        note: 'Tidak terdaftar di KBBI VI (periksa salah ketik, atau cetak miring jika istilah asing)',
        suggestions: suggestKbbiCorrections(low, dict, 4),
        kbbiKemdikbudUrl: `https://kbbi.kemdikbud.go.id/entri/${encodeURIComponent(low)}`,
        kbbiWebUrl: `https://kbbi.web.id/${encodeURIComponent(low)}`,
      });
    }
  }

  return {
    totalWordsChecked,
    validWordsCount,
    findings: Array.from(findingMap.values()),
  };
}

/**
 * Instant lookup & prefix search inside the full 118,512-lemma local KBBI VI dictionary.
 */
export function lookupWordInKbbi(
  rawQuery: string,
  dict: KbbiDictionary,
): {
  status: 'exact' | 'derived' | 'nonstandard' | 'not_found';
  standardReplacement?: string;
  prefixMatches: string[];
  suggestions: string[];
} {
  const q = rawQuery.trim().toLowerCase();
  if (!q) {
    return { status: 'not_found', prefixMatches: [], suggestions: [] };
  }

  if (PPTA_NONSTANDARD_WORD_MAP[q]) {
    return {
      status: 'nonstandard',
      standardReplacement: PPTA_NONSTANDARD_WORD_MAP[q],
      prefixMatches: [],
      suggestions: [PPTA_NONSTANDARD_WORD_MAP[q]],
    };
  }

  const bucket = q.length >= 2 ? dict.byPrefix2.get(q.slice(0, 2)) || [] : dict.byFirst.get(q[0]) || [];
  const prefixMatches = bucket.filter((w) => w.startsWith(q)).slice(0, 24);

  if (dict.words.has(q)) {
    return { status: 'exact', prefixMatches, suggestions: [] };
  }
  if (isValidKbbiWord(q, dict)) {
    return { status: 'derived', prefixMatches, suggestions: [] };
  }
  return {
    status: 'not_found',
    prefixMatches,
    suggestions: suggestKbbiCorrections(q, dict, 5),
  };
}
