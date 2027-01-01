import { EYD_REPLACEMENTS } from '../pptaChecker';
import { type DocumentLanguage, SUPPLEMENT_9_PUBLISHERS } from '../pptaRules';

/**
 * Shields URLs, DOIs, and email addresses with private-use placeholders so text-level fixes
 * (EYD, Suplemen 4, Citations) can NEVER corrupt links or identifiers.
 */
const PROTECTED_SPAN_RE = /(?:https?:\/\/[^\s)>]+|\bdoi:[^\s)>]+|\b[\w.+-]+@[\w.-]+\.[a-z]{2,}\b)/gi;

export function withProtectedSpans(
  input: string,
  transform: (masked: string) => { text: string; count: number },
): { text: string; count: number } {
  const saved: string[] = [];
  const masked = input.replace(PROTECTED_SPAN_RE, (m) => {
    const idx = saved.length;
    saved.push(m);
    return `\uE000P${idx}\uE001`;
  });
  const res = transform(masked);
  if (saved.length === 0) return res;
  const restored = res.text.replace(/\uE000P(\d+)\uE001/g, (_m, i) => saved[Number(i)] ?? _m);
  return { text: restored, count: res.count };
}

export function normalizeChapterTitle2026(text: string): string {
  const trimmed = text.trim();
  const match = trimmed.match(/^(?:(?:BAB|CHAPTER)\s+)?([IVX]{1,4})[\.\s]+(.+)$/i);
  if (match) {
    return `${match[1].toUpperCase()} ${match[2].trim().toUpperCase()}`;
  }
  return trimmed.toUpperCase();
}

export function autoFixCitationsInText(
  text: string,
  lang: DocumentLanguage = 'id',
): { text: string; count: number } {
  let count = 0;
  let result = text;
  const conj = lang === 'id' ? 'dan' : 'and';

  // 1. Replace "dkk." or "dkk" before year with "et al."
  result = result.replace(/\b([A-Z][A-Za-zÀ-ÿ]+)\s+dkk\.?(?=\s*[,(\s]*(?:19|20)\d{2})/g, (_m, name) => {
    count++;
    return `${name} et al.`;
  });

  // 2. Ensure "et al" followed by year/comma has a period -> "et al."
  result = result.replace(/\bet\s+al(?=\s*[,]?\s*(?:19|20)\d{2})/g, () => {
    count++;
    return 'et al.';
  });

  // 3. Inside parentheses, replace "&" between author names with "dan" / "and"
  result = result.replace(
    /\(([A-Z][A-Za-zÀ-ÿ]+)\s*&\s*([A-Z][A-Za-zÀ-ÿ]+)(,?\s*(?:19|20)\d{2}[a-z]?)\)/g,
    (_m, a1, a2, rest) => {
      count++;
      return `(${a1} ${conj} ${a2}${rest})`;
    },
  );

  // 4. Remove comma between author/et al. and year inside parenthetical citations: (Wijaya, 2024) or (Keraf, 2001: 15)
  result = result.replace(
    /\(([A-Z][A-Za-zÀ-ÿ\s.\-]+?),\s*((?:19|20)\d{2}[a-z]?(?:\s*:\s*\d+(?:[–-]\d+)?)?)\)/g,
    (_m, authors, yearPart) => {
      count++;
      return `(${authors.trim()} ${yearPart})`;
    },
  );

  // 5. Direct quote citation without space around colon (Bab VII §7.1.1): (Wijaya 2024: 15) -> (Wijaya 2024:15)
  result = result.replace(
    /\(([A-Z][A-Za-zÀ-ÿ\s.\-]+?(?:19|20)\d{2}[a-z]?)\s*:\s+(\d+(?:[–-]\d+)?)\)/g,
    (_m, prefix, pages) => {
      count++;
      return `(${prefix.trim()}:${pages})`;
    },
  );

  return { text: result, count };
}

/**
 * Automatically fixes common Supplement 4 errors (SI unit spacing, °C, ke-N, 2000-an, 4-digit dot for ID).
 */
export function autoFixSupplement4InText(
  text: string,
  lang: DocumentLanguage = 'id',
): { text: string; count: number } {
  let count = 0;
  let result = text;

  // 1. Insert space between number and SI unit: 100N -> 100 N, 50Hz -> 50 Hz, 25kg -> 25 kg
  result = result.replace(
    /\b(\d+(?:[.,]\d+)?)(kg|mg|ug|µg|cm|mm|km|nm|µm|mL|dL|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|mol|mmol|kJ|MJ|kcal|mV|kV|mW|kW|MW|kN|dB|rpm|dpi|[NWVJ])\b/g,
    (_m, num, unit) => {
      count++;
      return `${num} ${unit}`;
    },
  );

  // 1b. Decimal series separated by comma -> semicolon: "3,4, 0,5, 4,5" -> "3,4; 0,5; 4,5"
  if (lang === 'id') {
    while (/\b(\d+,\d+),\s*(?=\d+,\d+)/.test(result)) {
      result = result.replace(/\b(\d+,\d+),\s*(?=\d+,\d+)/g, (_m, dec) => {
        count++;
        return `${dec}; `;
      });
    }
  }

  // 2. Normalize Celsius: 20oC, 20° C, 20 ° C, 20°C -> 20 °C
  result = result.replace(/\b(\d+(?:[.,]\d+)?)(?:\s?oC|°\s+C|\s+°\s+C|°C)\b/g, (m, num) => {
    const fixed = `${num} °C`;
    if (m !== fixed) count++;
    return fixed;
  });

  // 3. Ordinal hyphen: "bab ke 4" -> "bab ke-4"
  result = result.replace(/\b(bab|abad|tahap|hari|bulan|tahun|tingkat)\s+ke\s+(\d+)\b/gi, (_m, w, n) => {
    count++;
    return `${w} ke-${n}`;
  });

  // 4. Decade hyphen: "tahun 2000an" -> "tahun 2000-an"
  result = result.replace(/\b(tahun\s+(?:19|20)\d{2})an\b/gi, (_m, prefix) => {
    count++;
    return `${prefix}-an`;
  });

  // 5. Four-digit number with dot in Indonesian prose only: "3.764" -> "3764"
  // Skip in English where "1.250" is a 3-decimal number, not a thousand separator!
  if (lang === 'id') {
    result = result.replace(/(^|\s)([1-9])\.(\d{3})(?=\s|[.,;)]|$)/g, (_m, lead, d1, d3) => {
      count++;
      return `${lead}${d1}${d3}`;
    });
  }

  // 6. Enzyme nomenclature (Suplemen 4): "E.C. 1.14.13.1" or "EC1.14.13.1" -> "EC 1.14.13.1"
  result = result.replace(/\b(?:E\.C\.\s*|EC)(\d+\.\d+\.\d+\.\d+)\b/g, (m, code) => {
    const fixed = `EC ${code}`;
    if (m !== fixed) count++;
    return fixed;
  });

  // 7. Forbidden compound units (Tabel 5 Suplemen 4): J/mol/K -> J mol⁻¹ K⁻¹, Js-1 -> J s⁻¹
  result = result.replace(/\bJ\/mol\/K\b/g, () => {
    count++;
    return 'J mol⁻¹ K⁻¹';
  });
  result = result.replace(/\bJs-1\b/g, () => {
    count++;
    return 'J s⁻¹';
  });

  // 8. Remove stray space after ± before number: "± 2" -> "±2"
  result = result.replace(/±\s+(\d)/g, (_m, digit) => {
    count++;
    return `±${digit}`;
  });

  // 9. Statistical operator spacing: "p<0,05" -> "p < 0,05", "n=60" -> "n = 60"
  result = result.replace(/\b([pPrRnN])([<>≤≥=])(\d+(?:[.,]\d+)?)\b/g, (_m, sym, op, num) => {
    count++;
    return `${sym} ${op} ${num}`;
  });

  // 10. Indonesian time colon & range paired with "dari/antara" (Tabel 23 & 24 PDF)
  if (lang === 'id') {
    result = result.replace(/\b(pukul\s+\d{1,2}):(\d{2})\b/gi, (_m, head, min) => {
      count++;
      return `${head}.${min}`;
    });
    result = result.replace(
      /\b(dari\s+(?:halaman\s+|tahun\s+)?)(\d+(?:[.,]\d+)?)\s*[–-]\s*(\d+(?:[.,]\d+)?)\b/gi,
      (_m, lead, a, b) => {
        count++;
        return `${lead}${a} sampai ${b}`;
      },
    );
    result = result.replace(
      /\b(antara\s+(?:halaman\s+|tahun\s+)?)(\d+(?:[.,]\d+)?)\s*[–-]\s*(\d+(?:[.,]\d+)?)\b/gi,
      (_m, lead, a, b) => {
        count++;
        return `${lead}${a} dan ${b}`;
      },
    );
  }

  return { text: result, count };
}

/**
 * Abbreviates full publisher names in Daftar Pustaka according to official Supplement 9
 * and replaces Indonesian "dkk." with "et al." in bibliography entries.
 */
export function autoFixBibliographySupplement9(text: string): { text: string; count: number } {
  let count = 0;
  let result = text;

  // Replace "dkk." -> "et al." in bibliography
  result = result.replace(/\bdkk\.?(?=\s*[\.,]?\s*(?:19|20)\d{2})/gi, () => {
    count++;
    return 'et al.';
  });

  // Replace official Supplement 9 publisher full names (longest first to prevent partial match)
  const sortedPublishers = [...SUPPLEMENT_9_PUBLISHERS].sort(
    (a, b) => b.full.length - a.full.length,
  );
  for (const pub of sortedPublishers) {
    if (pub.full.toLowerCase() === pub.abbr.toLowerCase()) continue;
    const escaped = pub.full.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`\\b${escaped}\\b`, 'gi');
    if (re.test(result)) {
      result = result.replace(re, () => {
        count++;
        return pub.abbr;
      });
    }
  }

  return { text: result, count };
}

/**
 * Automatically replaces unambiguous non-standard academic Indonesian words per EYD V / KBBI.
 */
export function autoFixEydInText(text: string): { text: string; count: number } {
  let count = 0;
  let result = text;
  for (const [re, replacement] of EYD_REPLACEMENTS) {
    result = result.replace(re, (match) => {
      count++;
      // Preserve initial capitalization
      if (match[0] === match[0].toUpperCase()) {
        return replacement[0].toUpperCase() + replacement.slice(1);
      }
      return replacement;
    });
  }
  return { text: result, count };
}
