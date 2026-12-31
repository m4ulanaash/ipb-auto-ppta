import { getBlocksByKind, getParagraphsInBlock } from '../sectionSegmenter';
import type { CheckItem, IssueLocation, ParsedDocxContext } from '../types';

function extractBibSortKey(entry: string): string {
  const cleaned = entry
    .replace(/^[“"'\[\(]+/, '')
    .trim()
    .toLowerCase();
  const m = cleaned.match(/^([a-zà-ÿ0-9\-]+)/i);
  return m ? m[1] : cleaned.slice(0, 20);
}

function countAuthorsBeforeYear(entry: string): number {
  const ym = entry.match(/^(.+?)\.\s+(?:19|20)\d{2}[a-z]?\./);
  if (!ym) return 0;
  const authorSegment = ym[1].trim();
  if (
    /^\[|kementerian|badan\s+pusat|direktorat|institut\s+pertanian|universitas|world\s+health|food\s+and\s+agriculture/i.test(
      authorSegment,
    )
  ) {
    return 1;
  }
  const parts = authorSegment
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s.length >= 2 && !/^et\s+al\.?$/i.test(s));
  const authorLikeCount = parts.filter((pt) =>
    /^[A-ZÀ-Ÿ][A-Za-zÀ-ÿ'\-]+(?:\s+[A-ZÀ-Ÿ][A-Za-zÀ-ÿ'\-]+)?\s+[A-Z]{1,3}$/.test(pt),
  ).length;
  return authorLikeCount >= 4 ? authorLikeCount : 0;
}

export function runCitationsAndBibChecks(ctx: ParsedDocxContext): CheckItem[] {
  const checks: CheckItem[] = [];
  const lang = ctx.options.language;

  const bibBlocks = getBlocksByKind(ctx, 'bibliography');
  const bibParas = bibBlocks.flatMap((b) =>
    getParagraphsInBlock(ctx, b).filter(
      (p) => !p.inTable && !p.isEmpty && p.index !== b.startParagraphIdx,
    ),
  );
  const bibEntriesText = bibParas.map((p) => p.trimmed);

  // ==================== 1. IN-TEXT CITATIONS CSE 9TH & SYNC ====================
  const inTextCitedKeys = new Set<string>();
  const citeFatal: string[] = [];
  const citeWarnings: string[] = [];
  const citeFindings: IssueLocation[] = [];
  let nonItalicEtAlCount = 0;

  for (const p of ctx.paragraphs) {
    if (p.isEmpty) continue;
    const blk = ctx.paragraphBlockMap.get(p.index);
    if (
      blk &&
      (blk.kind === 'bibliography' ||
        blk.kind === 'toc' ||
        blk.kind === 'list_tables' ||
        blk.kind === 'list_figures' ||
        blk.kind === 'list_appendices' ||
        blk.kind === 'cover' ||
        blk.kind === 'approval' ||
        blk.kind === 'statement')
    ) {
      continue;
    }

    const t = p.trimmed;
    if (t.length <= 15) continue;

    for (const m of t.matchAll(
      /\(([A-Z][A-Za-zÀ-ÿ\-]+)(?:\s+(?:dan|and)\s+[A-Z][A-Za-zÀ-ÿ\-]+|\s+et\s+al\.)?\s+((?:19|20)\d{2}[a-z]?)(?::\d+(?:[–-]\d+)?)?\)/g,
    )) {
      inTextCitedKeys.add(`${m[1].toLowerCase()}|${m[2]}`);
    }

    const commaYears = t.match(/\([A-Z][A-Za-zÀ-ÿ\s.\-&]+,\s*(?:19|20)\d{2}[a-z]?\)/g);
    if (commaYears) {
      for (const m of commaYears) {
        citeFatal.push(`${m} → hapus koma sebelum tahun`);
        if (citeFindings.length < 25) {
          citeFindings.push({
            checkId: 'citations-cse',
            paragraphIndex: p.index,
            label: `Hapus koma sebelum tahun pada ${m}`,
            textSnippet: t.slice(0, 90),
            matchTerm: m,
          });
        }
      }
    }

    const dkkMatches = t.match(/\b[A-Z][A-Za-zÀ-ÿ]+\s+dkk\.?\s*\(?(?:19|20)\d{2}\)?/g);
    if (dkkMatches) {
      for (const m of dkkMatches) {
        citeFatal.push(`"${m}" → ganti "dkk." menjadi "et al." miring`);
        if (citeFindings.length < 25) {
          citeFindings.push({
            checkId: 'citations-cse',
            paragraphIndex: p.index,
            label: `Ganti "dkk." menjadi "et al." pada ${m}`,
            textSnippet: t.slice(0, 90),
            matchTerm: m,
          });
        }
      }
    }

    const ampMatches = t.match(
      /\([A-Z][A-Za-zÀ-ÿ]+\s*&\s*[A-Z][A-Za-zÀ-ÿ]+[^)]*(?:19|20)\d{2}\)/g,
    );
    if (ampMatches) {
      for (const m of ampMatches) {
        const conj = lang === 'id' ? 'dan' : 'and';
        citeFatal.push(`${m} → ganti "&" dengan "${conj}"`);
        if (citeFindings.length < 25) {
          citeFindings.push({
            checkId: 'citations-cse',
            paragraphIndex: p.index,
            label: `Ganti "&" dengan "${conj}" pada ${m}`,
            textSnippet: t.slice(0, 90),
            matchTerm: m,
          });
        }
      }
    }

    const directQuoteSpace = t.match(
      /\([A-Z][A-Za-zÀ-ÿ\s.\-]+(?:19|20)\d{2}[a-z]?\s*:\s+\d+(?:[–-]\d+)?\)/g,
    );
    if (directQuoteSpace) {
      for (const m of directQuoteSpace) {
        citeWarnings.push(`${m} → hapus spasi setelah titik dua (mis. "(Nama 2024:15)")`);
        if (citeFindings.length < 25) {
          citeFindings.push({
            checkId: 'citations-cse',
            paragraphIndex: p.index,
            label: `Hapus spasi setelah titik dua pada ${m}`,
            textSnippet: t.slice(0, 90),
            matchTerm: m,
          });
        }
      }
    }

    if (/\(\s*anonim\b[^)]*(?:19|20)\d{2}\)/i.test(t)) {
      citeFatal.push('Sitasi "(Anonim ...)" tidak diizinkan; gunakan kata awal judul');
      if (citeFindings.length < 25) {
        citeFindings.push({
          checkId: 'citations-cse',
          paragraphIndex: p.index,
          label: 'Ganti "Anonim" dengan kata awal judul sumber',
          textSnippet: t.slice(0, 90),
          matchTerm: 'Anonim',
        });
      }
    }

    if (/\bet\s+al\./i.test(t)) {
      for (const r of p.runs) {
        if (/\bet\s+al\./i.test(r.text) && !r.italic) {
          nonItalicEtAlCount++;
          if (citeFindings.length < 25) {
            citeFindings.push({
              checkId: 'citations-cse',
              paragraphIndex: p.index,
              label: 'Cetak miring (italic) penulisan "et al."',
              textSnippet: t.slice(0, 90),
              matchTerm: 'et al.',
            });
          }
        }
      }
    }
  }

  const missingInBib: string[] = [];
  if (bibEntriesText.length > 0 && inTextCitedKeys.size > 0) {
    const bibLower = bibEntriesText.join('\n').toLowerCase();
    for (const key of inTextCitedKeys) {
      const [surname, yr] = key.split('|');
      if (!bibLower.includes(surname) || !bibLower.includes(yr)) {
        missingInBib.push(
          `Sitasi (${surname[0].toUpperCase() + surname.slice(1)} ${yr}) belum ada di Daftar Pustaka`,
        );
      }
    }
  }

  const allInTextIssues = [
    ...Array.from(new Set(citeFatal)),
    ...(nonItalicEtAlCount > 0
      ? [`${nonItalicEtAlCount} penulisan "et al." belum dicetak miring`]
      : []),
    ...Array.from(new Set(citeWarnings)),
    ...missingInBib,
  ];

  checks.push({
    id: 'citations-cse',
    category: 'Sitasi & Daftar Pustaka',
    title: 'Sitasi Teks (CSE Edisi ke-9)',
    status:
      citeFatal.length > 0
        ? 'fail'
        : nonItalicEtAlCount > 0 || citeWarnings.length > 0 || missingInBib.length > 0
          ? 'warning'
          : 'pass',
    weight: 7,
    expected:
      'Format (Nama 2025) tanpa koma, "et al." miring, penghubung "dan/and" (bukan &), dan seluruh sitasi tercantum di Daftar Pustaka.',
    actual:
      allInTextIssues.length === 0
        ? `${inTextCitedKeys.size} sitasi teks cocok dengan ${bibEntriesText.length} pustaka`
        : `${citeFatal.length + citeWarnings.length + nonItalicEtAlCount} catatan gaya sitasi${missingInBib.length > 0 ? ` · ${missingInBib.length} belum ada di Daftar Pustaka` : ''}`,
    recommendation:
      allInTextIssues[0] || 'Seluruh sitasi teks sudah mengikuti gaya CSE Edisi ke-9.',
    autoFixable: citeFatal.length > 0 || nonItalicEtAlCount > 0 || citeWarnings.length > 0,
    samples: allInTextIssues.slice(0, 6),
    findings: citeFindings.length > 0 ? citeFindings : undefined,
  });

  // ==================== 2. BIBLIOGRAPHY FORMAT & QUALITY ====================
  const bibFatal: string[] = [];
  const bibWarnings: string[] = [];
  const bibFindings: IssueLocation[] = [];
  let hasAutoFixableBibIssue = false;

  if (bibBlocks.length === 0 || bibParas.length === 0) {
    bibWarnings.push('Daftar Pustaka belum memiliki entri.');
  } else {
    let hangingOkCount = 0;
    let outOfOrderCount = 0;
    let prevSortKey = '';
    const refYearCutoff = new Date().getFullYear() - 10;
    let datedCount = 0;
    let recentCount = 0;

    for (const p of bibParas) {
      const entry = p.trimmed;

      if (p.hangingTwips >= 350 && p.hangingTwips <= 850) {
        hangingOkCount++;
      }

      const key = extractBibSortKey(entry);
      if (prevSortKey && key && key.localeCompare(prevSortKey, 'id') < 0) {
        outOfOrderCount++;
        if (bibFindings.length < 20) {
          bibFindings.push({
            checkId: 'bibliography-format-2026',
            paragraphIndex: p.index,
            label: `Urutan abjad melompat ("${key}" muncul setelah "${prevSortKey}")`,
            textSnippet: entry.slice(0, 90),
          });
        }
      }
      if (key) prevSortKey = key;

      const authorCount = countAuthorsBeforeYear(entry);
      if (authorCount > 5) {
        bibWarnings.push(
          `"${entry.slice(0, 48)}..." mencantumkan ${authorCount} penulis (PPTA 2026 maks. 5 penulis lalu ", et al.")`,
        );
        if (bibFindings.length < 20) {
          bibFindings.push({
            checkId: 'bibliography-format-2026',
            paragraphIndex: p.index,
            label: `Batasi maksimal 5 penulis lalu ", et al." (saat ini ${authorCount} penulis)`,
            textSnippet: entry.slice(0, 90),
          });
        }
      }

      const ym = entry.match(/\b((?:19|20)\d{2})[a-z]?\./);
      if (ym) {
        datedCount++;
        if (Number(ym[1]) >= refYearCutoff) recentCount++;
      }

      if (/wikipedia\.org|\bwikipedia\b/i.test(entry)) {
        bibFatal.push(`Hapus sumber Wikipedia dari Daftar Pustaka: "${entry.slice(0, 48)}..."`);
        bibFindings.push({
          checkId: 'bibliography-format-2026',
          paragraphIndex: p.index,
          label: 'Sumber Wikipedia tidak diizinkan sebagai pustaka ilmiah',
          textSnippet: entry.slice(0, 90),
        });
      }
      if (/^anonim\b/i.test(entry)) {
        bibFatal.push('Kata "Anonim" tidak boleh digunakan di Daftar Pustaka; awali dengan judul');
        bibFindings.push({
          checkId: 'bibliography-format-2026',
          paragraphIndex: p.index,
          label: 'Ganti "Anonim" dengan judul sumber',
          textSnippet: entry.slice(0, 90),
          matchTerm: 'Anonim',
        });
      }
      if (/^(?:IBM\s+)?SPSS\b|^GenBank\b|^BLAST\b/i.test(entry)) {
        bibWarnings.push(
          `Perangkat lunak/bank data ("${entry.slice(0, 32)}...") cukup disebut di teks, tidak masuk Daftar Pustaka`,
        );
      }

      if (
        !/\[(?:skripsi|tesis|disertasi|undergraduate\s+thesis|master|dissertation)\]/i.test(entry) &&
        /\.\s+(?:Bogor|Jakarta|Bandung|Yogyakarta|Surabaya|Semarang|New\s+York|London|Cham|Berlin|Singapore|Amsterdam)\s*:\s+[A-Z][^.;]{2,45}\./.test(
          entry,
        )
      ) {
        const cityM = entry.match(
          /\.\s+((?:Bogor|Jakarta|Bandung|Yogyakarta|Surabaya|Semarang|New\s+York|London|Cham|Berlin|Singapore|Amsterdam)\s*:\s+[A-Z][^.;]{2,45})\./,
        );
        if (cityM) {
          bibWarnings.push(
            `Masih mencantumkan kota terbit ("${cityM[1]}"); PPTA 2026 menghapus tempat terbit buku/prosiding`,
          );
        }
      }
    }

    const hangingRatio = hangingOkCount / bibParas.length;
    if (hangingRatio < 0.75) {
      hasAutoFixableBibIssue = true;
      bibWarnings.push(
        `Baru ${Math.round(hangingRatio * 100)}% entri memakai indentasi menggantung 1 cm`,
      );
      if (bibParas[0] && bibFindings.length < 20) {
        bibFindings.push({
          checkId: 'bibliography-format-2026',
          paragraphIndex: bibParas[0].index,
          label: 'Terapkan indentasi menggantung (hanging indent) 1 cm pada Daftar Pustaka',
          textSnippet: bibParas[0].trimmed.slice(0, 90),
        });
      }
    }
    if (outOfOrderCount > 0) {
      bibWarnings.push(`${outOfOrderCount} entri Daftar Pustaka belum urut abjad A–Z`);
    }
    if (datedCount >= 4) {
      const recentPct = Math.round((recentCount / datedCount) * 100);
      if (recentPct < 80) {
        bibWarnings.push(
          `Pustaka mutakhir (≤10 tahun) baru ${recentPct}% (${recentCount}/${datedCount} entri; target minimal 80%)`,
        );
      }
    }
  }

  const allBibIssues = [
    ...Array.from(new Set(bibFatal)),
    ...Array.from(new Set(bibWarnings)),
  ];
  checks.push({
    id: 'bibliography-format-2026',
    category: 'Sitasi & Daftar Pustaka',
    title: 'Daftar Pustaka (CSE Edisi ke-9)',
    status:
      bibFatal.length > 0
        ? 'fail'
        : bibWarnings.length > 0
          ? 'warning'
          : 'pass',
    weight: 6,
    expected:
      'Indentasi menggantung 1 cm, urut abjad A–Z, maksimal 5 penulis sebelum ", et al.", tanpa kota terbit buku, dan ≥80% terbitan 10 tahun terakhir.',
    actual:
      bibParas.length === 0
        ? 'Daftar Pustaka belum ditemukan'
        : allBibIssues.length === 0
          ? `${bibParas.length} entri Daftar Pustaka sesuai`
          : `${bibParas.length} entri diperiksa · ${allBibIssues.length} catatan`,
    recommendation:
      allBibIssues[0] || 'Format dan kemutakhiran Daftar Pustaka sudah sesuai.',
    autoFixable: hasAutoFixableBibIssue,
    samples: allBibIssues.slice(0, 6),
    findings: bibFindings.length > 0 ? bibFindings : undefined,
  });

  return checks;
}
