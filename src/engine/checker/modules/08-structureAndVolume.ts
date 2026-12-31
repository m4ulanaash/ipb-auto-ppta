import { PPTA_TEMPLATES, countWords } from '../../pptaRules';
import type { CheckItem, ParsedDocxContext } from '../types';

export interface StructureVolumeOutput {
  checks: CheckItem[];
  totalWords: number;
  bodyWordCountExclBib: number;
}

export function runStructureAndVolumeChecks(
  ctx: ParsedDocxContext,
): StructureVolumeOutput {
  const checks: CheckItem[] = [];
  const templateSpec = PPTA_TEMPLATES[ctx.options.templateId];

  const nonEmptyTexts: string[] = [];
  let totalWords = 0;
  let bodyWordCountExclBib = 0;

  for (const p of ctx.paragraphs) {
    if (p.isEmpty) continue;
    const wc = countWords(p.trimmed);
    totalWords += wc;
    nonEmptyTexts.push(p.trimmed);
    const blk = ctx.paragraphBlockMap.get(p.index);
    if (blk && blk.kind === 'chapter') {
      bodyWordCountExclBib += wc;
    }
  }

  // 1. REQUIRED SECTIONS FOR SELECTED TEMPLATE
  const fullJoinedText = nonEmptyTexts.join('\n');
  const requiredSections =
    ctx.options.language === 'id'
      ? templateSpec.requiredSectionsId
      : templateSpec.requiredSectionsEn;

  const missingSections: string[] = [];
  const presentSections: string[] = [];
  for (const sec of requiredSections) {
    if (sec.aliases.test(fullJoinedText)) presentSections.push(sec.label);
    else missingSections.push(sec.label);
  }
  const secRatio =
    requiredSections.length > 0 ? presentSections.length / requiredSections.length : 1;

  checks.push({
    id: 'required-sections',
    category: 'Struktur PPTA 2026',
    title: `Kelengkapan Bagian (${templateSpec.shortLabel})`,
    status: secRatio >= 0.9 ? 'pass' : secRatio >= 0.55 ? 'warning' : 'fail',
    weight: 8,
    expected: `Seluruh ${requiredSections.length} bagian wajib ${templateSpec.shortLabel} tersedia.`,
    actual: `${presentSections.length} dari ${requiredSections.length} bagian ditemukan`,
    recommendation:
      missingSections.length > 0
        ? `Tambahkan bagian yang belum ada: ${missingSections.join(', ')}.`
        : 'Seluruh bagian wajib sudah lengkap.',
    autoFixable: false,
    samples:
      missingSections.length > 0
        ? missingSections.map((s) => `Belum ada: ${s}`)
        : undefined,
  });

  // 2. WORD VOLUME RANGE
  const { min, max } = templateSpec.wordRange;
  const inRange = bodyWordCountExclBib >= min && bodyWordCountExclBib <= max;
  const tooShort = bodyWordCountExclBib < min;

  checks.push({
    id: 'volume-words-2026',
    category: 'Struktur PPTA 2026',
    title: 'Volume Kata Naskah',
    status: inRange ? 'pass' : 'warning',
    weight: 3,
    expected: `Isi bab final berkisar ${min.toLocaleString('id-ID')}–${max.toLocaleString('id-ID')} kata (di luar Daftar Pustaka dan Lampiran).`,
    actual: `${bodyWordCountExclBib.toLocaleString('id-ID')} kata di bab isi (${totalWords.toLocaleString('id-ID')} total dokumen)`,
    recommendation: inRange
      ? 'Panjang naskah berada dalam rentang standar.'
      : tooShort
        ? `Masih di bawah rentang final ${min.toLocaleString('id-ID')} kata (wajar jika masih draf awal).`
        : `Melebihi ${max.toLocaleString('id-ID')} kata; pertimbangkan memindahkan tabel atau data mentah ke Lampiran.`,
    autoFixable: false,
  });

  return { checks, totalWords, bodyWordCountExclBib };
}
