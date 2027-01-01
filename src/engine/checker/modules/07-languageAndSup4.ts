import type { DocumentLanguage } from '../../pptaRules';
import type { CheckItem, IssueLocation, ParsedDocxContext } from '../types';

/**
 * Checks Supplement 4 rules (numerals, SI units, symbols, scientific nomenclature) on text.
 */
export function detectSupplement4Violations(
  text: string,
  lang: DocumentLanguage = 'id',
): string[] {
  const issues: string[] = [];

  // 1. Missing space between number and SI unit (e.g., 100N, 50Hz, 25kg, 10cm, 500mL, 20kPa)
  const unitNoSpace = text.match(
    /\b\d+(?:[.,]\d+)?(?:kg|mg|ug|µg|cm|mm|km|nm|µm|mL|dL|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|mol|mmol|kJ|MJ|kcal|mV|kV|mW|kW|MW|kN|dB|rpm|dpi|[NWVJ])\b/g,
  );
  if (unitNoSpace) {
    for (const m of unitNoSpace) {
      issues.push(`"${m}" → beri spasi antara angka & satuan SI (Suplemen 4)`);
    }
  }

  // 2. Wrong Celsius formatting: 20oC, 20° C, 20 ° C
  const wrongTemp = text.match(/\b\d+(?:[.,]\d+)?(?:\s?oC|°\s+C|\s+°\s+C|°C)\b/g);
  if (wrongTemp) {
    for (const m of wrongTemp) {
      if (!/^\d+(?:[.,]\d+)?\s°C$/.test(m)) {
        issues.push(`"${m}" → tulis dengan spasi sebelum °C, mis. "20 °C" (Suplemen 4)`);
      }
    }
  }

  // 3. Ordinal without hyphen: "bab ke 4", "abad ke 20"
  const wrongOrdinal = text.match(
    /\b(?:bab|abad|tahap|hari|bulan|tahun|tingkat)\s+ke\s+\d+\b/gi,
  );
  if (wrongOrdinal) {
    for (const m of wrongOrdinal) {
      issues.push(`"${m}" → gunakan tanda hubung, mis. "ke-4" (Suplemen 4)`);
    }
  }

  // 4. Decade suffix without hyphen: "tahun 2000an"
  const wrongDecade = text.match(/\btahun\s+(?:19|20)\d{2}an\b/gi);
  if (wrongDecade) {
    for (const m of wrongDecade) {
      issues.push(`"${m}" → gunakan tanda hubung, mis. "tahun 2000-an" (Suplemen 4)`);
    }
  }

  // 5. Four-digit integer with dot in prose (Indonesian only)
  if (lang === 'id') {
    const fourDigitDot = text.match(/(?:^|\s)[1-9]\.\d{3}(?=\s|[.,;)]|$)/g);
    if (fourDigitDot) {
      for (const m of fourDigitDot) {
        const cleaned = m.trim();
        issues.push(
          `"${cleaned}" → bilangan 4 angka di teks tidak perlu titik pemisah ribuan (Suplemen 4)`,
        );
      }
    }
  }

  // 6. Decimal series separated by comma instead of semicolon
  const decimalCommaSeries = text.match(/\b\d+,\d+,\s*\d+,\d+/g);
  if (decimalCommaSeries) {
    for (const m of decimalCommaSeries) {
      issues.push(
        `"${m}" → deret angka desimal dipisah titik koma (;), bukan koma (Suplemen 4)`,
      );
    }
  }

  // 7. Numeral starting a sentence
  if (/^\d+\s+[a-z]{3,}/.test(text) && !/^\d+\.\d+/.test(text)) {
    issues.push(
      `"${text.slice(0, 42)}..." → lambang bilangan tidak boleh mengawali kalimat (Suplemen 4)`,
    );
  }

  // 8. Enzyme nomenclature: E.C. 1.14.13.1 -> EC 1.14.13.1
  const wrongEc = text.match(/\b(?:E\.C\.\s*|EC)\d+\.\d+\.\d+\.\d+\b/g);
  if (wrongEc) {
    for (const m of wrongEc) {
      issues.push(
        `"${m}" → tulis nomor enzim dengan format "EC 1.x.x.x" tanpa titik (Suplemen 4)`,
      );
    }
  }

  // 9. Forbidden compound units (Tabel 5 Suplemen 4)
  const badCompound = text.match(/\b(?:J\/mol\/K|Js-1)\b/g);
  if (badCompound) {
    for (const m of badCompound) {
      issues.push(
        `"${m}" → gunakan notasi pangkat negatif "J mol⁻¹ K⁻¹" atau "J s⁻¹" (Suplemen 4)`,
      );
    }
  }

  // 10. Stray space after ± before digit
  const spacePlusMinus = text.match(/±\s+\d+/g);
  if (spacePlusMinus) {
    for (const m of spacePlusMinus) {
      issues.push(`"${m}" → tanda ± melekat tanpa spasi pada angka, mis. "±2" (Suplemen 4)`);
    }
  }

  // 11. Missing spaces around statistical operators
  const statNoSpace = text.match(/\b[pPrRnN][<>≤≥=]\d+(?:[.,]\d+)?\b/g);
  if (statNoSpace) {
    for (const m of statNoSpace) {
      issues.push(
        `"${m}" → beri spasi sebelum dan sesudah operator matematika/statistika (Suplemen 4)`,
      );
    }
  }

  // 12. Ion charge written as ++ or +2
  const badIon = text.match(
    /\b(?:Ca|Mg|Zn|Fe|Cu|Mn|Al|Na|K|Cl|SO4|PO4)(?:\+\+|\+\d|--|-\d)\b/g,
  );
  if (badIon) {
    for (const m of badIon) {
      issues.push(
        `"${m}" → tulis muatan ion dalam bentuk superskrip baku, mis. "Zn²⁺" (Suplemen 4)`,
      );
    }
  }

  // 13. Range dash combined with "dari" or "antara" (Tabel 24)
  if (lang === 'id') {
    const badRange = text.match(
      /\b(?:dari|antara)\s+(?:halaman\s+|tahun\s+)?\d+(?:[.,]\d+)?\s*[–-]\s*\d+(?:[.,]\d+)?\b/gi,
    );
    if (badRange) {
      for (const m of badRange) {
        issues.push(
          `"${m}" → hindari tanda pisah bersama "dari/antara"; gunakan "dari ... sampai ..." atau "antara ... dan ..." (Tabel 24)`,
        );
      }
    }
  }

  return issues;
}

/**
 * Official non-standard academic Indonesian words, K-P-S-T assimilation, prepositions, & phrases
 * directly sourced from PPTA IPB 2026 Bab IV (Tabel 21, 22, 25, & 26).
 */
export const EYD_REPLACEMENTS: [RegExp, string, string][] = [
  [/\banalisa\b/gi, 'analisis', 'kata tidak baku "analisa" → "analisis"'],
  [/\bresiko\b/gi, 'risiko', 'kata tidak baku "resiko" → "risiko"'],
  [/\baktifitas\b/gi, 'aktivitas', 'kata tidak baku "aktifitas" → "aktivitas"'],
  [/\bpraktek\b/gi, 'praktik', 'kata tidak baku "praktek" → "praktik"'],
  [/\bsistim\b/gi, 'sistem', 'kata tidak baku "sistim" → "sistem"'],
  [/\btehnik\b/gi, 'teknik', 'kata tidak baku "tehnik" → "teknik"'],
  [/\bkwantitas\b/gi, 'kuantitas', 'kata tidak baku "kwantitas" → "kuantitas"'],
  [/\bkwalitas\b/gi, 'kualitas', 'kata tidak baku "kwalitas" → "kualitas"'],
  [/\bmetoda\b/gi, 'metode', 'kata tidak baku "metoda" → "metode"'],
  [/\bsekedar\b/gi, 'sekadar', 'kata tidak baku "sekedar" → "sekadar"'],
  [/\b(?:merubah|merobah)\b/gi, 'mengubah', 'kata tidak baku "merubah" → "mengubah"'],
  [/\bstandart\b/gi, 'standar', 'kata tidak baku "standart" → "standar"'],
  [/\bobyek\b/gi, 'objek', 'kata tidak baku "obyek" → "objek"'],
  [/\bsubyek\b/gi, 'subjek', 'kata tidak baku "subyek" → "subjek"'],
  [/\bnafas\b/gi, 'napas', 'kata tidak baku "nafas" → "napas" (Tabel 21)'],
  [/\bnegatip\b/gi, 'negatif', 'kata tidak baku "negatip" → "negatif" (Tabel 21)'],
  [/\baktip\b/gi, 'aktif', 'kata tidak baku "aktip" → "aktif" (Tabel 21)'],
  [/\bpropinsi\b/gi, 'provinsi', 'kata tidak baku "propinsi" → "provinsi" (Tabel 21)'],
  [/\b(?:miliyar|milyar)\b/gi, 'miliar', 'kata tidak baku "milyar" → "miliar" (Tabel 21)'],
  [/\b(?:triliyun|trilyun)\b/gi, 'triliun', 'kata tidak baku "trilyun" → "triliun" (Tabel 21)'],
  [/\bkementrian\b/gi, 'kementerian', 'kata tidak baku "kementrian" → "kementerian" (Tabel 21)'],
  [/\bjadual\b/gi, 'jadwal', 'kata tidak baku "jadual" → "jadwal" (Tabel 21)'],
  [/\bsintesa\b/gi, 'sintesis', 'kata tidak baku "sintesa" → "sintesis" (Tabel 21)'],
  [/\bhidrolisa\b/gi, 'hidrolisis', 'kata tidak baku "hidrolisa" → "hidrolisis" (Tabel 21)'],
  [/\b(?:komplex|komplek)\b/gi, 'kompleks', 'kata tidak baku "komplek" → "kompleks" (Tabel 21)'],
  [/\btaxonomi\b/gi, 'taksonomi', 'kata tidak baku "taxonomi" → "taksonomi" (Tabel 21)'],
  [/\b(?:ksilem|silem)\b/gi, 'xilem', 'kata tidak baku "silem/ksilem" → "xilem" (Tabel 21)'],
  [/\bsorghum\b/gi, 'sorgum', 'kata tidak baku "sorghum" → "sorgum" (Tabel 21)'],
  [/\bkhromatographi\b/gi, 'kromatografi', 'kata tidak baku "khromatographi" → "kromatografi" (Tabel 21)'],
  [/\b(?:morphologi|morpologi)\b/gi, 'morfologi', 'kata tidak baku "morphologi" → "morfologi" (Tabel 21)'],
  [/\bamuba\b/gi, 'ameba', 'kata tidak baku "amuba" → "ameba" (Tabel 21)'],
  [/\b(?:atmosfir|atmosfera)\b/gi, 'atmosfer', 'kata tidak baku "atmosfir" → "atmosfer" (Tabel 21)'],
  [/\bvaritas\b/gi, 'varietas', 'kata tidak baku "varitas" → "varietas" (Tabel 21)'],
  [/\bautomatis\b/gi, 'otomatis', 'kata tidak baku "automatis" → "otomatis" (Tabel 21)'],
  [/\b(?:mikroba|mikrobia|mikrobe)\b/gi, 'mikrob', 'kata tidak baku "mikroba" → "mikrob" (Tabel 21)'],
  [/\bstandarisasi\b/gi, 'standardisasi', 'kata tidak baku "standarisasi" → "standardisasi" (Tabel 21)'],
  [/\bhipotesa\b/gi, 'hipotesis', 'kata tidak baku "hipotesa" → "hipotesis" (EYD V)'],
  [/\bdiagnosa\b/gi, 'diagnosis', 'kata tidak baku "diagnosa" → "diagnosis" (EYD V)'],
  [/\bnasehat\b/gi, 'nasihat', 'kata tidak baku "nasehat" → "nasihat" (EYD V)'],
  [/\bpasca\s+sarjana\b/gi, 'pascasarjana', 'unsur terikat "pasca sarjana" → "pascasarjana" (Tabel 21)'],
  [/\bsub\s+bab\b/gi, 'subbab', 'unsur terikat "sub bab" → "subbab" (Tabel 21)'],
  [/\bantar\s+kota\b/gi, 'antarkota', 'unsur terikat "antar kota" → "antarkota" (Tabel 21)'],
  [/\bmulti\s+strata\b/gi, 'multistrata', 'unsur terikat "multi strata" → "multistrata" (Tabel 21)'],
  [/\banti\s+jamur\b/gi, 'antijamur', 'unsur terikat "anti jamur" → "antijamur" (Tabel 21)'],
  [/\bnon\s+kolesterol\b/gi, 'nonkolesterol', 'unsur terikat "non kolesterol" → "nonkolesterol" (Tabel 21)'],
  [/\bbudidaya\b/gi, 'budi daya', 'gabungan kata dasar "budidaya" → "budi daya" (Tabel 21)'],
  [/\btandatangan\b/gi, 'tanda tangan', 'gabungan kata dasar "tandatangan" → "tanda tangan" (Tabel 21)'],
  [/\bsumberdaya\b/gi, 'sumber daya', 'gabungan kata dasar "sumberdaya" → "sumber daya" (Tabel 21)'],
  [/\btanggungjawab\b/gi, 'tanggung jawab', 'gabungan kata dasar "tanggungjawab" → "tanggung jawab" (Tabel 21)'],
  [/\bterimakasih\b/gi, 'terima kasih', 'gabungan kata dasar "terimakasih" → "terima kasih" (Tabel 21)'],
  [/\bkerjasama\b/gi, 'kerja sama', 'gabungan kata dasar "kerjasama" → "kerja sama" (Tabel 21)'],
  [/\bmengkarantinakan\b/gi, 'mengarantinakan', 'peluluhan "mengkarantinakan" → "mengarantinakan" (Tabel 21)'],
  [/\bmengkilap\b/gi, 'mengilap', 'peluluhan "mengkilap" → "mengilap" (Tabel 21)'],
  [/\bmengkelola\b/gi, 'mengelola', 'peluluhan "mengkelola" → "mengelola" (Tabel 21)'],
  [/\bmengkolonisasi\b/gi, 'mengolonisasi', 'peluluhan "mengkolonisasi" → "mengolonisasi" (Tabel 21)'],
  [/\bmengkombinasikan\b/gi, 'mengombinasikan', 'peluluhan "mengkombinasikan" → "mengombinasikan" (Tabel 21)'],
  [/\bmengkonsumsi\b/gi, 'mengonsumsi', 'peluluhan "mengkonsumsi" → "mengonsumsi" (Tabel 21)'],
  [/\bmengkoreksi\b/gi, 'mengoreksi', 'peluluhan "mengkoreksi" → "mengoreksi" (Tabel 21)'],
  [/\bmemperinci\b/gi, 'memerinci', 'peluluhan "memperinci" → "memerinci" (Tabel 21)'],
  [/\bmempengaruhi\b/gi, 'memengaruhi', 'peluluhan "mempengaruhi" → "memengaruhi" (Tabel 21)'],
  [/\bmempublikasikan\b/gi, 'memublikasikan', 'peluluhan "mempublikasikan" → "memublikasikan" (Tabel 21)'],
  [/\bmensikapi\b/gi, 'menyikapi', 'peluluhan "mensikapi" → "menyikapi" (Tabel 21)'],
  [/\bmensintesis\b/gi, 'menyintesis', 'peluluhan "mensintesis" → "menyintesis" (Tabel 21)'],
  [/\bmensukseskan\b/gi, 'menyukseskan', 'peluluhan "mensukseskan" → "menyukseskan" (Tabel 21)'],
  [/\bmensucikan\b/gi, 'menyucikan', 'peluluhan "mensucikan" → "menyucikan" (Tabel 21)'],
  [/\bmensosialisasikan\b/gi, 'menyosialisasikan', 'peluluhan "mensosialisasikan" → "menyosialisasikan" (Tabel 21)'],
  [/\bmentaati\b/gi, 'menaati', 'peluluhan "mentaati" → "menaati" (Tabel 21)'],
  [/\bmenterjemahkan\b/gi, 'menerjemahkan', 'peluluhan "menterjemahkan" → "menerjemahkan" (Tabel 21)'],
  [/\bmentoleransi\b/gi, 'menoleransi', 'peluluhan "mentoleransi" → "menoleransi" (Tabel 21)'],
  [/\bmensahkan\b/gi, 'mengesahkan', 'kata dasar 1 suku kata "mensahkan" → "mengesahkan" (Tabel 21)'],
  [/\bmenyolok\b/gi, 'mencolok', 'kata tidak baku "menyolok" → "mencolok" (Tabel 21)'],
  [/\bmenyuci\b/gi, 'mencuci', 'kata tidak baku "menyuci" → "mencuci" (Tabel 21)'],
  [/\bdidalam\b/gi, 'di dalam', 'kata depan "didalam" → "di dalam" (Tabel 22)'],
  [/\bdiantaranya\b/gi, 'di antaranya', 'kata depan "diantaranya" → "di antaranya" (Tabel 22)'],
  [/\bdisamping\s+itu\b/gi, 'di samping itu', 'kata depan "disamping itu" → "di samping itu" (Tabel 22)'],
  [/\bkedalam\b/gi, 'ke dalam', 'kata depan "kedalam" → "ke dalam" (Tabel 22)'],
  [/\bdi\s+lakukan\b/gi, 'dilakukan', 'imbuhan pasif "di lakukan" → "dilakukan" (Tabel 22)'],
  [/\bdi\s+amati\b/gi, 'diamati', 'imbuhan pasif "di amati" → "diamati" (Tabel 22)'],
  [/\bdi\s+nyatakan\b/gi, 'dinyatakan', 'imbuhan pasif "di nyatakan" → "dinyatakan" (Tabel 22)'],
  [/\bterdiri\s+dari\b/gi, 'terdiri atas', 'frasa baku "terdiri dari" → "terdiri atas" (Tabel 25)'],
  [/\btergantung\s+pada\b/gi, 'bergantung pada', 'frasa baku "tergantung pada" → "bergantung pada" (Tabel 25)'],
  [/\bdisebabkan\s+karena\b/gi, 'disebabkan oleh', 'frasa baku "disebabkan karena" → "disebabkan oleh" (Tabel 25)'],
  [/\bagar\s+supaya\b/gi, 'agar', 'frasa boros "agar supaya" → "agar" (Tabel 25)'],
  [/\bdalam\s+rangka\s+untuk\b/gi, 'untuk', 'frasa boros "dalam rangka untuk" → "untuk" (Tabel 25)'],
  [/\bpara\s+responden-responden\b/gi, 'para responden', 'pleonasme "para responden-responden" → "para responden" (Tabel 25)'],
  [/\bbanyak\s+unsur-unsur\b/gi, 'banyak unsur', 'pleonasme "banyak unsur-unsur" → "banyak unsur" (Tabel 25)'],
  [/\bmembicarakan\s+tentang\b/gi, 'membicarakan', 'kalimat boros "membicarakan tentang" → "membicarakan" (Tabel 26)'],
];

export function detectEydAndAcademicStyleViolations(
  text: string,
  inTujuanSection = false,
): string[] {
  const issues: string[] = [];
  for (const [re, _fixed, msg] of EYD_REPLACEMENTS) {
    if (re.test(text)) {
      issues.push(msg);
    }
  }
  if (/\bdimana\b/i.test(text)) {
    issues.push('"dimana" → hindari sebagai kata hubung (atau pisahkan "di mana" untuk pertanyaan lokasi)');
  }
  if (/\byang\s+mana\b/i.test(text)) {
    issues.push('"yang mana" → hindari terjemahan harfiah "which", gunakan "yang"');
  }
  if (/\b(dll\.|dsb\.|dst\.)\b/i.test(text)) {
    issues.push('Singkatan informal "dll./dsb./dst." → eja lengkap atau gunakan "antara lain/seperti"');
  }
  if (/\b(saya|kami|kita)\b/i.test(text)) {
    issues.push('Kata ganti orang ("saya/kami/kita") di bab isi → gunakan kalimat pasif/impersonal');
  }
  if (inTujuanSection && /\b(mengetahui|memahami)\b/i.test(text)) {
    issues.push(
      'Kata kerja "mengetahui/memahami" di Tujuan → PPTA 2026 melarangnya, gunakan kata kerja terukur (menganalisis, menguji, merancang)',
    );
  }
  if (/,\s*namun\b|\b[a-z]+\s+namun\b/.test(text)) {
    issues.push(
      '"namun" di tengah kalimat → "namun" hanya boleh di awal kalimat, gunakan "tetapi" di tengah kalimat (Tabel 17)',
    );
  }
  const badStartConj = text.match(/(?:^|[.!?]\s+)(Tetapi|Sedangkan|Sehingga|Dan)\b/);
  if (badStartConj) {
    issues.push(
      `"${badStartConj[1]}" di awal kalimat → kata sambung ini dilarang mengawali kalimat/paragraf (Bab IV §4.5)`,
    );
  }
  if (/\bbertujuan\s+untuk\b/i.test(text)) {
    issues.push('"bertujuan untuk" → bentuk baku adalah "bertujuan ..." tanpa kata "untuk" (Tabel 25)');
  }
  const overclaim = text.match(
    /\b(amat\s+berarti|mahapenting|sangat\s+menarik|sangat\s+luar\s+biasa)\b/i,
  );
  if (overclaim) {
    issues.push(
      `"${overclaim[1]}" → hindari gaya emosional/overclaim; gunakan ungkapan hedging (diduga, berpotensi, mengindikasikan)`,
    );
  }
  if (
    /(?:^|[.!?]\s+)(?:Dari\s+Tabel\s+\d+\s+memperlihatkan|Berdasarkan\s+hasil\s+penelitian\s+ini\s+menunjukkan)\b/i.test(
      text,
    )
  ) {
    issues.push(
      'Kalimat tidak efektif (tanpa subjek): hapus kata "Dari/Berdasarkan" di awal kalimat (Tabel 26)',
    );
  }
  if (/\bpukul\s+\d{1,2}:\d{2}\b/i.test(text)) {
    issues.push('Penulisan jam memakai titik dua (:) → gunakan tanda titik, mis. "pukul 13.30" (Tabel 23)');
  }
  if (/\bRp\.\s*\d|\d,-(?=\s|$|[.,;)])/.test(text)) {
    issues.push('Format mata uang tidak baku ("Rp." atau ",-") → tulis "Rp10.000,00" tanpa titik setelah Rp (Tabel 23)');
  }
  return issues;
}

export function runLanguageAndSup4Checks(ctx: ParsedDocxContext): CheckItem[] {
  const checks: CheckItem[] = [];
  const sup4Violations: string[] = [];
  const sup4Findings: IssueLocation[] = [];
  const eydViolations: string[] = [];
  const eydFindings: IssueLocation[] = [];
  let italicSpCount = 0;
  let singleSentenceBodyCount = 0;
  let inTujuanSub = false;

  for (const p of ctx.paragraphs) {
    if (p.inTable || p.isEmpty || p.isTableFootnote) continue;
    const blk = ctx.paragraphBlockMap.get(p.index);
    if (!blk) continue;

    // Only run Suplemen 4 on narrative / abstract / summary / chapter blocks
    const inNarrativeScope =
      blk.kind === 'chapter' ||
      blk.kind === 'abstract_id' ||
      blk.kind === 'abstract_en' ||
      blk.kind === 'summary';
    if (!inNarrativeScope) continue;
    if (p.index === blk.startParagraphIdx) {
      inTujuanSub = false;
      continue;
    }

    const t = p.trimmed;
    const isSubheading =
      /^\d+\.\d+(?:\.\d+){0,2}[\.\:]?\s+/.test(t) ||
      p.styleId.toLowerCase().includes('heading');
    if (isSubheading) {
      inTujuanSub = /tujuan|objective/i.test(t);
      continue;
    }
    const isCaption = /^(?:Tabel|Table|Gambar|Figure|Lampiran|Appendix)\s+\d+/i.test(t);
    if (isCaption) continue;

    // 1. Supplement 4 checks
    const s4 = detectSupplement4Violations(t, ctx.options.language);
    if (s4.length > 0) {
      sup4Violations.push(...s4);
      const quoted = s4[0].match(/^"([^"]+)"/)?.[1];
      if (sup4Findings.length < 25) {
        sup4Findings.push({
          checkId: 'supplement-4-numbers-si',
          paragraphIndex: p.index,
          label: s4[0].replace(/^"[^"]+"\s*→\s*/, ''),
          textSnippet: t.slice(0, 90),
          matchTerm: quoted,
        });
      }
    }

    // Check erroneously italicized "sp." / "spp."
    if (/\bspp?\./.test(t)) {
      for (const r of p.runs) {
        if (/\bspp?\./.test(r.text) && r.italic) {
          italicSpCount++;
          if (sup4Findings.length < 25) {
            sup4Findings.push({
              checkId: 'supplement-4-numbers-si',
              paragraphIndex: p.index,
              label: '"sp." / "spp." wajib ditulis tegak (tidak miring)',
              textSnippet: t.slice(0, 90),
              matchTerm: r.text.match(/\bspp?\./)?.[0],
            });
          }
        }
      }
    }

    // 2. EYD V & Academic Indonesian checks — STRICTLY scoped to chapter blocks!
    if (ctx.options.language === 'id' && blk.kind === 'chapter') {
      const eyd = detectEydAndAcademicStyleViolations(t, inTujuanSub);
      if (eyd.length > 0) {
        eydViolations.push(...eyd);
        const quoted = eyd[0].match(/"([^"]+)"/)?.[1];
        if (eydFindings.length < 25) {
          eydFindings.push({
            checkId: 'eyd-academic-style',
            paragraphIndex: p.index,
            label: eyd[0],
            textSnippet: t.slice(0, 90),
            matchTerm: quoted && !quoted.includes('/') ? quoted : undefined,
          });
        }
      }

      // Single-sentence narrative paragraph warning (excludes list items, captions, footnotes)
      if (!p.isList && t.length >= 45 && t.length <= 260) {
        const withoutAbbr = t.replace(
          /\b(?:et\s+al|sp|spp|dr|prof|ir|no|hlm|dkk|dll|dsb|e\.g|i\.e)\./gi,
          '',
        );
        const sentenceEnds = (withoutAbbr.match(/[.!?](?:\s|$)/g) || []).length;
        if (sentenceEnds === 1) {
          singleSentenceBodyCount++;
          if (eydFindings.length < 25) {
            eydFindings.push({
              checkId: 'eyd-academic-style',
              paragraphIndex: p.index,
              label: 'Paragraf hanya 1 kalimat (PPTA: minimal 1 kalimat topik + 2 kalimat penjelas)',
              textSnippet: t.slice(0, 90),
            });
          }
        }
      }
    }
  }

  const uniqueSup4 = Array.from(new Set(sup4Violations));
  if (italicSpCount > 0) {
    uniqueSup4.push(
      `${italicSpCount} penulisan "sp."/"spp." tercetak miring (seharusnya tegak)`,
    );
  }
  checks.push({
    id: 'supplement-4-numbers-si',
    category: 'Suplemen 4 (Angka & SI)',
    title: 'Angka, Satuan SI & Lambang Ilmiah',
    status: uniqueSup4.length === 0 ? 'pass' : uniqueSup4.length <= 2 ? 'warning' : 'fail',
    weight: 5,
    expected:
      'Ada spasi antara angka dan satuan (100 N, 20 °C), bilangan 4 digit tanpa titik (3764), tanda hubung pada ke-4/2000-an, dan "sp."/"spp." tegak.',
    actual:
      uniqueSup4.length === 0
        ? 'Penulisan angka dan satuan sudah baku'
        : `${uniqueSup4.length} penulisan angka atau satuan perlu dirapikan`,
    recommendation:
      'Tambahkan spasi sebelum satuan SI (mis. 20 °C, 100 N), tegakkan "sp."/"spp.", dan hapus titik ribuan pada bilangan 4 digit.',
    autoFixable: true,
    samples: uniqueSup4.slice(0, 6),
    findings: sup4Findings.length > 0 ? sup4Findings : undefined,
  });

  const uniqueEyd = Array.from(new Set(eydViolations));
  if (singleSentenceBodyCount > 0) {
    uniqueEyd.push(
      `${singleSentenceBodyCount} paragraf hanya 1 kalimat (minimal 1 kalimat topik + 2 kalimat penjelas)`,
    );
  }
  checks.push({
    id: 'eyd-academic-style',
    category: 'Bahasa Ilmiah & EYD V',
    title: 'Bahasa Ilmiah & EYD V',
    status:
      eydViolations.length >= 3
        ? 'fail'
        : uniqueEyd.length > 0
          ? 'warning'
          : 'pass',
    weight: 5,
    expected:
      'Kata baku KBBI VI/EYD V, kalimat pasif tanpa "saya/kita", tanpa "dimana/dll.", dan paragraf lebih dari satu kalimat.',
    actual:
      uniqueEyd.length === 0
        ? 'Bahasa ilmiah pada bab isi sudah rapi'
        : eydFindings.length > uniqueEyd.length
          ? `${eydFindings.length} titik catatan kebahasaan di bab isi`
          : `${uniqueEyd.length} catatan kebahasaan di bab isi`,
    recommendation:
      'Ganti kata tidak baku (analisa→analisis, budidaya→budi daya), hindari "saya/kita/dimana", dan kembangkan paragraf satu kalimat.',
    autoFixable: eydViolations.length > 0,
    samples: uniqueEyd.slice(0, 6),
    findings: eydFindings.length > 0 ? eydFindings : undefined,
  });

  return checks;
}
