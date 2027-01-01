export type DocumentLanguage = 'id' | 'en';

export type TemplateCategory = 'thesis' | 'prototype' | 'project' | 'group' | 'seminar';

export type DocumentTemplateId =
  | 'skripsi_saintek'
  | 'skripsi_sosek'
  | 'tesis_m1'
  | 'tesis_m2'
  | 'disertasi_m1'
  | 'disertasi_m2'
  | 'prototipe_software'
  | 'prototipe_fisik'
  | 'prototipe_desain'
  | 'proyek_bisnis'
  | 'proyek_kebijakan'
  | 'proyek_multimedia'
  | 'proyek_kasus'
  | 'ta_kelompok'
  | 'kolokium_sempro'
  | 'makalah_semhas';

export type SpacingMode = 'final_1.0' | 'draft_1.5' | 'draft_2.0';

export type MarginMode = 'mirror_4333' | 'standard_4333' | 'seminar_3333';

export type PresentationMode = 'digital_watermark' | 'physical_cover';

export interface FacultyInfo {
  code: string;
  name: string;
  englishName: string;
  coverColorName: string;
  coverHex: string;
  inkHex: string;
  bindingType: 'Soft Cover' | 'Hard Cover';
  defaultDegree: string;
}

/**
 * Official 2026 IPB University Faculty / School Cover Colors
 * Directly sourced from "Penyajian Dokumen Tugas Akhir [20260803].dotx" (Suplemen 1 PPTA IPB).
 */
export const IPB_FACULTIES: FacultyInfo[] = [
  {
    code: 'FAPERTA',
    name: 'Fakultas Pertanian',
    englishName: 'Faculty of Agriculture',
    coverColorName: 'Hijau',
    coverHex: '#1E6B3A',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Pertanian (S.P.)',
  },
  {
    code: 'SKHB',
    name: 'Sekolah Kedokteran Hewan dan Biomedis',
    englishName: 'School of Veterinary Medicine and Biomedical Sciences',
    coverColorName: 'Ungu',
    coverHex: '#5B2C83',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Kedokteran Hewan (S.K.H.)',
  },
  {
    code: 'FPIK',
    name: 'Fakultas Perikanan dan Ilmu Kelautan',
    englishName: 'Faculty of Fisheries and Marine Sciences',
    coverColorName: 'Biru',
    coverHex: '#0C4A9E',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Perikanan (S.Pi.)',
  },
  {
    code: 'FAPET',
    name: 'Fakultas Peternakan',
    englishName: 'Faculty of Animal Science',
    coverColorName: 'Cokelat',
    coverHex: '#6B3E26',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Peternakan (S.Pt.)',
  },
  {
    code: 'FAHUTAN',
    name: 'Fakultas Kehutanan dan Lingkungan',
    englishName: 'Faculty of Forestry and Environment',
    coverColorName: 'Abu-abu',
    coverHex: '#586470',
    inkHex: '#FFFFFF',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Kehutanan (S.Hut.)',
  },
  {
    code: 'FTT',
    name: 'Fakultas Teknologi Pertanian',
    englishName: 'Faculty of Agricultural Engineering and Technology',
    coverColorName: 'Merah',
    coverHex: '#A61C1C',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Teknik / Teknologi Pertanian (S.T. / S.T.P.)',
  },
  {
    code: 'FMIPA',
    name: 'Fakultas Matematika dan Ilmu Pengetahuan Alam',
    englishName: 'Faculty of Mathematics and Natural Sciences',
    coverColorName: 'Putih',
    coverHex: '#F8FAFC',
    inkHex: '#111827',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Sains (S.Si.) / Sarjana Komputer (S.Kom.)',
  },
  {
    code: 'FEM',
    name: 'Fakultas Ekonomi dan Manajemen',
    englishName: 'Faculty of Economics and Management',
    coverColorName: 'Jingga',
    coverHex: '#D95D15',
    inkHex: '#111827',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Ekonomi (S.E.) / Sarjana Manajemen (S.M.)',
  },
  {
    code: 'FISEMA',
    name: 'Fakultas Ilmu Sosial, Ekologi Manusia, dan Humaniora',
    englishName: 'Faculty of Social Sciences, Human Ecology, and Humanities',
    coverColorName: 'Hijau Toska',
    coverHex: '#0D8A7B',
    inkHex: '#FFFFFF',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Sains (S.Si.) / Sarjana Sosial (S.Sos.)',
  },
  {
    code: 'FKGIZ',
    name: 'Fakultas Kedokteran dan Gizi',
    englishName: 'Faculty of Medicine and Nutrition',
    coverColorName: 'Sage',
    coverHex: '#7D9B76',
    inkHex: '#111827',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Kedokteran (S.Ked.) / Sarjana Gizi (S.Gz.)',
  },
  {
    code: 'SSMI',
    name: 'Sekolah Sains Data, Matematika, dan Informatika',
    englishName: 'School of Data Science, Mathematics, and Informatics',
    coverColorName: 'Terakota',
    coverHex: '#B8523A',
    inkHex: '#FFFFFF',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Komputer (S.Kom.) / Sarjana Statistika (S.Stat.)',
  },
  {
    code: 'SB',
    name: 'Sekolah Bisnis',
    englishName: 'School of Business',
    coverColorName: 'Marun',
    coverHex: '#7A1C2E',
    inkHex: '#F8D866',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Bisnis (S.Bns.)',
  },
  {
    code: 'SV',
    name: 'Sekolah Vokasi',
    englishName: 'Vocational School',
    coverColorName: 'Magenta',
    coverHex: '#B91C73',
    inkHex: '#FFFFFF',
    bindingType: 'Soft Cover',
    defaultDegree: 'Sarjana Terapan (S.Tr.)',
  },
  {
    code: 'SPS_M',
    name: 'Sekolah Pascasarjana (Magister & Magister Terapan)',
    englishName: 'Graduate School (Master & Applied Master)',
    coverColorName: 'Merah Tua',
    coverHex: '#6E1024',
    inkHex: '#F8D866',
    bindingType: 'Hard Cover',
    defaultDegree: 'Magister Sains (M.Si.) / Magister Terapan (M.Tr.)',
  },
  {
    code: 'SPS_D',
    name: 'Sekolah Pascasarjana (Doktor & Doktor Terapan)',
    englishName: 'Graduate School (Doctoral & Applied Doctoral)',
    coverColorName: 'Hitam',
    coverHex: '#18181B',
    inkHex: '#F8D866',
    bindingType: 'Hard Cover',
    defaultDegree: 'Doktor (Dr.)',
  },
];

export interface TemplateSpec {
  id: DocumentTemplateId;
  category: TemplateCategory;
  categoryLabelId: string;
  categoryLabelEn: string;
  labelId: string;
  labelEn: string;
  shortLabel: string;
  workTitleId: string;
  workTitleEn: string;
  degreeStrata: 'sarjana' | 'pascasarjana';
  wordRange: { min: number; max: number };
  usesGraphicalSummary: boolean;
  isGroup?: boolean;
  isModelII?: boolean;
  defaultFacultyCode: string;
  requiredSectionsId: { key: string; label: string; aliases: RegExp }[];
  requiredSectionsEn: { key: string; label: string; aliases: RegExp }[];
}

const COMMON_FRONT_ABSTRAK_ID = [
  { key: 'pernyataan', label: 'Pernyataan Tugas Akhir, Penggunaan AI & Hak Cipta', aliases: /pernyataan\s+mengenai|penggunaan\s+ai|pelimpahan\s+hak\s+cipta/i },
  { key: 'sorotan', label: 'Sorotan / Highlights', aliases: /^(sorotan|highlights)$/im },
  { key: 'abstrak_grafis', label: 'Abstrak Grafis & Graphical Abstract', aliases: /^(abstrak\s+grafis|graphical\s+abstract)$/im },
  { key: 'abstrak', label: 'Abstrak (ID) & Abstract (EN)', aliases: /^abstrak$/im },
  { key: 'pengesahan', label: 'Tim Penguji & Lembar Pengesahan', aliases: /disetujui\s+oleh|lembar\s+pengesahan|tim\s+penguji/i },
  { key: 'prakata', label: 'Prakata', aliases: /^(prakata|kata\s+pengantar)$/im },
  { key: 'daftar_isi', label: 'Daftar Isi', aliases: /^daftar\s+isi$/im },
];

const COMMON_FRONT_ABSTRAK_EN = [
  { key: 'pernyataan', label: 'Declaration, Use of AI & Copyright Transfer', aliases: /declaration\s+on|use\s+of\s+ai|copyright\s+transfer/i },
  { key: 'sorotan', label: 'Highlights / Sorotan', aliases: /^(highlights|sorotan)$/im },
  { key: 'abstrak_grafis', label: 'Graphical Abstract & Abstrak Grafis', aliases: /^(graphical\s+abstract|abstrak\s+grafis)$/im },
  { key: 'abstrak', label: 'Abstract (EN) & Abstrak (ID)', aliases: /^abstract$/im },
  { key: 'pengesahan', label: 'Examiner Panel & Approval Page', aliases: /approved\s+by|examiner\s+panel|acknowledged\s+by/i },
  { key: 'prakata', label: 'Preface', aliases: /^(preface|foreword)$/im },
  { key: 'daftar_isi', label: 'Table of Contents', aliases: /^table\s+of\s+contents$/im },
];

const COMMON_FRONT_RINGKASAN_ID = [
  { key: 'pernyataan', label: 'Pernyataan Tugas Akhir, Penggunaan AI & Hak Cipta', aliases: /pernyataan\s+mengenai|penggunaan\s+ai|pelimpahan\s+hak\s+cipta/i },
  { key: 'sorotan', label: 'Sorotan / Highlights', aliases: /^(sorotan|highlights)$/im },
  { key: 'ringkasan_visual', label: 'Ringkasan Visual & Graphical Summary', aliases: /^(ringkasan\s+visual|graphical\s+summary|abstrak\s+grafis|graphical\s+abstract)$/im },
  { key: 'ringkasan', label: 'Ringkasan (ID) & Summary (EN)', aliases: /^(ringkasan|summary)$/im },
  { key: 'pengesahan', label: 'Tim Penguji & Lembar Pengesahan', aliases: /disetujui\s+oleh|lembar\s+pengesahan|tim\s+penguji/i },
  { key: 'prakata', label: 'Prakata', aliases: /^(prakata|kata\s+pengantar)$/im },
  { key: 'daftar_isi', label: 'Daftar Isi', aliases: /^daftar\s+isi$/im },
];

const COMMON_FRONT_RINGKASAN_EN = [
  { key: 'pernyataan', label: 'Declaration, Use of AI & Copyright Transfer', aliases: /declaration\s+on|use\s+of\s+ai|copyright\s+transfer/i },
  { key: 'sorotan', label: 'Highlights / Sorotan', aliases: /^(highlights|sorotan)$/im },
  { key: 'ringkasan_visual', label: 'Graphical Summary & Ringkasan Visual', aliases: /^(graphical\s+summary|ringkasan\s+visual|graphical\s+abstract|abstrak\s+grafis)$/im },
  { key: 'ringkasan', label: 'Summary (EN) & Ringkasan (ID)', aliases: /^(summary|ringkasan)$/im },
  { key: 'pengesahan', label: 'Examiner Panel & Approval Page', aliases: /approved\s+by|examiner\s+panel|acknowledged\s+by/i },
  { key: 'prakata', label: 'Preface', aliases: /^(preface|foreword)$/im },
  { key: 'daftar_isi', label: 'Table of Contents', aliases: /^table\s+of\s+contents$/im },
];

const COMMON_FRONT_FLEX_ID = [
  { key: 'pernyataan', label: 'Pernyataan Tugas Akhir, Penggunaan AI & Hak Cipta', aliases: /pernyataan\s+mengenai|penggunaan\s+ai|pelimpahan\s+hak\s+cipta/i },
  { key: 'sorotan', label: 'Sorotan / Highlights', aliases: /^(sorotan|highlights)$/im },
  { key: 'abstrak_grafis', label: 'Abstrak Grafis / Ringkasan Visual', aliases: /^(abstrak\s+grafis|graphical\s+abstract|ringkasan\s+visual|graphical\s+summary)$/im },
  { key: 'abstrak_atau_ringkasan', label: 'Abstrak (S1) / Ringkasan (S2–S3)', aliases: /^(abstrak|ringkasan)$/im },
  { key: 'pengesahan', label: 'Tim Penguji & Lembar Pengesahan', aliases: /disetujui\s+oleh|lembar\s+pengesahan|tim\s+penguji/i },
  { key: 'prakata', label: 'Prakata', aliases: /^(prakata|kata\s+pengantar)$/im },
  { key: 'daftar_isi', label: 'Daftar Isi', aliases: /^daftar\s+isi$/im },
];

const COMMON_FRONT_FLEX_EN = [
  { key: 'pernyataan', label: 'Declaration, Use of AI & Copyright Transfer', aliases: /declaration\s+on|use\s+of\s+ai|copyright\s+transfer/i },
  { key: 'sorotan', label: 'Highlights / Sorotan', aliases: /^(highlights|sorotan)$/im },
  { key: 'abstrak_grafis', label: 'Graphical Abstract / Graphical Summary', aliases: /^(graphical\s+abstract|graphical\s+summary|ringkasan\s+visual)$/im },
  { key: 'abstrak_atau_ringkasan', label: 'Abstract (S1) / Summary (S2–S3)', aliases: /^(abstract|summary)$/im },
  { key: 'pengesahan', label: 'Examiner Panel & Approval Page', aliases: /approved\s+by|examiner\s+panel|acknowledged\s+by/i },
  { key: 'prakata', label: 'Preface', aliases: /^(preface|foreword)$/im },
  { key: 'daftar_isi', label: 'Table of Contents', aliases: /^table\s+of\s+contents$/im },
];

const COMMON_BACK_ID = [
  { key: 'daftar_pustaka', label: 'Daftar Pustaka', aliases: /^daftar\s+pustaka$/im },
  { key: 'riwayat_hidup', label: 'Riwayat Hidup', aliases: /^riwayat\s+hidup$/im },
];

const COMMON_BACK_EN = [
  { key: 'daftar_pustaka', label: 'References', aliases: /^references$/im },
  { key: 'riwayat_hidup', label: 'Biography / Curriculum Vitae', aliases: /^(biography|curriculum\s+vitae)$/im },
];

const THESIS_BODY_ID = [
  { key: 'pendahuluan', label: 'I PENDAHULUAN', aliases: /^(bab\s+i\b.*|i[\.\s]+)?pendahuluan$/im },
  { key: 'metode', label: 'METODE', aliases: /^(bab\s+[ivx]+\b.*|[ivx]+[\.\s]+)?(metode|metodologi)(\s+penelitian)?$/im },
  { key: 'hasil', label: 'HASIL DAN PEMBAHASAN', aliases: /^(bab\s+[ivx]+\b.*|[ivx]+[\.\s]+)?hasil\s+dan\s+pembahasan/im },
  { key: 'simpulan', label: 'SIMPULAN DAN SARAN', aliases: /^(bab\s+[ivx]+\b.*|[ivx]+[\.\s]+)?(simpulan|kesimpulan)(\s+umum)?(\s+dan\s+saran)?$/im },
];

const THESIS_BODY_EN = [
  { key: 'pendahuluan', label: 'I INTRODUCTION', aliases: /^(chapter\s+i\b.*|i[\.\s]+)?introduction$/im },
  { key: 'metode', label: 'METHODS', aliases: /^(chapter\s+[ivx]+\b.*|[ivx]+[\.\s]+)?(methods?|methodology)$/im },
  { key: 'hasil', label: 'RESULTS AND DISCUSSION', aliases: /^(chapter\s+[ivx]+\b.*|[ivx]+[\.\s]+)?results?\s+and\s+discussion/im },
  { key: 'simpulan', label: 'CONCLUSIONS AND RECOMMENDATION', aliases: /^(chapter\s+[ivx]+\b.*|[ivx]+[\.\s]+)?(general\s+)?conclusions?(\s+and\s+recommendations?)?$/im },
];

const MODEL2_BODY_ID = [
  { key: 'pendahuluan', label: 'I PENDAHULUAN', aliases: /^(bab\s+i\b.*|i[\.\s]+)?pendahuluan$/im },
  { key: 'topik', label: 'BAB TOPIK / ARTIKEL (Model II)', aliases: /(judul\s+topik|topik\s+1|artikel\s+1|iii\s+)/im },
  { key: 'pembahasan_umum', label: 'PEMBAHASAN UMUM', aliases: /pembahasan\s+umum/im },
  { key: 'simpulan', label: 'SIMPULAN UMUM DAN SARAN', aliases: /simpulan(\s+umum)?\s+dan\s+saran/im },
];

const MODEL2_BODY_EN = [
  { key: 'pendahuluan', label: 'I INTRODUCTION', aliases: /^(chapter\s+i\b.*|i[\.\s]+)?introduction$/im },
  { key: 'topik', label: 'TOPIC / MANUSCRIPT CHAPTERS (Model II)', aliases: /(topic\s+title|topic\s+1|manuscript\s+1|iii\s+)/im },
  { key: 'pembahasan_umum', label: 'GENERAL DISCUSSION', aliases: /general\s+discussion/im },
  { key: 'simpulan', label: 'GENERAL CONCLUSIONS AND RECOMMENDATION', aliases: /general\s+conclusions?/im },
];

const DESC_BODY_ID = (descRegex: RegExp, descLabel: string) => [
  { key: 'deskripsi', label: descLabel, aliases: descRegex },
  { key: 'simpulan', label: 'II SIMPULAN DAN SARAN', aliases: /simpulan\s+dan\s+saran/im },
];

const DESC_BODY_EN = (descRegex: RegExp, descLabel: string) => [
  { key: 'deskripsi', label: descLabel, aliases: descRegex },
  { key: 'simpulan', label: 'II CONCLUSIONS AND RECOMMENDATION', aliases: /conclusions?\s+and\s+recommendations?/im },
];

/**
 * All 14 Official 2026 IPB PPTA Templates from Supplement 1 (ID & EN)
 */
export const PPTA_TEMPLATES: Record<DocumentTemplateId, TemplateSpec> = {
  skripsi_saintek: {
    id: 'skripsi_saintek',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Skripsi: Rumpun Sains, Teknik & Kesehatan',
    labelEn: 'Undergraduate Thesis: Science, Engineering & Health',
    shortLabel: 'Skripsi Sain-Tek-Kes',
    workTitleId: 'SKRIPSI',
    workTitleEn: 'UNDERGRADUATE THESIS',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: false,
    defaultFacultyCode: 'FMIPA',
    requiredSectionsId: [...COMMON_FRONT_ABSTRAK_ID, ...THESIS_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_ABSTRAK_EN, ...THESIS_BODY_EN, ...COMMON_BACK_EN],
  },
  skripsi_sosek: {
    id: 'skripsi_sosek',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Skripsi: Rumpun Sosial, Ekonomi & Humaniora',
    labelEn: 'Undergraduate Thesis: Social, Economics & Humanities',
    shortLabel: 'Skripsi Sos-Eko-Hum',
    workTitleId: 'SKRIPSI',
    workTitleEn: 'UNDERGRADUATE THESIS',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: false,
    defaultFacultyCode: 'FEM',
    requiredSectionsId: [
      ...COMMON_FRONT_ABSTRAK_ID,
      THESIS_BODY_ID[0],
      { key: 'tinjauan_pustaka', label: 'II TINJAUAN PUSTAKA', aliases: /^(bab\s+[ivx]+\b.*|[ivx]+[\.\s]+)?tinjauan\s+pustaka$/im },
      ...THESIS_BODY_ID.slice(1),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_ABSTRAK_EN,
      THESIS_BODY_EN[0],
      { key: 'tinjauan_pustaka', label: 'II LITERATURE REVIEW', aliases: /^(chapter\s+[ivx]+\b.*|[ivx]+[\.\s]+)?literature\s+review$/im },
      ...THESIS_BODY_EN.slice(1),
      ...COMMON_BACK_EN,
    ],
  },
  tesis_m1: {
    id: 'tesis_m1',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Tesis Model I (Buku Utuh / Monograf)',
    labelEn: "Master's Thesis Model I (Monograph)",
    shortLabel: 'Tesis Model I',
    workTitleId: 'TESIS',
    workTitleEn: "MASTER'S THESIS",
    degreeStrata: 'pascasarjana',
    wordRange: { min: 10000, max: 40000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SPS_M',
    requiredSectionsId: [...COMMON_FRONT_RINGKASAN_ID, ...THESIS_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_RINGKASAN_EN, ...THESIS_BODY_EN, ...COMMON_BACK_EN],
  },
  tesis_m2: {
    id: 'tesis_m2',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Tesis Model II (Kumpulan Artikel / Topik)',
    labelEn: "Master's Thesis Model II (Series of Articles)",
    shortLabel: 'Tesis Model II',
    workTitleId: 'TESIS',
    workTitleEn: "MASTER'S THESIS",
    degreeStrata: 'pascasarjana',
    wordRange: { min: 10000, max: 40000 },
    usesGraphicalSummary: true,
    isModelII: true,
    defaultFacultyCode: 'SPS_M',
    requiredSectionsId: [...COMMON_FRONT_RINGKASAN_ID, ...MODEL2_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_RINGKASAN_EN, ...MODEL2_BODY_EN, ...COMMON_BACK_EN],
  },
  disertasi_m1: {
    id: 'disertasi_m1',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Disertasi Model I (Buku Utuh / Monograf)',
    labelEn: 'Dissertation Model I (Monograph)',
    shortLabel: 'Disertasi Model I',
    workTitleId: 'DISERTASI',
    workTitleEn: 'DISSERTATION',
    degreeStrata: 'pascasarjana',
    wordRange: { min: 10000, max: 40000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SPS_D',
    requiredSectionsId: [...COMMON_FRONT_RINGKASAN_ID, ...THESIS_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_RINGKASAN_EN, ...THESIS_BODY_EN, ...COMMON_BACK_EN],
  },
  disertasi_m2: {
    id: 'disertasi_m2',
    category: 'thesis',
    categoryLabelId: '1. Skripsi, Tesis & Disertasi',
    categoryLabelEn: '1. Thesis & Dissertation',
    labelId: 'Disertasi Model II (Min. 3 Artikel / Publikasi)',
    labelEn: 'Dissertation Model II (Min. 3 Articles)',
    shortLabel: 'Disertasi Model II',
    workTitleId: 'DISERTASI',
    workTitleEn: 'DISSERTATION',
    degreeStrata: 'pascasarjana',
    wordRange: { min: 10000, max: 40000 },
    usesGraphicalSummary: true,
    isModelII: true,
    defaultFacultyCode: 'SPS_D',
    requiredSectionsId: [...COMMON_FRONT_RINGKASAN_ID, ...MODEL2_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_RINGKASAN_EN, ...MODEL2_BODY_EN, ...COMMON_BACK_EN],
  },
  prototipe_software: {
    id: 'prototipe_software',
    category: 'prototype',
    categoryLabelId: '2. Prototipe',
    categoryLabelEn: '2. Prototype',
    labelId: 'Prototipe: Perangkat Lunak (Software)',
    labelEn: 'Prototype: Software',
    shortLabel: 'Perangkat Lunak',
    workTitleId: 'PERANGKAT LUNAK',
    workTitleEn: 'SOFTWARE',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SSMI',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+perangkat\s+lunak/i, 'I DESKRIPSI PERANGKAT LUNAK'),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/software\s+description/i, 'I SOFTWARE DESCRIPTION'),
      ...COMMON_BACK_EN,
    ],
  },
  prototipe_fisik: {
    id: 'prototipe_fisik',
    category: 'prototype',
    categoryLabelId: '2. Prototipe',
    categoryLabelEn: '2. Prototype',
    labelId: 'Prototipe: Prototipe Fisik',
    labelEn: 'Prototype: Physical Prototype',
    shortLabel: 'Prototipe Fisik',
    workTitleId: 'PROTOTIPE FISIK',
    workTitleEn: 'PHYSICAL PROTOTYPE',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'FTT',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+prototipe\s+fisik/i, 'I DESKRIPSI PROTOTIPE FISIK'),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/physical\s+prototype\s+description/i, 'I PHYSICAL PROTOTYPE DESCRIPTION'),
      ...COMMON_BACK_EN,
    ],
  },
  prototipe_desain: {
    id: 'prototipe_desain',
    category: 'prototype',
    categoryLabelId: '2. Prototipe',
    categoryLabelEn: '2. Prototype',
    labelId: 'Prototipe: Desain',
    labelEn: 'Prototype: Design',
    shortLabel: 'Desain',
    workTitleId: 'DESAIN',
    workTitleEn: 'DESIGN',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'FAPERTA',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+desain/i, 'I DESKRIPSI DESAIN'),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/design\s+description/i, 'I DESIGN DESCRIPTION'),
      ...COMMON_BACK_EN,
    ],
  },
  proyek_bisnis: {
    id: 'proyek_bisnis',
    category: 'project',
    categoryLabelId: '3. Proyek',
    categoryLabelEn: '3. Project',
    labelId: 'Proyek: Rencana Bisnis (Business Plan)',
    labelEn: 'Project: Business Plan',
    shortLabel: 'Rencana Bisnis',
    workTitleId: 'RENCANA BISNIS',
    workTitleEn: 'BUSINESS PLAN',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SB',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+rencana\s+bisnis/i, 'I DESKRIPSI RENCANA BISNIS'),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/business\s+plan\s+description/i, 'I BUSINESS PLAN DESCRIPTION'),
      ...COMMON_BACK_EN,
    ],
  },
  proyek_kebijakan: {
    id: 'proyek_kebijakan',
    category: 'project',
    categoryLabelId: '3. Proyek',
    categoryLabelEn: '3. Project',
    labelId: 'Proyek: Risalah Kebijakan (Policy Brief, Khusus Magister)',
    labelEn: 'Project: Policy Brief (Master Only)',
    shortLabel: 'Risalah Kebijakan',
    workTitleId: 'RISALAH KEBIJAKAN',
    workTitleEn: 'POLICY BRIEF',
    degreeStrata: 'pascasarjana',
    wordRange: { min: 10000, max: 40000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SPS_M',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+risalah\s+kebijakan/i, 'I DESKRIPSI RISALAH KEBIJAKAN'),
      COMMON_BACK_ID[0],
      { key: 'lampiran', label: 'Lampiran (Wajib untuk Risalah Kebijakan)', aliases: /^lampiran$/im },
      COMMON_BACK_ID[1],
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/policy\s+brief\s+description/i, 'I POLICY BRIEF DESCRIPTION'),
      COMMON_BACK_EN[0],
      { key: 'lampiran', label: 'Appendices (Mandatory for Policy Brief)', aliases: /^appendices$/im },
      COMMON_BACK_EN[1],
    ],
  },
  proyek_multimedia: {
    id: 'proyek_multimedia',
    category: 'project',
    categoryLabelId: '3. Proyek',
    categoryLabelEn: '3. Project',
    labelId: 'Proyek: Produk Multimedia',
    labelEn: 'Project: Multimedia Product',
    shortLabel: 'Produk Multimedia',
    workTitleId: 'PRODUK MULTIMEDIA',
    workTitleEn: 'MULTIMEDIA PRODUCT',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'SV',
    requiredSectionsId: [
      ...COMMON_FRONT_RINGKASAN_ID,
      ...DESC_BODY_ID(/deskripsi\s+produk\s+multimedia/i, 'I DESKRIPSI PRODUK MULTIMEDIA'),
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_RINGKASAN_EN,
      ...DESC_BODY_EN(/multimedia\s+product\s+description/i, 'I MULTIMEDIA PRODUCT DESCRIPTION'),
      ...COMMON_BACK_EN,
    ],
  },
  proyek_kasus: {
    id: 'proyek_kasus',
    category: 'project',
    categoryLabelId: '3. Proyek',
    categoryLabelEn: '3. Project',
    labelId: 'Proyek: Studi Kasus (Case Study)',
    labelEn: 'Project: Case Study',
    shortLabel: 'Studi Kasus',
    workTitleId: 'STUDI KASUS',
    workTitleEn: 'CASE STUDY',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: true,
    defaultFacultyCode: 'FEM',
    requiredSectionsId: [
      ...COMMON_FRONT_FLEX_ID,
      { key: 'pendahuluan', label: 'I PENDAHULUAN', aliases: /pendahuluan/im },
      { key: 'koleksi_data', label: 'KOLEKSI DATA / METODE', aliases: /(koleksi\s+data|metode)/im },
      { key: 'kasus', label: 'DESKRIPSI DAN ANALISIS KASUS', aliases: /deskripsi\s+dan\s+analisis\s+kasus/im },
      { key: 'simpulan', label: 'SIMPULAN DAN SARAN', aliases: /simpulan\s+dan\s+saran/im },
      ...COMMON_BACK_ID,
    ],
    requiredSectionsEn: [
      ...COMMON_FRONT_FLEX_EN,
      { key: 'pendahuluan', label: 'I INTRODUCTION', aliases: /introduction/im },
      { key: 'koleksi_data', label: 'DATA COLLECTION / METHODS', aliases: /(data\s+collection|methods?)/im },
      { key: 'kasus', label: 'CASE DESCRIPTION AND ANALYSIS', aliases: /case\s+description\s+and\s+analysis/im },
      { key: 'simpulan', label: 'CONCLUSIONS AND RECOMMENDATION', aliases: /conclusions?\s+and\s+recommendations?/im },
      ...COMMON_BACK_EN,
    ],
  },
  ta_kelompok: {
    id: 'ta_kelompok',
    category: 'group',
    categoryLabelId: '4. Tugas Akhir Berkelompok',
    categoryLabelEn: '4. Group Final Project',
    labelId: 'Tugas Akhir Berkelompok (Tim Mahasiswa)',
    labelEn: 'Group Final Project (Student Team)',
    shortLabel: 'TA Berkelompok',
    workTitleId: 'TUGAS AKHIR',
    workTitleEn: 'GROUP FINAL PROJECT',
    degreeStrata: 'sarjana',
    wordRange: { min: 5000, max: 20000 },
    usesGraphicalSummary: false,
    isGroup: true,
    defaultFacultyCode: 'SV',
    requiredSectionsId: [...COMMON_FRONT_ABSTRAK_ID, ...THESIS_BODY_ID, ...COMMON_BACK_ID],
    requiredSectionsEn: [...COMMON_FRONT_ABSTRAK_EN, ...THESIS_BODY_EN, ...COMMON_BACK_EN],
  },
  kolokium_sempro: {
    id: 'kolokium_sempro',
    category: 'seminar',
    categoryLabelId: '5. Pra-Sidang (Kolokium & Seminar)',
    categoryLabelEn: '5. Pre-Defense (Colloquium & Seminar)',
    labelId: 'Kolokium / Proposal Penelitian (Sempro)',
    labelEn: 'Research Proposal / Colloquium',
    shortLabel: 'Kolokium / Sempro',
    workTitleId: 'PROPOSAL PENELITIAN',
    workTitleEn: 'RESEARCH PROPOSAL',
    degreeStrata: 'sarjana',
    wordRange: { min: 2000, max: 10000 },
    usesGraphicalSummary: false,
    defaultFacultyCode: 'FMIPA',
    requiredSectionsId: [
      { key: 'pengesahan', label: 'Lembar Pengesahan Proposal', aliases: /disetujui\s+oleh|lembar\s+pengesahan/i },
      { key: 'daftar_isi', label: 'Daftar Isi', aliases: /^daftar\s+isi$/im },
      { key: 'pendahuluan', label: 'I PENDAHULUAN', aliases: /pendahuluan/im },
      { key: 'metode', label: 'METODE', aliases: /metode/im },
      { key: 'daftar_pustaka', label: 'Daftar Pustaka', aliases: /^daftar\s+pustaka$/im },
    ],
    requiredSectionsEn: [
      { key: 'pengesahan', label: 'Proposal Approval', aliases: /approved\s+by/i },
      { key: 'daftar_isi', label: 'Table of Contents', aliases: /^table\s+of\s+contents$/im },
      { key: 'pendahuluan', label: 'I INTRODUCTION', aliases: /introduction/im },
      { key: 'metode', label: 'METHODS', aliases: /methods?/im },
      { key: 'daftar_pustaka', label: 'References', aliases: /^references$/im },
    ],
  },
  makalah_semhas: {
    id: 'makalah_semhas',
    category: 'seminar',
    categoryLabelId: '5. Pra-Sidang (Kolokium & Seminar)',
    categoryLabelEn: '5. Pre-Defense (Colloquium & Seminar)',
    labelId: 'Makalah Seminar Hasil (Semhas)',
    labelEn: 'Seminar Paper (Results Seminar)',
    shortLabel: 'Makalah Semhas',
    workTitleId: 'MAKALAH SEMINAR',
    workTitleEn: 'SEMINAR PAPER',
    degreeStrata: 'sarjana',
    wordRange: { min: 2500, max: 8000 },
    usesGraphicalSummary: false,
    defaultFacultyCode: 'FMIPA',
    requiredSectionsId: [
      { key: 'abstrak', label: 'Abstrak (≤200 Kata)', aliases: /^abstrak$/im },
      ...THESIS_BODY_ID,
      { key: 'daftar_pustaka', label: 'Daftar Pustaka', aliases: /^daftar\s+pustaka$/im },
    ],
    requiredSectionsEn: [
      { key: 'abstrak', label: 'Abstract (≤200 Words)', aliases: /^abstract$/im },
      ...THESIS_BODY_EN,
      { key: 'daftar_pustaka', label: 'References', aliases: /^references$/im },
    ],
  },
};

// Unit conversions (OOXML twips: 1 inch = 1440 twips = 2.54 cm)
export const TWIPS_PER_CM = 566.929133858;
export const cmToTwips = (cm: number): number => Math.round(cm * TWIPS_PER_CM);
export const twipsToCm = (twips: number): number => Number((twips / TWIPS_PER_CM).toFixed(2));
export const ptToHalfPoints = (pt: number): number => Math.round(pt * 2);
export const halfPointsToPt = (hp: number): number => Number((hp / 2).toFixed(1));

export const PPTA_SPECS = {
  paper: {
    name: 'A4',
    widthCm: 21.0,
    heightCm: 29.7,
    widthTwips: 11906,
    heightTwips: 16838,
    toleranceCm: 0.35,
  },
  margins: {
    mirror_4333: {
      label: 'Bolak-Balik / Mirror Resmi PPTA 2026 (Dalam 4 cm, Luar/Atas/Bawah 3 cm)',
      topCm: 3.0,
      bottomCm: 3.0,
      leftCm: 4.0,
      rightCm: 3.0,
      headerCm: 2.0,
      footerCm: 2.0,
      mirror: true,
    },
    standard_4333: {
      label: 'Satu Muka Standar (Kiri 4 cm, Kanan/Atas/Bawah 3 cm)',
      topCm: 3.0,
      bottomCm: 3.0,
      leftCm: 4.0,
      rightCm: 3.0,
      headerCm: 2.0,
      footerCm: 2.0,
      mirror: false,
    },
    seminar_3333: {
      label: 'Simetris 3 cm (Makalah Seminar / Kustom; TA Kelompok tetap Dalam 4 cm via Gutter 1 cm)',
      topCm: 3.0,
      bottomCm: 3.0,
      leftCm: 3.0,
      rightCm: 3.0,
      headerCm: 2.0,
      footerCm: 2.0,
      mirror: true,
    },
  },
  spacing: {
    'final_1.0': {
      label: 'Naskah Final Resmi PPTA 2026 (Spasi 1.0 / Tunggal)',
      lineValue: 240,
      multiplier: 1.0,
    },
    'draft_1.5': {
      label: 'Draft Bimbingan (Spasi 1.5)',
      lineValue: 360,
      multiplier: 1.5,
    },
    'draft_2.0': {
      label: 'Naskah Buram (Spasi 2.0 / Ganda)',
      lineValue: 480,
      multiplier: 2.0,
    },
  },
  font: {
    primary: 'Times New Roman',
    codeFallback: 'Courier New',
    bodyPt: 12,
    chapterHeadingPt: 14,
    coverTitlePt: 14,
    tablePt: 11,
    footnotePt: 10,
  },
  indent: {
    firstLineCm: 1.0,
    firstLineTwips: 567,
    nestedStepCm: 0.5,
    nestedStepTwips: 283,
    hangingBibCm: 1.0,
    hangingBibTwips: 567,
  },
  limits2026: {
    titleMaxContentWords: 15,
    titleMaxLines: 3,
    abstractMaxWords: 200, // Official 2026 PPTA: max 200 words!
    keywordsMaxCount: 5,
    highlightsMinPoints: 3,
    highlightsMaxPoints: 5,
    highlightsMaxCharsPerPoint: 100, // Official 2026 PPTA!
    graphicalAbstractMaxTitleWords: 6, // Official 2026 PPTA!
    graphicalAbstractMinDpi: 300,
    similarityMaxPercent: 25,
    ipbLogoDiameterCm: 2.5,
    watermarkOpacityPercent: 50,
    maxHeadingLevels: 3,
  },
} as const;

// Prepositions & Conjunctions excluded from Title (15 words) & Graphical Abstract Title (6 words) count
// Aligned with official PPTA 2026 Tabel 20 (14 Indonesian function words + standard prepositions)
const STOPWORDS_TITLE = new Set([
  // ID
  'di', 'ke', 'dari', 'pada', 'dalam', 'untuk', 'bagi', 'dengan', 'oleh', 'tentang', 'terhadap',
  'dan', 'atau', 'serta', 'yang', 'sebagai', 'secara', 'melalui', 'antara', 'hingga', 'sampai',
  'tetapi', 'berdasarkan',
  // EN
  'in', 'on', 'at', 'to', 'of', 'for', 'from', 'by', 'with', 'about', 'into', 'through', 'as',
  'and', 'or', 'the', 'a', 'an', 'under', 'over', 'between', 'using',
]);

/**
 * Counts content words excluding prepositions & conjunctions per PPTA 2026 rules
 * (Title <= 15 words; Graphical Abstract title <= 6 words).
 */
export function countContentWordsExcludingPrepositions(text: string): number {
  const words = text
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9à-ÿ\s-]/gi, ' ')
    .split(/\s+/)
    .filter(Boolean);
  return words.filter((w) => !STOPWORDS_TITLE.has(w)).length;
}

export function countWords(text: string): number {
  const cleaned = text.trim();
  if (!cleaned) return 0;
  return cleaned.split(/\s+/).filter(Boolean).length;
}

export function sortKeywordsAlphabetically(raw: string): string[] {
  return raw
    .split(/[,;]/)
    .map((k) => k.trim())
    .filter(Boolean)
    .sort((a, b) => a.localeCompare(b, 'id', { sensitivity: 'base' }));
}

/**
 * Official Supplement 9 Publisher Abbreviations (PPTA IPB 2026)
 */
export const SUPPLEMENT_9_PUBLISHERS: { full: string; abbr: string }[] = [
  { full: 'Academic Press', abbr: 'Academic Pr' },
  { full: 'Addison-Wesley Publishing Company', abbr: 'Addison-Wesley' },
  { full: 'American Chemical Society', abbr: 'American Chemical Soc' },
  { full: 'American College of Physicians', abbr: 'American Coll of Physicians' },
  { full: 'American Institute of Physics', abbr: 'American Inst of Physics' },
  { full: 'American Mathematical Society', abbr: 'American Mathematical Soc' },
  { full: 'The Analytic Press, Inc', abbr: 'Analytic Pr' },
  { full: 'APS Press', abbr: 'APS Pr' },
  { full: 'Blackwell Scientific Publications, Inc', abbr: 'Blackwell Scientific' },
  { full: 'Butterworth-Heinemann', abbr: 'Butterworth-Heinemann' },
  { full: 'Cambridge University Press', abbr: 'Cambridge Univ Pr' },
  { full: 'Churchill Livingstone, Inc', abbr: 'Churchill Livingstone' },
  { full: 'Cornell University Press', abbr: 'Cornell Univ Pr' },
  { full: 'CRC Press, Inc', abbr: 'CRC Pr' },
  { full: 'David R. Godine, Publisher', abbr: 'DR. Godine' },
  { full: 'Douglas & McIntyre', abbr: 'Douglas & McIntyre' },
  { full: 'Dover Publications, Inc', abbr: 'Dover' },
  { full: 'Elsevier Science Publishing Co., Inc', abbr: 'Elsevier Science' },
  { full: 'Éditions Flammarion', abbr: 'Flammarion' },
  { full: 'Futura Publishing Co., Inc.', abbr: 'Futura' },
  { full: 'The Galileo Press', abbr: 'Galileo' },
  { full: 'Geological Society of America', abbr: 'Geological Soc of America' },
  { full: 'Graphics Press', abbr: 'Graphics Pr' },
  { full: 'Harper & Row, Publisher, Inc.', abbr: 'Harper & Row' },
  { full: 'Harvard University Press', abbr: 'Harvard Univ Pr' },
  { full: 'Henry Holt & Co., Inc.', abbr: 'Henry Holt' },
  { full: 'Inkata Press Pty Ltd', abbr: 'Inkata' },
  { full: 'International Organization for Standardization', abbr: 'ISO' },
  { full: 'Jackdaw Press', abbr: 'Jackdaw Pr' },
  { full: 'John Wiley & Sons', abbr: 'J Wiley' },
  { full: 'Jones & Bartlett Publishers, Inc.', abbr: 'Jones & Bartlett' },
  { full: 'The Keynes Press', abbr: 'Keynes' },
  { full: 'Les Éditions INSERM', abbr: 'Éditions INSERM' },
  { full: 'Little, Brown and Company', abbr: 'Little, Brown' },
  { full: 'Longman Group', abbr: 'Longman' },
  { full: 'Macmillan Publishing Co., Inc.', abbr: 'Macmillan' },
  { full: 'McGraw-Hill Book Company', abbr: 'McGraw-Hill' },
  { full: 'McGraw-Hill, Inc.', abbr: 'McGraw-Hill' },
  { full: 'Merck & Co., Inc.', abbr: 'Merck & Co' },
  { full: 'Merriam-Webster Inc., Publishers', abbr: 'Merriam-Webster' },
  { full: 'The MIT Press', abbr: 'MIT Pr' },
  { full: 'Oxford University Press', abbr: 'Oxford Univ Pr' },
  { full: 'Prentice-Hall, Inc.', abbr: 'Prentice-Hall' },
  { full: 'Routledge Chapman & Hall', abbr: 'Routledge Chapman & Hall' },
  { full: 'Sage Publications, Inc.', abbr: 'Sage' },
  { full: 'The Shoe String Press, Inc.', abbr: 'Shoe String' },
  { full: 'Sinauer Associates', abbr: 'Sinauer' },
  { full: 'Springer Publishing Company', abbr: 'Springer Publishing' },
  { full: 'Springer-Verlag', abbr: 'Springer-Verlag' },
  { full: 'The University of Chicago Press', abbr: 'Univ Chicago Pr' },
  { full: 'United States Pharmacopeial Convention', abbr: 'US Pharmacopeial Convention' },
  { full: 'Van Nostrand Reinhold Company', abbr: 'Van Nostrand Reinhold' },
  { full: 'W.B. Saunders Company', abbr: 'WB Saunders' },
  { full: 'W.H. Freeman & Company', abbr: 'WH Freeman' },
  { full: 'Williams & Wilkins', abbr: 'Williams & Wilkins' },
];

export function abbreviatePublisherSupplement9(publisher: string): string {
  const trimmed = publisher.trim();
  if (!trimmed) return '';
  const lower = trimmed.toLowerCase();
  const exact = SUPPLEMENT_9_PUBLISHERS.find(
    (p) => p.full.toLowerCase() === lower || lower.includes(p.full.toLowerCase().replace(/,\s*inc\.?$/i, '')),
  );
  if (exact) return exact.abbr;
  // Standard CSE publisher word abbreviations
  return trimmed
    .replace(/\bUniversity Press\b/gi, 'Univ Pr')
    .replace(/\bPress\b/gi, 'Pr')
    .replace(/\bPublishing\s+Company\b/gi, 'Publishing')
    .replace(/\bSociety\b/gi, 'Soc')
    .replace(/\bInstitute\b/gi, 'Inst')
    .replace(/,?\s*(Inc\.?|Ltd\.?|Co\.?|Pty\s+Ltd\.?)$/gi, '')
    .trim();
}

/**
 * Official Supplement 7 International Author Name Rules (PPTA IPB 2026)
 */
export const SUPPLEMENT_7_AUTHOR_RULES = [
  {
    origin: 'Indonesia (1 kata)',
    rule: 'Ditulis utuh tanpa singkatan inisial',
    original: 'Defina',
    bibliography: 'Defina. 2019.',
    inText: '(Defina 2019)',
  },
  {
    origin: 'Indonesia (2+ kata / nama keluarga)',
    rule: 'Kata terakhir ditempatkan di depan diikuti inisial nama depan',
    original: 'Euis Sunarti',
    bibliography: 'Sunarti E. 2024.',
    inText: '(Sunarti 2024)',
  },
  {
    origin: 'Arab / Mesir (awalan el, ibn, abdel, abdul, abu)',
    rule: 'Awalan menjadi bagian nama keluarga & dihubungkan tanda hubung (-)',
    original: 'Ali Abdel-Aziz / Ali Ibn-Saud',
    bibliography: 'Abdel-Aziz A / Ibn-Saud A.',
    inText: '(Abdel-Aziz 2023)',
  },
  {
    origin: 'Cina (nama keluarga di awal)',
    rule: 'Nama keluarga tetap di depan, diikuti inisial nama kecil',
    original: 'Go Ban Hong',
    bibliography: 'Go BH.',
    inText: '(Go 2021)',
  },
  {
    origin: 'Vietnam (nama keluarga di awal)',
    rule: 'Nama awal merupakan nama keluarga',
    original: 'Nguyen Van Tuan',
    bibliography: 'Nguyen VT.',
    inText: '(Nguyen 2022)',
  },
  {
    origin: 'India (didahului Sen atau Das)',
    rule: 'Kata Sen / Das disertakan sebagai bagian nama keluarga',
    original: 'Amartya Sen / R. Das Gupta',
    bibliography: 'Sen A / Das Gupta R.',
    inText: '(Das Gupta 2020)',
  },
  {
    origin: 'Brazil (kata "do")',
    rule: 'Kata "do" ditempatkan sebagai unsur nama keluarga',
    original: 'Virgilio E do Rosario',
    bibliography: 'do Rosario VE.',
    inText: '(do Rosario 2021)',
  },
  {
    origin: 'Belanda / Austria (van, van der, von)',
    rule: 'Jika negara diketahui (Belanda/Austria): awalan masuk nama keluarga; jika tidak diketahui: den/ten/ter/van/von tidak dipakai di depan',
    original: 'Johannes van der Waals',
    bibliography: 'van der Waals J.',
    inText: '(van der Waals 2019)',
  },
  {
    origin: 'Hungaria',
    rule: 'Nama selalu dimulai dengan nama keluarga diikuti nama kecil',
    original: 'Szent-Györgyi Albert',
    bibliography: 'Szent-Györgyi A.',
    inText: '(Szent-Györgyi 2018)',
  },
];

/**
 * Official Supplement 3: TKT / TRL 9-Level Descriptors (6 IPB Domains)
 */
export const SUPPLEMENT_3_TRL_DOMAINS = [
  { id: 'agro', label: 'Pertanian, Perikanan & Peternakan' },
  { id: 'software', label: 'Perangkat Lunak (Software)' },
  { id: 'engineering', label: 'Umum & Rekayasa (Engineering)' },
  { id: 'pharma', label: 'Farmasi' },
  { id: 'meddev', label: 'Kesehatan: Alat Kesehatan (Alkes)' },
  { id: 'vaccine', label: 'Kesehatan: Vaksin & Produk Hayati' },
] as const;

export type TrlDomainId = (typeof SUPPLEMENT_3_TRL_DOMAINS)[number]['id'];

export interface TrlLevelItem {
  level: number;
  phase: string;
  title: string;
  indicator: string;
}

export const TRL_LEVELS_BY_DOMAIN: Record<TrlDomainId, TrlLevelItem[]> = {
  agro: [
    { level: 1, phase: 'Riset Dasar', title: 'Prinsip dasar teknologi pertanian/perikanan/peternakan diteliti', indicator: 'Asumsi dasar, hukum hayati/agronomi, dan literatur ilmiah awal dirumuskan.' },
    { level: 2, phase: 'Riset Dasar', title: 'Formulasi konsep budi daya/pakan/benih/alat agro', indicator: 'Desain formulasi, perlakuan percobaan, atau konsep teknologi agro ditetapkan.' },
    { level: 3, phase: 'Riset Dasar', title: 'Bukti konsep di laboratorium / rumah kaca / skala akuarium', indicator: 'Uji awal komponen (in vitro, plot kecil, atau uji laboratorium) menunjukkan kelayakan.' },
    { level: 4, phase: 'Riset Terapan', title: 'Validasi teknologi pada skala laboratorium/terkendali', indicator: 'Integrasi formulasi/varietas/teknik teruji konsisten di kondisi terkendali (lab/greenhouse).' },
    { level: 5, phase: 'Riset Terapan', title: 'Validasi di lingkungan relevan (kebun percobaan / tambak uji)', indicator: 'Uji adaptasi terbatas pada kondisi agroekosistem mendekati lapangan nyata.' },
    { level: 6, phase: 'Riset Terapan', title: 'Demonstrasi prototipe/teknologi skala pilot atau multilokasi', indicator: 'Pengujian skala semi-komersial / uji multilokasi dengan performa terukur.' },
    { level: 7, phase: 'Pengembangan', title: 'Demonstrasi di lahan petani / peternak / pembudidaya nyata', indicator: 'Teknologi dioperasikan bersama pengguna akhir di lingkungan produksi sebenarnya.' },
    { level: 8, phase: 'Pengembangan', title: 'Sistem lengkap, tersertifikasi / dilepas (varietas/izin edar)', indicator: 'Uji kelayakan teknis-ekonomis, SOP budi daya/produksi, dan izin edar/pelepasan terpenuhi.' },
    { level: 9, phase: 'Komersialisasi', title: 'Teknologi teruji luas & siap adopsi komersial', indicator: 'Diproduksi dan digunakan secara komersial di lapangan secara berkelanjutan.' },
  ],
  software: [
    { level: 1, phase: 'Riset Dasar', title: 'Prinsip dasar algoritma, model komputasi, atau arsitektur diteliti', indicator: 'Kajian literatur, formulasi matematis/logika komputasi, dan definisi masalah selesai.' },
    { level: 2, phase: 'Riset Dasar', title: 'Formulasi konsep aplikasi, arsitektur sistem & spesifikasi awal', indicator: 'Diagram arsitektur, alur data, wireframe/mockup, dan pemilihan stack teknologi tersusun.' },
    { level: 3, phase: 'Riset Dasar', title: 'Proof of Concept (PoC) modul inti atau purwarupa algoritma', indicator: 'Kode eksperimental/prototipe awal berhasil dijalankan pada dataset/skenario sintetis.' },
    { level: 4, phase: 'Riset Terapan', title: 'Validasi modul terintegrasi di lingkungan pengembangan (dev/lab)', indicator: 'Unit test & integration test antar modul berjalan konsisten di server lokal/staging.' },
    { level: 5, phase: 'Riset Terapan', title: 'Validasi aplikasi beta pada lingkungan/data mendekati operasional', indicator: 'Uji beban, keamanan dasar, dan pengujian menggunakan data nyata terbatas (UAT awal).' },
    { level: 6, phase: 'Riset Terapan', title: 'Demonstrasi sistem end-to-end (Beta / Pilot Deployment)', indicator: 'Aplikasi ter-deploy di lingkungan cloud/staging relevan dan diuji sekelompok pengguna pilot.' },
    { level: 7, phase: 'Pengembangan', title: 'Demonstrasi operasional langsung di lingkungan pengguna nyata', indicator: 'Sistem berjalan live bersama pengguna/mitra nyata dengan pemantauan bug & performa.' },
    { level: 8, phase: 'Pengembangan', title: 'Rilis lengkap, teruji penuh (QA, keamanan, & dokumentasi final)', indicator: 'Pengujian black-box/white-box, dokumentasi API/pengguna, dan kesiapan rilis produksi tuntas.' },
    { level: 9, phase: 'Komersialisasi', title: 'Perangkat lunak beroperasi stabil di produksi (proven)', indicator: 'Digunakan aktif oleh pengguna akhir secara luas dengan pemeliharaan & rilis berkelanjutan.' },
  ],
  engineering: [
    { level: 1, phase: 'Riset Dasar', title: 'Prinsip fisika/rekayasa dasar diamati & dilaporkan', indicator: 'Kajian teoritis, prinsip mekanika/elektro/proses, dan analisis kelayakan awal.' },
    { level: 2, phase: 'Riset Dasar', title: 'Formulasi konsep desain rekayasa & spesifikasi teknis', indicator: 'Sketsa teknis, perhitungan desain awal, dan simulasi konseptual (CAD/CAE).' },
    { level: 3, phase: 'Riset Dasar', title: 'Pembuktian konsep kritis secara analitik & eksperimen bench-scale', indicator: 'Komponen kritis atau subsistem teruji secara terpisah di laboratorium.' },
    { level: 4, phase: 'Riset Terapan', title: 'Validasi breadboard / rakitan komponen di laboratorium', indicator: 'Subsistem dirakit bersama dan diuji fungsinya di lingkungan laboratorium terkendali.' },
    { level: 5, phase: 'Riset Terapan', title: 'Validasi prototipe rekayasa di lingkungan relevan/simulasi beban', indicator: 'Prototipe menyerupai bentuk akhir diuji pada kondisi suhu/beban/lingkungan relevan.' },
    { level: 6, phase: 'Riset Terapan', title: 'Demonstrasi model/prototipe fungsional skala pilot', indicator: 'Prototipe skala penuh/semi-penuh mendemonstrasikan kinerja pada lingkungan relevan.' },
    { level: 7, phase: 'Pengembangan', title: 'Demonstrasi prototipe sistem di lingkungan operasional sebenarnya', indicator: 'Alat/mesin/sistem diuji lapangan pada kondisi kerja nyata.' },
    { level: 8, phase: 'Pengembangan', title: 'Sistem lengkap terkualifikasi (uji standar, SNI, & keselamatan)', indicator: 'Lulus uji keandalan, keselamatan kerja, manufakturabilitas, dan dokumentasi teknis.' },
    { level: 9, phase: 'Komersialisasi', title: 'Sistem rekayasa terbukti beroperasi komersial (proven)', indicator: 'Siap produksi massal / digunakan rutin dalam operasi industri.' },
  ],
  pharma: [
    { level: 1, phase: 'Riset Dasar', title: 'Identifikasi target biologis & kajian senyawa aktif awal', indicator: 'Telaah literatur farmakologi, mekanisme kerja, dan hipotesis kandidat senyawa aktif.' },
    { level: 2, phase: 'Riset Dasar', title: 'Formulasi konsep kandidat obat / sediaan farmasi', indicator: 'Seleksi kandidat senyawa (in silico/skrining awal) dan rancangan bentuk sediaan.' },
    { level: 3, phase: 'Riset Dasar', title: 'Uji aktivitas awal (in vitro / skrining farmakologi & toksisitas awal)', indicator: 'Bukti efikasi & profil keamanan awal kandidat senyawa pada skala laboratorium.' },
    { level: 4, phase: 'Riset Terapan', title: 'Optimasi formulasi & uji praklinik awal (in vivo skala lab)', indicator: 'Stabilitas sediaan awal dan pembuktian aktivitas pada hewan coba terkendali.' },
    { level: 5, phase: 'Riset Terapan', title: 'Uji praklinik lanjutan (toksisitas, farmakokinetik, standar GLP)', indicator: 'Data keamanan praklinik & standarisasi bahan baku sesuai kaidah CPOB/GLP.' },
    { level: 6, phase: 'Riset Terapan', title: 'Produksi skala pilot & uji klinik fase I (keamanan pada manusia)', indicator: 'Batch skala pilot tervalidasi dan uji keamanan awal sesuai regulasi.' },
    { level: 7, phase: 'Pengembangan', title: 'Uji klinik fase II (efikasi & dosis optimal pada pasien)', indicator: 'Pembuktian efektivitas klinis dan rentang dosis aman pada populasi target.' },
    { level: 8, phase: 'Pengembangan', title: 'Uji klinik fase III & registrasi izin edar (BPOM)', indicator: 'Data klinis skala luas, validasi proses produksi komersial, dan pengajuan izin edar.' },
    { level: 9, phase: 'Komersialisasi', title: 'Produk farmasi beredar & pemantauan pascapemasaran (Fase IV)', indicator: 'Memiliki izin edar resmi, diproduksi CPOB, dan dipantau farmakovigilans.' },
  ],
  meddev: [
    { level: 1, phase: 'Riset Dasar', title: 'Prinsip dasar teknologi alat kesehatan (alkes) dirumuskan', indicator: 'Identifikasi kebutuhan klinis dan prinsip fisika/biomedis yang mendasari alat.' },
    { level: 2, phase: 'Riset Dasar', title: 'Formulasi konsep desain alkes & klasifikasi risiko', indicator: 'Desain konseptual, spesifikasi klinis awal, dan identifikasi kelas risiko alkes.' },
    { level: 3, phase: 'Riset Dasar', title: 'Proof of Concept sensor/komponen biomedis di laboratorium', indicator: 'Uji fungsi komponen utama dengan phantom atau sampel simulasi.' },
    { level: 4, phase: 'Riset Terapan', title: 'Validasi prototipe alkes di laboratorium (uji akurasi & keamanan listrik)', indicator: 'Integrasi perangkat keras/lunak alkes teruji presisi di lingkungan laboratorium.' },
    { level: 5, phase: 'Riset Terapan', title: 'Validasi biokompatibilitas / uji praklinik & simulasi klinis relevan', indicator: 'Uji standar keselamatan (IEC/ISO 13485) dan uji kinerja pada model relevan.' },
    { level: 6, phase: 'Riset Terapan', title: 'Demonstrasi prototipe pra-produksi di fasilitas uji klinis terbatas', indicator: 'Evaluasi klinis terbatas oleh tenaga medis dengan unit prototipe standar.' },
    { level: 7, phase: 'Pengembangan', title: 'Uji klinis alkes pada lingkungan rumah sakit/klinik nyata', indicator: 'Pengujian keamanan & efektivitas langsung pada pasien sesuai protokol etik.' },
    { level: 8, phase: 'Pengembangan', title: 'Sertifikasi CPAKB, uji kalibrasi & izin edar Kemenkes', indicator: 'Lulus uji mutu, kalibrasi resmi, dan memenuhi syarat registrasi izin edar alkes.' },
    { level: 9, phase: 'Komersialisasi', title: 'Alat kesehatan diproduksi & digunakan luas di layanan kesehatan', indicator: 'Terdaftar resmi, beredar komersial, dengan layanan purna jual & vigilancia.' },
  ],
  vaccine: [
    { level: 1, phase: 'Riset Dasar', title: 'Identifikasi antigen/patogen target & prinsip imunologi dasar', indicator: 'Karakterisasi genom/protein target dan mekanisme respon imun yang diharapkan.' },
    { level: 2, phase: 'Riset Dasar', title: 'Desain kandidat vaksin / produk hayati & pemilihan platform', indicator: 'Konsep konstruk antigen, adjuvan, dan sistem ekspresi ditetapkan.' },
    { level: 3, phase: 'Riset Dasar', title: 'Ekspresi & uji imunogenisitas awal skala laboratorium', indicator: 'Kandidat vaksin/produk hayati berhasil diproduksi lab dan diuji in vitro/awal.' },
    { level: 4, phase: 'Riset Terapan', title: 'Uji praklinik imunogenisitas & proteksi pada hewan model', indicator: 'Respon antibodi/seluler dan uji tantang awal menunjukkan efikasi kandidat.' },
    { level: 5, phase: 'Riset Terapan', title: 'Uji toksisitas praklinik GLP & pengembangan proses hulu-hilir', indicator: 'Konsistensi produksi skala lab-pilot dan profil keamanan praklinik terverifikasi.' },
    { level: 6, phase: 'Riset Terapan', title: 'Produksi batch GMP & uji klinik fase I (keamanan & imunogenisitas)', indicator: 'Batch klinis memenuhi standar CPOB/GMP dan aman pada relawan sehat.' },
    { level: 7, phase: 'Pengembangan', title: 'Uji klinik fase II (dosis, jadwal imunisasi & respon imun)', indicator: 'Penentuan formulasi & dosis optimal pada kelompok uji lebih luas.' },
    { level: 8, phase: 'Pengembangan', title: 'Uji klinik fase III (efikasi protektif) & registrasi izin edar', indicator: 'Pembuktian efikasi skala besar dan pelulusan lot (lot release) otoritas regulasi.' },
    { level: 9, phase: 'Komersialisasi', title: 'Vaksin/produk hayati beredar resmi & surveilans pascapemasaran', indicator: 'Izin edar aktif, distribusi rantai dingin terjamin, dan pemantauan KIPI berjalan.' },
  ],
};

export const TRL_LEVELS = TRL_LEVELS_BY_DOMAIN.agro;

/**
 * Official PPTA 2026 Multistrata TKT Targets:
 * - General Prototypes (Tabel 5 PDF): S1/S1T min TKT 3-4; S2/S2T min TKT 4-5; S3/S3T min TKT 5-6.
 * - Software Prototypes (Bab III §3.2.3.2 PDF): S1/S1T TKT 4-6; S2/S2T TKT 6-8; S3/S3T TKT 8-9.
 */
export interface TrlStrataTarget {
  strata: 'S1 / S1 Terapan' | 'S2 / S2 Terapan' | 'S3 / S3 Terapan';
  minLevel: number;
  maxLevel: number;
  note: string;
}

export function getTrlTargetsForDomain(domain: TrlDomainId): TrlStrataTarget[] {
  if (domain === 'software') {
    return [
      { strata: 'S1 / S1 Terapan', minLevel: 4, maxLevel: 6, note: 'Uji lab/simulasi & uji lapangan sederhana (Bab III §3.2.3.2)' },
      { strata: 'S2 / S2 Terapan', minLevel: 6, maxLevel: 8, note: 'Validasi ketat & lingkungan operasional terbatas (Bab III §3.2.3.2)' },
      { strata: 'S3 / S3 Terapan', minLevel: 8, maxLevel: 9, note: 'Uji skala industri & siap implementasi nyata (Bab III §3.2.3.2)' },
    ];
  }
  return [
    { strata: 'S1 / S1 Terapan', minLevel: 3, maxLevel: 4, note: 'Proof of concept, uji fungsional lab/in-vitro (Tabel 5)' },
    { strata: 'S2 / S2 Terapan', minLevel: 4, maxLevel: 5, note: 'Validasi skala lab, lingkungan terbatas/in-vivo (Tabel 5)' },
    { strata: 'S3 / S3 Terapan', minLevel: 5, maxLevel: 6, note: 'Uji operasional, efikasi, & invensi berdampak luas (Tabel 5)' },
  ];
}

export type ReferenceType =
  | 'journal'
  | 'book'
  | 'proceeding'
  | 'thesis'
  | 'website'
  | 'patent'
  | 'newspaper'
  | 'legal';

export const PPTA_THESIS_DESCRIPTORS = [
  'skripsi',
  'tesis',
  'disertasi',
  'prototipe fisik',
  'desain',
  'perangkat lunak',
  'rencana bisnis',
  'produk multimedia',
  'risalah kebijakan',
  'studi kasus',
] as const;

export interface ReferenceEntry {
  id: string;
  type: ReferenceType;
  authors: string;
  year: string;
  title: string;
  source: string;
  city?: string;
  volume?: string;
  issue?: string;
  pages?: string;
  doiOrUrl?: string;
  accessedDate?: string;
  thesisDescriptor?: string;
}

export function formatAuthorListCSE(rawAuthors: string): string {
  const parts = rawAuthors
    .split(/[;,]/)
    .map((a) => a.trim())
    .filter((a) => a.length > 0 && !/^anonim$/i.test(a));
  // PPTA IPB 2026 Bab VII §7.2.5b: "Nama penulis tidak boleh ditulis sebagai 'anonim'"
  if (parts.length === 0) return '';
  // PPTA IPB 2026 Bab VII §7.2.1.1 & official .dotx templates: >5 authors -> first 5 + ", et al."
  if (parts.length > 5) {
    return `${parts.slice(0, 5).join(', ')}, et al.`;
  }
  return parts.join(', ');
}

export function formatInTextCitationCSE(
  rawAuthors: string,
  year: string,
  lang: DocumentLanguage = 'id',
  fallbackTitle?: string,
): string {
  const parts = rawAuthors
    .split(/[;,]/)
    .map((a) => a.trim())
    .filter((a) => a.length > 0 && !/^anonim$/i.test(a));
  const y = year.trim() || '2025';
  if (parts.length === 0) {
    const firstWord = (fallbackTitle || '').trim().split(/\s+/)[0] || 'Judul';
    return `(${firstWord}... ${y})`;
  }
  const surname = (a: string) => a.split(/\s+/)[0];
  if (parts.some((p) => /^et\s*al\.?$/i.test(p)) || /\bet\s+al\.?\b/i.test(rawAuthors)) {
    return `(${surname(parts[0])} et al. ${y})`;
  }
  if (parts.length === 1) return `(${surname(parts[0])} ${y})`;
  if (parts.length === 2) {
    const conj = lang === 'id' ? 'dan' : 'and';
    return `(${surname(parts[0])} ${conj} ${surname(parts[1])} ${y})`;
  }
  return `(${surname(parts[0])} et al. ${y})`;
}

export function formatBibliographyCSE(
  ref: ReferenceEntry,
  lang: DocumentLanguage = 'id',
  autoAbbreviatePublisher = true,
): {
  plain: string;
  segments: { text: string; italic?: boolean }[];
} {
  const cleanAuthors = formatAuthorListCSE(ref.authors).replace(/\.$/, '');
  const year = ref.year.trim() || '2025';
  const title = ref.title.trim().replace(/\.$/, '');
  const rawSource = ref.source.trim().replace(/\.$/, '');
  const source =
    ref.type === 'book' && autoAbbreviatePublisher
      ? abbreviatePublisherSupplement9(rawSource)
      : rawSource;
  const pagesEnDash = ref.pages ? ref.pages.trim().replace(/(\d)\s*-\s*(\d)/g, '$1–$2') : '';
  const segments: { text: string; italic?: boolean }[] = [];

  // Special PPTA 2026 Bab VII §7.2.5f: Legal document starts with legal document name + year
  if (ref.type === 'legal') {
    const prefix = cleanAuthors ? `${cleanAuthors} ` : '';
    segments.push({ text: `${prefix}${title}. ${year}.` });
    return {
      plain: segments.map((s) => s.text).join(''),
      segments,
    };
  }

  // Special PPTA 2026 Bab VII §7.2.5a: Patent
  if (ref.type === 'patent') {
    const inventorLabel = lang === 'id' ? 'penemu' : 'inventor';
    const holderPart = rawSource ? `; ${rawSource}` : '';
    const authorPart = cleanAuthors ? `${cleanAuthors}, ${inventorLabel}${holderPart}. ` : '';
    const pubDate = ref.accessedDate ? `${year} ${ref.accessedDate.trim()}` : year;
    const patentNo = ref.doiOrUrl ? ` ${ref.doiOrUrl.trim().replace(/\.$/, '')}.` : '';
    segments.push({ text: `${authorPart}${pubDate}. ${title}.${patentNo}` });
    return {
      plain: segments.map((s) => s.text).join(''),
      segments,
    };
  }

  // Special PPTA 2026 Bab VII §7.2.5b-d: Newspaper (print with/without author or online)
  if (ref.type === 'newspaper') {
    const pubDate = ref.volume ? `${year} ${ref.volume.trim()}` : year;
    if (cleanAuthors) {
      segments.push({ text: `${cleanAuthors}. ${pubDate}. ${title}. ` });
    } else {
      // No author -> title leads (NEVER "Anonim")
      segments.push({ text: `${title}. ${pubDate}. ` });
    }
    if (rawSource) {
      segments.push({ text: rawSource, italic: true });
      segments.push({ text: '.' });
    }
    const sectionPart = ref.issue ? ` ${ref.issue.trim()}` : '';
    const pagePart = pagesEnDash ? `:${pagesEnDash}` : '';
    if (sectionPart || pagePart) {
      segments.push({ text: `${sectionPart}${pagePart}.` });
    }
    if (ref.doiOrUrl) {
      const accessPart = ref.accessedDate
        ? ` [${lang === 'id' ? 'diakses' : 'accessed on'} ${ref.accessedDate.trim()}].`
        : '';
      segments.push({ text: `${accessPart} ${ref.doiOrUrl.trim()}.` });
    }
    return {
      plain: segments.map((s) => s.text).join(''),
      segments,
    };
  }

  // No-author rule (Bab VII §7.2.1.8 & §7.2.5b): Title leads when authors are empty
  const hasAuthor = cleanAuthors.length > 0;
  if (hasAuthor) {
    const etAlIdx = cleanAuthors.toLowerCase().indexOf('et al.');
    if (etAlIdx >= 0) {
      segments.push({ text: cleanAuthors.slice(0, etAlIdx) });
      segments.push({ text: 'et al.', italic: true });
      segments.push({ text: ` ${year}. ` });
    } else {
      segments.push({ text: `${cleanAuthors}. ${year}. ` });
    }
  } else {
    segments.push({ text: `${title}. ${year}. ` });
  }

  if (ref.type === 'journal') {
    if (hasAuthor) segments.push({ text: `${title}. ` });
    segments.push({ text: source, italic: true });
    let loc = '';
    if (ref.volume) {
      loc += ` ${ref.volume}`;
      if (ref.issue) loc += `(${ref.issue})`;
    }
    if (pagesEnDash) loc += `:${pagesEnDash}`;
    loc = loc ? `.${loc}.` : '.';
    if (ref.doiOrUrl) {
      loc += ` doi:${ref.doiOrUrl.replace(/^https?:\/\/(dx\.)?doi\.org\//i, '').replace(/^doi:\s*/i, '')}.`;
    }
    segments.push({ text: loc });
  } else if (ref.type === 'book') {
    // PPTA 2026: book title italic, NO place of publication!
    if (hasAuthor) {
      segments.push({ text: title, italic: true });
      segments.push({ text: `. ${source}.` });
    } else {
      segments.push({ text: `${source}.` });
    }
  } else if (ref.type === 'proceeding') {
    segments.push({ text: `${hasAuthor ? `${title}. ` : ''}${lang === 'id' ? 'Di dalam' : 'In'}: ` });
    segments.push({ text: source, italic: true });
    const cityPart = ref.city ? `; ${ref.city.trim()}` : '';
    const pagesPart = pagesEnDash ? `. ${lang === 'id' ? 'hlm' : 'p'} ${pagesEnDash}` : '';
    const accessPart =
      ref.doiOrUrl && ref.accessedDate
        ? `; [${lang === 'id' ? 'diakses' : 'accessed on'} ${ref.accessedDate}]. ${ref.doiOrUrl}`
        : '';
    segments.push({ text: `${cityPart}${pagesPart}${accessPart}.` });
  } else if (ref.type === 'thesis') {
    // PPTA 2026 §7.2.4: supports all 10 final-work descriptors & KEEPS place of publication
    const descriptor =
      ref.thesisDescriptor?.trim() || (lang === 'id' ? 'skripsi' : 'undergraduate thesis');
    if (hasAuthor) {
      segments.push({ text: `${title} [${descriptor}]. ` });
    } else {
      segments.push({ text: `[${descriptor}]. ` });
    }
    const cityPart = ref.city ? `${ref.city.trim().replace(/\s*\(ID\)\s*$/i, '')}: ` : 'Bogor: ';
    segments.push({
      text: `${cityPart}${source || (lang === 'id' ? 'Institut Pertanian Bogor' : 'IPB University')}.`,
    });
  } else {
    segments.push({ text: `${hasAuthor ? `${title} ` : ''}[Internet]. ` });
    if (ref.accessedDate) {
      segments.push({
        text: `[${lang === 'id' ? 'diakses' : 'accessed on'} ${ref.accessedDate}]. `,
      });
    }
    if (source) segments.push({ text: `${source}. ` });
    if (ref.doiOrUrl) {
      segments.push({ text: `${ref.doiOrUrl}.` });
    }
  }

  return {
    plain: segments.map((s) => s.text).join(''),
    segments,
  };
}
