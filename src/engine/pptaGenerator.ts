import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  NumberFormat,
  Packer,
  PageNumber,
  Paragraph,
  SectionType,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import {
  PptaTableSpec,
  buildPptaTableDocxNodes,
  normalizeTableCaptionPpta,
} from './abstractAndTableGen';
import {
  DocumentLanguage,
  DocumentTemplateId,
  IPB_FACULTIES,
  MarginMode,
  PPTA_SPECS,
  PPTA_TEMPLATES,
  PresentationMode,
  ReferenceEntry,
  SpacingMode,
  cmToTwips,
  formatBibliographyCSE,
  ptToHalfPoints,
  sortKeywordsAlphabetically,
} from './pptaRules';

export interface ChapterContent {
  id: string;
  roman: string;
  title: string;
  subchapters: {
    id: string;
    number: string;
    title: string;
    body: string;
  }[];
}

export interface GroupMember {
  id: string;
  name: string;
  nim: string;
}

export interface AttachedPptaTable extends PptaTableSpec {
  id: string;
  targetChapterHint: 'hasil' | 'metode' | 'pendahuluan';
}

export interface PptaTemplateData {
  language: DocumentLanguage;
  templateId: DocumentTemplateId;
  presentationMode: PresentationMode;
  facultyCode: string;
  department: string;
  studyProgram: string;
  degreeName: string;
  titleId: string;
  titleEn: string;
  authorName: string;
  nim: string;
  groupMembers: GroupMember[];
  year: string;
  graduationMonthYear: string;
  examDate: string;
  // 2026 AI Declaration
  usedAi: boolean;
  aiToolsUsed: string;
  aiUsageReason: string;
  // Examiners (Even page facing Approval)
  examiner1Name: string;
  examiner2Name: string;
  // Supervisors & Signatories
  supervisor1Name: string;
  supervisor1Nip: string;
  supervisor2Name: string;
  supervisor2Nip: string;
  headOfProdiName: string;
  headOfProdiNip: string;
  showSecondOfficial?: boolean;
  headOfDeptName: string;
  headOfDeptNip: string;
  headOfDeptTitle: string;
  // Layout options
  spacingMode: SpacingMode;
  marginMode: MarginMode;
  includeTinjauanPustaka: boolean;
  // 2026 Sorotan / Highlights (3-5 points, <=100 chars each)
  highlightsId: string[];
  highlightsEn: string[];
  // 2026 Graphical Abstract / Graphical Summary (title <=6 content words)
  graphicalAbstractTitleId: string;
  graphicalAbstractTitleEn: string;
  // Abstract (<=200 words in 2026!) & Ringkasan (max 2 pages for Tesis/Disertasi/Prototipe/Proyek)
  abstractId: string;
  keywordsId: string;
  abstractEn: string;
  keywordsEn: string;
  ringkasanId?: string;
  ringkasanEn?: string;
  prakata: string;
  chapters: ChapterContent[];
  tables?: AttachedPptaTable[];
  references: ReferenceEntry[];
  biography: string;
}

/**
 * Generates exact official 2026 chapter & numbered subchapter templates for ALL 14 templates in ID & EN!
 */
export function getDefaultChaptersForTemplate(
  templateId: DocumentTemplateId,
  lang: DocumentLanguage,
  includeTinjauanPustaka: boolean,
): ChapterContent[] {
  const isEn = lang === 'en';
  const romans = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII'];

  // PROTOTYPE & PROJECT 2-CHAPTER TEMPLATES (exact Suplemen 1 PPTA 2026)
  if (templateId === 'prototipe_software') {
    return [
      {
        id: 'desc-software',
        roman: 'I',
        title: isEn ? 'SOFTWARE DESCRIPTION' : 'DESKRIPSI PERANGKAT LUNAK',
        subchapters: [
          { id: 's1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'This section explains the practical and scientific urgency behind developing the software prototype based on prior studies (Wijaya 2024).' : 'Latar belakang berisi penjelasan permasalahan yang melatarbelakangi pengembangan perangkat lunak berdasarkan telaah pustaka mutakhir (Wijaya 2024).' },
          { id: 's2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Formulate the specific system gaps and technical challenges addressed by this software.' : 'Rumusan masalah memuat pernyataan ringkas mengenai kesenjangan teknis yang diselesaikan oleh perangkat lunak.' },
          { id: 's3', number: '1.3', title: isEn ? 'Objectives and Targets' : 'Tujuan dan Sasaran', body: isEn ? 'Develop, implement, and validate a measurable software solution for target users.' : 'Mengembangkan, mengimplementasikan, dan menguji perangkat lunak terukur menggunakan kata kerja operasional (hindari kata mengetahui/memahami).' },
          { id: 's4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Provide practical impact for stakeholders and enrich applied informatics literature.' : 'Memberikan kontribusi nyata bagi pemangku kepentingan serta menambah khasanah ipteks.' },
          { id: 's5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Define the functional boundaries, platform scope, and non-covered aspects of the software.' : 'Lingkup kerja, batasan platform, dan aspek yang tidak dibahas dalam pengembangan perangkat lunak.' },
          { id: 's6', number: '1.6', title: isEn ? 'Software Development Methodology' : 'Metode Pengembangan Perangkat Lunak', body: isEn ? 'Describe the SDLC model (e.g., Agile/Scrum), system architecture, technology stack, and testing pipeline (Santoso et al. 2023).' : 'Penjelasan tahapan perancangan, implementasi, model pengembangan (misalnya Agile/Waterfall), arsitektur sistem, serta teknologi yang diterapkan (Santoso et al. 2023).' },
          { id: 's7', number: '1.7', title: isEn ? 'Description and Claim of Software Superiority' : 'Uraian dan Klaim Keunggulan Perangkat Lunak', body: isEn ? 'Present the core features, comparative benchmarks, and measurable advantages over existing tools.' : 'Paparkan fitur unggulan, perbandingan performa dengan sistem serupa, serta klaim kebaruan perangkat lunak.' },
          { id: 's8', number: '1.8', title: isEn ? 'Conceptual Specifications and Indicators' : 'Spesifikasi Konseptual/Indikator', body: isEn ? 'Detail the functional/non-functional specifications, API contracts, and TRL (TKT) readiness indicators.' : 'Rincian spesifikasi fungsional/nonfungsional, indikator keberhasilan, serta tingkat kesiapan teknologi (TKT Perangkat Lunak).' },
          { id: 's9', number: '1.9', title: isEn ? 'Validation' : 'Validasi', body: isEn ? 'Present black-box, usability (SUS), and performance validation results from target user trials.' : 'Hasil pengujian fungsional, uji kebergunaan bersama pengguna sasaran, serta validasi performa sistem.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'The software prototype satisfies all functional specifications and passed validation benchmarks.' : 'Perangkat lunak yang dikembangkan berhasil memenuhi spesifikasi konseptual dan lulus pengujian validasi.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Future iterations may extend cloud integration and broader field deployment.' : 'Pengembangan lanjutan disarankan mencakup perluasan integrasi dan pengujian skala operasional penuh.' },
        ],
      },
    ];
  }

  if (templateId === 'prototipe_fisik') {
    return [
      {
        id: 'desc-physical',
        roman: 'I',
        title: isEn ? 'PHYSICAL PROTOTYPE DESCRIPTION' : 'DESKRIPSI PROTOTIPE FISIK',
        subchapters: [
          { id: 'p1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Explain the engineering gap driving the physical prototype design (Wijaya 2024).' : 'Menjelaskan urgensi teknis dan ilmiah pembuatan prototipe fisik berdasarkan penelitian terdahulu (Wijaya 2024).' },
          { id: 'p2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'State the core engineering problem solved by the physical prototype.' : 'Pernyataan ringkas mengenai kendala mekanis, material, atau kinerja yang dipecahkan.' },
          { id: 'p3', number: '1.3', title: isEn ? 'Objectives' : 'Tujuan', body: isEn ? 'Design, fabricate, and validate a functional physical prototype.' : 'Merancang, memfabrikasi, dan memvalidasi kinerja prototipe fisik sesuai target rancangan.' },
          { id: 'p4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Expected engineering and practical benefits for industry and society.' : 'Kegunaan praktis dan kontribusi rekayasa bagi masyarakat maupun industri terkait.' },
          { id: 'p5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Operating boundaries, dimensions, and testing constraints.' : 'Batasan dimensi, kapasitas kerja, dan kondisi pengujian prototipe.' },
          { id: 'p6', number: '1.6', title: isEn ? 'Physical Prototype Development Method' : 'Metode Pengembangan Prototipe Fisik', body: isEn ? 'Detail CAD modeling, material selection, fabrication, and assembly stages.' : 'Tahapan perancangan desain teknik, pemilihan material, fabrikasi, serta perakitan komponen.' },
          { id: 'p7', number: '1.7', title: isEn ? 'Description and Claim of Superiority' : 'Uraian dan Klaim Keunggulan Prototipe Fisik', body: isEn ? 'Summarize design innovations and performance superiority over baseline devices.' : 'Penjelasan cara kerja alat dan klaim keunggulan dibanding teknologi pembanding.' },
          { id: 'p8', number: '1.8', title: isEn ? 'Technical Specifications' : 'Spesifikasi Teknis', body: isEn ? 'Include dimensions, power rating, capacity, tolerances, and TKT/TRL level (Suplemen 3).' : 'Uraian dimensi, kapasitas kerja (mis. 25 kg, suhu 20 °C), daya, serta capaian TKT (Suplemen 3).' },
          { id: 'p9', number: '1.9', title: isEn ? 'Testing and Validation Results' : 'Hasil Uji dan Validasi', body: isEn ? 'Present laboratory and field performance test measurements.' : 'Hasil pengujian kinerja fungsional, efisiensi, dan validasi operasional di lingkungan relevan.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'The fabricated prototype met the targeted technical specifications.' : 'Prototipe fisik yang dibuat telah memenuhi seluruh spesifikasi teknis yang ditargetkan.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Further durability testing and cost optimization are recommended for mass production.' : 'Disarankan uji ketahanan jangka panjang dan optimasi biaya material sebelum tahap komersialisasi.' },
        ],
      },
    ];
  }

  if (templateId === 'prototipe_desain') {
    return [
      {
        id: 'desc-design',
        roman: 'I',
        title: isEn ? 'DESIGN DESCRIPTION' : 'DESKRIPSI DESAIN',
        subchapters: [
          { id: 'd1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Contextual background of the landscape/architectural/product design problem (Wijaya 2024).' : 'Latar belakang urgensi perancangan desain tapak/arsitektur/produk (Wijaya 2024).' },
          { id: 'd2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Core spatial, aesthetic, or functional design issues.' : 'Permasalahan spasial, fungsional, dan estetika yang dijawab melalui desain.' },
          { id: 'd3', number: '1.3', title: isEn ? 'Objectives and Targets' : 'Tujuan dan Sasaran', body: isEn ? 'Target design deliverables and spatial standards.' : 'Tujuan perancangan dan sasaran kinerja ruang/produk.' },
          { id: 'd4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Practical and environmental benefits of the design.' : 'Manfaat fungsional, ekologis, dan sosial dari hasil desain.' },
          { id: 'd5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Site boundaries and design graphic standards (PUPR 2021 — Supplement 2).' : 'Batasan wilayah perencanaan dan acuan standar kelengkapan gambar (Suplemen 2 PUPR 2021).' },
          { id: 'd6', number: '1.6', title: isEn ? 'Design Development Method' : 'Metode Pengembangan Desain', body: isEn ? 'Inventory, site analysis, synthesis, concept development, and detailed engineering drawings.' : 'Tahapan inventarisasi, analisis tapak, sintesis, konsep, hingga penyusunan gambar kerja.' },
          { id: 'd7', number: '1.7', title: isEn ? 'Description and Claim of Design Superiority' : 'Uraian dan Klaim Keunggulan Desain', body: isEn ? 'Explain key design concepts and distinguishing strengths.' : 'Uraian konsep desain utama dan klaim keunggulan rancangan.' },
          { id: 'd8', number: '1.8', title: isEn ? 'Conceptual Specifications and Indicators' : 'Spesifikasi Konseptual/Indikator', body: isEn ? 'Technical drawing specs, zoning ratios, and measurable criteria.' : 'Spesifikasi teknis ruang, proporsi zonasi, serta indikator keberhasilan desain.' },
          { id: 'd9', number: '1.9', title: isEn ? 'Validation' : 'Validasi', body: isEn ? 'Expert review and stakeholder validation of the proposed design.' : 'Hasil validasi desain oleh pakar dan pemangku kepentingan terkait.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'The design successfully integrates functional, ecological, and aesthetic criteria.' : 'Desain yang dihasilkan berhasil mengintegrasikan aspek fungsional, ekologis, dan estetika.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Recommend phased implementation following local spatial regulations.' : 'Disarankan implementasi bertahap yang selaras dengan regulasi tata ruang setempat.' },
        ],
      },
    ];
  }

  if (templateId === 'proyek_bisnis') {
    return [
      {
        id: 'desc-business',
        roman: 'I',
        title: isEn ? 'BUSINESS PLAN DESCRIPTION' : 'DESKRIPSI RENCANA BISNIS',
        subchapters: [
          { id: 'b1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Market opportunity and industry gap underpinning the business venture (Wijaya 2024).' : 'Peluang pasar dan permasalahan industri yang melatarbelakangi rencana bisnis (Wijaya 2024).' },
          { id: 'b2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Key market pain points and business model questions.' : 'Rumusan tantangan bisnis, penetrasi pasar, dan kelayakan finansial.' },
          { id: 'b3', number: '1.3', title: isEn ? 'Objectives and Targets' : 'Tujuan dan Sasaran', body: isEn ? 'Concrete revenue, market share, and operational milestones.' : 'Tujuan pengembangan usaha serta target pasar dan pertumbuhan.' },
          { id: 'b4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Economic and social value created by the business.' : 'Manfaat ekonomi, sosial, dan pemberdayaan bagi pemangku kepentingan.' },
          { id: 'b5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Geographic market, product line, and projection horizon.' : 'Batasan segmen pasar, lini produk, serta horizon proyeksi keuangan.' },
          { id: 'b6', number: '1.6', title: isEn ? 'Business Plan Development Method' : 'Metode Pengembangan Rencana Bisnis', body: isEn ? 'Business Model Canvas, market survey, SWOT, and NPV/IRR/Payback financial analysis.' : 'Metode penyusunan menggunakan Business Model Canvas, riset pasar, dan analisis kelayakan finansial (NPV, IRR, Payback Period).' },
          { id: 'b7', number: '1.7', title: isEn ? 'Business Plan Elaboration' : 'Uraian Rencana Bisnis', body: isEn ? 'Comprehensive marketing, operations, HR, risk mitigation, and 5-year financial plan.' : 'Uraian komprehensif meliputi rencana pemasaran, operasional, SDM, manajemen risiko, dan proyeksi keuangan.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'The proposed business venture is operationally and financially feasible.' : 'Rencana bisnis yang disusun dinilai layak secara pasar, operasional, dan finansial.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Prioritize early customer acquisition and strategic supply-chain partnerships.' : 'Disarankan fokus pada validasi pasar awal serta kemitraan rantai pasok strategis.' },
        ],
      },
    ];
  }

  if (templateId === 'proyek_kebijakan') {
    return [
      {
        id: 'desc-policy',
        roman: 'I',
        title: isEn ? 'POLICY BRIEF DESCRIPTION' : 'DESKRIPSI RISALAH KEBIJAKAN',
        subchapters: [
          { id: 'k1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Urgency of the public policy issue supported by empirical evidence (Wijaya 2024).' : 'Urgensi isu kebijakan publik yang didukung data empiris mutakhir (Wijaya 2024).' },
          { id: 'k2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Specific regulatory or governance gaps requiring policy intervention.' : 'Kesenjangan regulasi atau tata kelola yang memerlukan intervensi kebijakan.' },
          { id: 'k3', number: '1.3', title: isEn ? 'Objectives and Targets' : 'Tujuan dan Sasaran', body: isEn ? 'Policy objectives and primary institutional decision-makers.' : 'Tujuan penyusunan risalah kebijakan serta lembaga pengambil keputusan sasaran.' },
          { id: 'k4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Expected governance and public welfare impacts.' : 'Manfaat bagi perumusan kebijakan berbasis bukti dan kesejahteraan publik.' },
          { id: 'k5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Jurisdictional, sectoral, and temporal boundaries of the policy analysis.' : 'Batasan yurisdiksi, sektor, dan periode analisis kebijakan.' },
          { id: 'k6', number: '1.6', title: isEn ? 'Approach, Analysis, and Evidence' : 'Pendekatan yang Dilakukan/Analisis dan Bukti', body: isEn ? 'Policy analysis framework, stakeholder mapping, and supporting empirical data.' : 'Kerangka analisis kebijakan, pemetaan pemangku kepentingan, dan bukti empiris pendukung.' },
          { id: 'k7', number: '1.7', title: isEn ? 'Policy Options and Evaluation' : 'Pilihan Kebijakan dan Evaluasi', body: isEn ? 'Compare alternative policy scenarios on effectiveness, cost, and feasibility.' : 'Perbandingan opsi kebijakan berdasarkan efektivitas, efisiensi biaya, dan kelayakan implementasi.' },
          { id: 'k8', number: '1.8', title: isEn ? 'Policy Implications and Recommendations' : 'Implikasi dan Rekomendasi Kebijakan', body: isEn ? 'Actionable, prioritized policy recommendations for decision-makers.' : 'Rekomendasi kebijakan operasional yang terukur beserta implikasi penerapannya.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'Evidence-based policy reform is required to address the identified institutional bottleneck.' : 'Diperlukan penyesuaian kebijakan berbasis bukti untuk mengatasi kendala kelembagaan yang ditemukan.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Implement the recommended option through cross-agency coordination.' : 'Implementasikan opsi kebijakan terpilih melalui koordinasi lintas instansi terkait.' },
        ],
      },
    ];
  }

  if (templateId === 'proyek_multimedia') {
    return [
      {
        id: 'desc-multimedia',
        roman: 'I',
        title: isEn ? 'MULTIMEDIA PRODUCT DESCRIPTION' : 'DESKRIPSI PRODUK MULTIMEDIA',
        subchapters: [
          { id: 'm1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Communication gap addressed by the multimedia product (Wijaya 2024).' : 'Kebutuhan komunikasi visual/audiovisual yang melatarbelakangi produksi karya multimedia (Wijaya 2024).' },
          { id: 'm2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Core audience engagement and media delivery challenges.' : 'Permasalahan penyampaian pesan dan keterlibatan audiens sasaran.' },
          { id: 'm3', number: '1.3', title: isEn ? 'Objectives and Targets' : 'Tujuan dan Sasaran', body: isEn ? 'Communication objectives and target audience profile.' : 'Tujuan komunikasi produk multimedia dan profil audiens sasaran.' },
          { id: 'm4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Educational, promotional, or cultural impact of the media product.' : 'Manfaat edukatif, informatif, dan praktis produk bagi khalayak.' },
          { id: 'm5', number: '1.5', title: isEn ? 'Scope and Limitations' : 'Batasan Masalah', body: isEn ? 'Format, duration, distribution channel, and content boundaries.' : 'Batasan format media, durasi, kanal distribusi, dan cakupan materi.' },
          { id: 'm6', number: '1.6', title: isEn ? 'Creative Process Description' : 'Deskripsi Proses Kreatif', body: isEn ? 'Ideation, scriptwriting, storyboard, visual direction, and narrative structure.' : 'Tahapan perumusan ide, penulisan naskah, storyboard, serta arahan artistik.' },
          { id: 'm7', number: '1.7', title: isEn ? 'Technical Production Description' : 'Deskripsi Teknis Produksi', body: isEn ? 'Pre-production, production equipment, post-production workflow, and rendering specs.' : 'Detail praproduksi, perangkat produksi, alur pascaproduksi, dan spesifikasi keluaran.' },
          { id: 'm8', number: '1.8', title: isEn ? 'Communication Strategy' : 'Strategi yang Digunakan untuk Mencapai Tujuan Komunikasi', body: isEn ? 'Message framing, visual storytelling, and audience distribution strategy.' : 'Strategi penyampaian pesan, penceritaan visual, dan kanal publikasi.' },
          { id: 'm9', number: '1.9', title: isEn ? 'Effectiveness Evaluation Based on Audience Feedback' : 'Evaluasi terhadap Efektivitas Tugas Berdasarkan Feedback Audiens', body: isEn ? 'Analyze quantitative and qualitative audience feedback metrics.' : 'Evaluasi ketercapaian pesan berdasarkan survei dan umpan balik audiens.' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'II',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '2.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'The multimedia product effectively delivered the intended message to the target audience.' : 'Produk multimedia yang dihasilkan dinilai efektif dalam menyampaikan pesan kepada audiens sasaran.' },
          { id: 'c2', number: '2.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Expand multi-platform adaptation and accessibility subtitles.' : 'Disarankan adaptasi lintas platform serta penambahan takarir aksesibilitas.' },
        ],
      },
    ];
  }

  if (templateId === 'proyek_kasus') {
    return [
      {
        id: 'pendahuluan',
        roman: 'I',
        title: isEn ? 'INTRODUCTION' : 'PENDAHULUAN',
        subchapters: [
          { id: 'k1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Context and significance of the studied case (Wijaya 2024).' : 'Latar belakang pemilihan kasus serta signifikansinya terhadap bidang keilmuan (Wijaya 2024).' },
          { id: 'k2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Core diagnostic questions investigated in this case study.' : 'Pertanyaan inti yang dianalisis dalam studi kasus ini.' },
          { id: 'k3', number: '1.3', title: isEn ? 'Objectives' : 'Tujuan', body: isEn ? 'Analyze root causes and formulate evidence-based managerial/technical solutions.' : 'Menganalisis akar permasalahan kasus dan merumuskan solusi berbasis bukti.' },
          { id: 'k4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Contributions for the partner institution and academic reference.' : 'Manfaat praktis bagi organisasi objek kajian serta kontribusi akademik.' },
        ],
      },
      {
        id: 'tinjauan',
        roman: 'II',
        title: isEn ? 'LITERATURE REVIEW' : 'TINJAUAN PUSTAKA',
        subchapters: [
          { id: 't1', number: '2.1', title: isEn ? 'Theoretical Framework' : 'Landasan Teori', body: isEn ? 'Conceptual models applied to diagnose the case (Rahmawati and Putra 2022).' : 'Konsep dan kerangka teori yang digunakan untuk menganalisis kasus (Rahmawati dan Putra 2022).' },
        ],
      },
      {
        id: 'metode',
        roman: 'III',
        title: isEn ? 'METHODS' : 'METODE',
        subchapters: [
          { id: 'm1', number: '3.1', title: isEn ? 'Case Design and Data Collection' : 'Desain Kajian dan Pengumpulan Data', body: isEn ? 'Location, primary interviews, observation, and secondary organizational records.' : 'Lokasi kajian, wawancara narasumber, observasi lapangan, dan dokumen sekunder.' },
          { id: 'm2', number: '3.2', title: isEn ? 'Data Analysis' : 'Analisis Data', body: isEn ? 'Qualitative and quantitative analytical tools applied to the case.' : 'Teknik analisis kualitatif dan kuantitatif yang diterapkan pada data kasus.' },
        ],
      },
      {
        id: 'analisis-kasus',
        roman: 'IV',
        title: isEn ? 'CASE DESCRIPTION AND ANALYSIS' : 'DESKRIPSI DAN ANALISIS KASUS',
        subchapters: [
          { id: 'a1', number: '4.1', title: isEn ? 'Case Profile' : 'Gambaran Umum Kasus', body: isEn ? 'Detailed factual chronology and institutional context of the case.' : 'Paparan profil objek, kronologi faktual, dan konteks kelembagaan kasus.' },
          { id: 'a2', number: '4.2', title: isEn ? 'Root-Cause Analysis and Solution' : 'Analisis Akar Masalah dan Solusi', body: isEn ? 'In-depth evaluation linking empirical findings with literature (Santoso et al. 2023).' : 'Pembahasan mendalam yang mengaitkan temuan empiris kasus dengan teori (Santoso et al. 2023).' },
        ],
      },
      {
        id: 'simpulan',
        roman: 'V',
        title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
        subchapters: [
          { id: 'c1', number: '5.1', title: isEn ? 'Conclusions' : 'Simpulan', body: isEn ? 'Summarize the primary diagnostic conclusions of the case.' : 'Simpulan utama yang menjawab seluruh rumusan masalah studi kasus.' },
          { id: 'c2', number: '5.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Actionable recommendations for the case organization.' : 'Rekomendasi operasional bagi pihak pengelola kasus maupun kajian lanjutan.' },
        ],
      },
    ];
  }

  // MODEL II (TESIS / DISERTASI — RANGKAIAN ARTIKEL / TOPIK)
  if (templateId === 'tesis_m2' || templateId === 'disertasi_m2') {
    return [
      {
        id: 'pendahuluan',
        roman: 'I',
        title: isEn ? 'INTRODUCTION' : 'PENDAHULUAN',
        subchapters: [
          { id: 'i1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'Overarching research rationale uniting the series of manuscript chapters (Wijaya 2024).' : 'Payung besar latar belakang penelitian yang menyatukan seluruh topik/artikel penelitian (Wijaya 2024).' },
          { id: 'i2', number: '1.2', title: isEn ? 'Problem Statement and Novelty' : 'Rumusan Masalah dan Kebaruan', body: isEn ? 'Research questions and scientific novelty across the research series.' : 'Rumusan masalah utama serta kebaruan (novelty) rangkaian penelitian.' },
          { id: 'i3', number: '1.3', title: isEn ? 'Objectives' : 'Tujuan', body: isEn ? 'General and specific objectives mapped to each manuscript topic.' : 'Tujuan umum dan tujuan khusus yang dipetakan ke setiap topik penelitian.' },
        ],
      },
      {
        id: 'tinjauan',
        roman: 'II',
        title: isEn ? 'LITERATURE REVIEW' : 'TINJAUAN PUSTAKA',
        subchapters: [
          { id: 't1', number: '2.1', title: isEn ? 'State of the Art' : 'Perkembangan Mutakhir', body: isEn ? 'Comprehensive synthesis of current scientific literature (Rahmawati and Putra 2022).' : 'Sintesis mutakhir literatur ilmiah terkait rangkaian penelitian (Rahmawati dan Putra 2022).' },
        ],
      },
      {
        id: 'topik-1',
        roman: 'III',
        title: isEn ? 'TOPIC TITLE 1' : 'JUDUL TOPIK 1',
        subchapters: [
          { id: 't1-1', number: '3.1', title: isEn ? 'Introduction and Methods' : 'Pendahuluan dan Metode', body: isEn ? 'Specific study design and analytical methods for Topic 1 (manuscript 1).' : 'Rancangan kajian dan metode khusus untuk Topik 1 (artikel publikasi pertama).' },
          { id: 't1-2', number: '3.2', title: isEn ? 'Results and Discussion' : 'Hasil dan Pembahasan', body: isEn ? 'Empirical findings and interpretation for Topic 1 (Santoso et al. 2023).' : 'Temuan empiris dan pembahasan mendalam untuk Topik 1 (Santoso et al. 2023).' },
        ],
      },
      {
        id: 'topik-2',
        roman: 'IV',
        title: isEn ? 'TOPIC TITLE 2' : 'JUDUL TOPIK 2',
        subchapters: [
          { id: 't2-1', number: '4.1', title: isEn ? 'Introduction and Methods' : 'Pendahuluan dan Metode', body: isEn ? 'Specific study design and analytical methods for Topic 2 (manuscript 2).' : 'Rancangan kajian dan metode khusus untuk Topik 2 (artikel publikasi kedua).' },
          { id: 't2-2', number: '4.2', title: isEn ? 'Results and Discussion' : 'Hasil dan Pembahasan', body: isEn ? 'Empirical findings and interpretation for Topic 2.' : 'Temuan empiris dan pembahasan untuk Topik 2.' },
        ],
      },
      {
        id: 'topik-3',
        roman: 'V',
        title: isEn ? 'TOPIC TITLE 3' : 'JUDUL TOPIK 3',
        subchapters: [
          { id: 't3-1', number: '5.1', title: isEn ? 'Introduction and Methods' : 'Pendahuluan dan Metode', body: isEn ? 'Specific study design and analytical methods for Topic 3 (Disertasi Model II min. 3 articles).' : 'Rancangan kajian dan metode khusus untuk Topik 3 (Disertasi Model II minimal 3 artikel/publikasi).' },
          { id: 't3-2', number: '5.2', title: isEn ? 'Results and Discussion' : 'Hasil dan Pembahasan', body: isEn ? 'Empirical findings and interpretation for Topic 3.' : 'Temuan empiris dan pembahasan untuk Topik 3.' },
        ],
      },
      {
        id: 'pembahasan-umum',
        roman: 'VI',
        title: isEn ? 'GENERAL DISCUSSION' : 'PEMBAHASAN UMUM',
        subchapters: [
          { id: 'pu1', number: '6.1', title: isEn ? 'Cross-Topic Synthesis' : 'Sintesis Lintas Topik', body: isEn ? 'Integrate key discoveries across Topics 1–3 into a unified scientific contribution.' : 'Mengintegrasikan temuan lintas Topik 1–3 menjadi satu kontribusi ilmiah yang utuh.' },
        ],
      },
      {
        id: 'simpulan-umum',
        roman: 'VII',
        title: isEn ? 'GENERAL CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN UMUM DAN SARAN',
        subchapters: [
          { id: 'su1', number: '7.1', title: isEn ? 'General Conclusions' : 'Simpulan Umum', body: isEn ? 'Synthesized conclusions answering all research objectives.' : 'Simpulan menyeluruh yang menjawab seluruh tujuan rangkaian penelitian.' },
          { id: 'su2', number: '7.2', title: isEn ? 'Recommendation' : 'Saran', body: isEn ? 'Future research directions and practical policy/industry recommendations.' : 'Arahan penelitian lanjutan dan rekomendasi penerapan praktis.' },
        ],
      },
    ];
  }

  // PRE-DEFENSE PRESETS: KOLOKIUM / SEMPRO & MAKALAH SEMHAS
  if (templateId === 'kolokium_sempro') {
    return [
      {
        id: 'pendahuluan',
        roman: 'I',
        title: isEn ? 'INTRODUCTION' : 'PENDAHULUAN',
        subchapters: [
          { id: 'k1', number: '1.1', title: isEn ? 'Background' : 'Latar Belakang', body: isEn ? 'State the scientific urgency and empirical gap motivating this proposed research (Wijaya 2024).' : 'Uraikan latar belakang permasalahan serta urgensi penelitian yang diusulkan berdasarkan sumber primer mutakhir (Wijaya 2024).' },
          { id: 'k2', number: '1.2', title: isEn ? 'Problem Statement' : 'Rumusan Masalah', body: isEn ? 'Formulate concise research questions to be investigated.' : 'Rumuskan pertanyaan penelitian secara ringkas, fokus, dan terukur.' },
          { id: 'k3', number: '1.3', title: isEn ? 'Objectives' : 'Tujuan', body: isEn ? 'State measurable objectives using operational verbs.' : 'Nyatakan tujuan penelitian menggunakan kata kerja operasional terukur (hindari kata mengetahui/memahami).' },
          { id: 'k4', number: '1.4', title: isEn ? 'Benefits' : 'Manfaat', body: isEn ? 'Outline expected academic and practical contributions.' : 'Jelaskan manfaat ilmiah dan praktis dari penelitian yang diusulkan.' },
        ],
      },
      {
        id: 'tinjauan-pustaka',
        roman: 'II',
        title: isEn ? 'LITERATURE REVIEW' : 'TINJAUAN PUSTAKA',
        subchapters: [
          { id: 'tp1', number: '2.1', title: isEn ? 'Theoretical Review' : 'Landasan Teori', body: isEn ? 'Synthesize relevant literature using CSE 9th Name-Year citations (Santoso et al. 2023).' : 'Sintesis kajian pustaka mutakhir yang mendasari penelitian menggunakan sitasi CSE 9th (Santoso et al. 2023).' },
        ],
      },
      {
        id: 'metode',
        roman: 'III',
        title: isEn ? 'METHODS' : 'METODE',
        subchapters: [
          { id: 'm1', number: '3.1', title: isEn ? 'Time and Location' : 'Waktu dan Tempat', body: isEn ? 'Planned research period and laboratory/field location.' : 'Rencana waktu pelaksanaan dan lokasi penelitian di Kampus IPB Dramaga.' },
          { id: 'm2', number: '3.2', title: isEn ? 'Materials and Tools' : 'Bahan dan Alat', body: isEn ? 'Specifications of experimental materials, samples, hardware, and software.' : 'Rincian bahan pengujian, sampel, perangkat keras, dan perangkat lunak.' },
          { id: 'm3', number: '3.3', title: isEn ? 'Procedure and Data Analysis' : 'Prosedur dan Analisis Data', body: isEn ? 'Step-by-step experimental design and quantitative/qualitative analysis plan.' : 'Tahapan pelaksanaan penelitian serta rancangan analisis data kuantitatif/kualitatif.' },
        ],
      },
      {
        id: 'jadwal',
        roman: 'IV',
        title: isEn ? 'RESEARCH SCHEDULE' : 'JADWAL KEGIATAN',
        subchapters: [
          { id: 'j1', number: '4.1', title: isEn ? 'Implementation Timeline' : 'Rencana Pelaksanaan', body: isEn ? 'Month 1: Literature & preparation; Months 2–3: Data collection; Month 4: Analysis; Month 5: Seminar & final defense.' : 'Bulan 1: Studi pustaka dan persiapan; Bulan 2–3: Pengumpulan data; Bulan 4: Analisis dan evaluasi; Bulan 5: Seminar hasil dan sidang akhir.' },
        ],
      },
    ];
  }

  // STANDARD MODEL I (SKRIPSI SAIN-TEK-KES / SOS-EKO-HUM / TESIS M1 / DISERTASI M1 / TA KELOMPOK / MAKALAH SEMHAS)
  const chapters: ChapterContent[] = [
    {
      id: 'pendahuluan',
      roman: 'I',
      title: isEn ? 'INTRODUCTION' : 'PENDAHULUAN',
      subchapters: [
        {
          id: 'latar-belakang',
          number: '1.1',
          title: isEn ? 'Background' : 'Latar Belakang',
          body: isEn
            ? 'Digital transformation in tropical agriculture and life sciences demands precise, data-driven methodologies (Wijaya 2024). Recent empirical studies demonstrate that automated document quality assurance significantly reduces formatting bottlenecks in academic reporting (Santoso et al. 2023).'
            : 'Transformasi digital di bidang pertanian tropika dan biosains menuntut pendekatan ilmiah yang presisi dan terukur (Wijaya 2024). Berbagai studi terkini menunjukkan bahwa otomatisasi penjaminan mutu dokumen akademik mampu meningkatkan efisiensi penyusunan karya ilmiah secara signifikan (Santoso et al. 2023).',
        },
        {
          id: 'rumusan-masalah',
          number: '1.2',
          title: isEn ? 'Problem Statement' : 'Rumusan Masalah',
          body: isEn
            ? 'Based on the background above, this research investigates how to formulate an accurate system design, evaluate performance under standard benchmarks, and validate compliance with official guidelines.'
            : 'Berdasarkan latar belakang tersebut, permasalahan yang dikaji meliputi perancangan arsitektur sistem yang akurat, evaluasi kinerja pada kondisi pengujian standar, serta validasi kepatuhan terhadap pedoman resmi.',
        },
        {
          id: 'tujuan',
          number: '1.3',
          title: isEn ? 'Objectives' : 'Tujuan',
          body: isEn
            ? 'This study aims to analyze primary dataset characteristics, develop an optimized model, and validate its quantitative performance against established standards.'
            : 'Penelitian ini bertujuan menganalisis karakteristik data utama, mengembangkan model yang optimal, serta memvalidasi kinerja sistem menggunakan parameter evaluasi kuantitatif.',
        },
        {
          id: 'manfaat',
          number: '1.4',
          title: isEn ? 'Benefits' : 'Manfaat',
          body: isEn
            ? 'The outcomes are expected to contribute to scientific advancement at IPB University and provide practical benefits for relevant stakeholders.'
            : 'Hasil penelitian diharapkan memberikan kontribusi ilmiah di lingkungan IPB University serta manfaat praktis bagi pemangku kepentingan terkait.',
        },
      ],
    },
  ];

  let nextIdx = 2;
  const forceLitReview =
    includeTinjauanPustaka ||
    templateId === 'skripsi_sosek' ||
    templateId === 'tesis_m1' ||
    templateId === 'disertasi_m1';

  if (forceLitReview) {
    chapters.push({
      id: 'tinjauan-pustaka',
      roman: romans[nextIdx - 1],
      title: isEn ? 'LITERATURE REVIEW' : 'TINJAUAN PUSTAKA',
      subchapters: [
        {
          id: 'landasan-teori',
          number: `${nextIdx}.1`,
          title: isEn ? 'Theoretical Foundation' : 'Landasan Teori',
          body: isEn
            ? 'This chapter synthesizes state-of-the-art frameworks and prior empirical literature relevant to the study (Rahmawati and Putra 2022). Citations adhere strictly to the CSE 9th Name-Year style specified by IPB PPTA.'
            : 'Bab ini merangkum kerangka teori mutakhir serta penelitian terdahulu yang relevan dengan kajian tugas akhir (Rahmawati dan Putra 2022). Pengacuan pustaka mengikuti sistem nama-tahun CSE edisi ke-9 sesuai PPTA IPB 2026.',
        },
      ],
    });
    nextIdx++;
  }

  chapters.push({
    id: 'metode',
    roman: romans[nextIdx - 1],
    title: isEn ? 'METHODS' : 'METODE',
    subchapters: [
      {
        id: 'waktu-tempat',
        number: `${nextIdx}.1`,
        title: isEn ? 'Time and Location' : 'Waktu dan Tempat',
        body: isEn
          ? 'The research was conducted from January to May at the IPB Dramaga Campus, Bogor.'
          : 'Penelitian dilaksanakan pada bulan Januari sampai Mei di Kampus IPB Dramaga, Bogor.',
      },
      {
        id: 'bahan-alat',
        number: `${nextIdx}.2`,
        title: isEn ? 'Materials and Tools' : 'Bahan dan Alat',
        body: isEn
          ? 'Materials consisted of primary experimental samples measured at 20 °C with a load of 100 N. Analytical tools included calibrated laboratory instruments and statistical computing software.'
          : 'Bahan penelitian terdiri atas sampel pengujian primer yang diamati pada suhu 20 °C dengan gaya 100 N. Alat yang digunakan meliputi instrumen laboratorium terkalibrasi serta perangkat lunak analisis statistik.',
      },
      {
        id: 'prosedur',
        number: `${nextIdx}.3`,
        title: isEn ? 'Research Procedure' : 'Prosedur Penelitian',
        body: isEn
          ? 'The workflow comprised data acquisition, preprocessing, model development, and cross-validation testing.'
          : 'Tahapan penelitian mencakup pengumpulan data, prapemrosesan, pemodelan, serta pengujian validasi silang.',
      },
      {
        id: 'analisis-data',
        number: `${nextIdx}.4`,
        title: isEn ? 'Data Analysis' : 'Analisis Data',
        body: isEn
          ? 'Experimental measurements were analyzed quantitatively to evaluate significance and compliance with target metrics.'
          : 'Data hasil pengamatan dianalisis secara kuantitatif untuk menguji signifikansi dan ketercapaian metrik target.',
      },
    ],
  });
  nextIdx++;

  chapters.push({
    id: 'hasil-pembahasan',
    roman: romans[nextIdx - 1],
    title: isEn ? 'RESULTS AND DISCUSSION' : 'HASIL DAN PEMBAHASAN',
    subchapters: [
      {
        id: 'hasil',
        number: `${nextIdx}.1`,
        title: isEn ? 'Experimental Findings' : 'Hasil Pengujian Utama',
        body: isEn
          ? 'Evaluation across test scenarios revealed consistent accuracy gains across all evaluated parameters, aligning with prior benchmarks (Santoso et al. 2023).'
          : 'Hasil pengujian pada seluruh skenario menunjukkan peningkatan akurasi yang konsisten pada semua parameter evaluasi, sejalan dengan temuan sebelumnya (Santoso et al. 2023).',
      },
      {
        id: 'pembahasan',
        number: `${nextIdx}.2`,
        title: isEn ? 'Discussion' : 'Pembahasan',
        body: isEn
          ? 'The observed stability confirms that parameter optimization plays a decisive role in sustaining output quality across heterogeneous test conditions (Achmadi et al. 2021).'
          : 'Stabilitas keluaran yang teramati mengonfirmasi bahwa optimasi parameter inti berperan penting dalam menjaga kualitas hasil pada berbagai kondisi pengujian (Achmadi et al. 2021).',
      },
    ],
  });
  nextIdx++;

  chapters.push({
    id: 'simpulan-saran',
    roman: romans[nextIdx - 1],
    title: isEn ? 'CONCLUSIONS AND RECOMMENDATION' : 'SIMPULAN DAN SARAN',
    subchapters: [
      {
        id: 'simpulan',
        number: `${nextIdx}.1`,
        title: isEn ? 'Conclusions' : 'Simpulan',
        body: isEn
          ? 'The developed approach successfully addressed the research problem and achieved all measurable objectives.'
          : 'Pendekatan yang dikembangkan berhasil menjawab rumusan masalah dan mencapai seluruh tujuan penelitian secara terukur.',
      },
      {
        id: 'saran',
        number: `${nextIdx}.2`,
        title: isEn ? 'Recommendation' : 'Saran',
        body: isEn
          ? 'Future work is recommended to broaden multi-site validation and automate large-scale deployment.'
          : 'Penelitian lanjutan disarankan memperluas validasi lintas lokasi serta menguji penerapan skala operasional.',
      },
    ],
  });

  return chapters;
}

export function getDefaultTemplateData(): PptaTemplateData {
  return {
    language: 'id',
    templateId: 'skripsi_saintek',
    presentationMode: 'digital_watermark',
    facultyCode: 'FMIPA',
    department: 'Departemen Ilmu Komputer',
    studyProgram: 'Ilmu Komputer',
    degreeName: 'Sarjana Komputer (S.Kom.)',
    titleId: 'SISTEM VALIDASI OTOMATIS FORMAT TUGAS AKHIR BERBASIS PPTA IPB UNIVERSITY',
    titleEn: 'AUTOMATED THESIS FORMAT VALIDATION SYSTEM BASED ON IPB UNIVERSITY PPTA',
    authorName: 'Maulana Syarif Hidayatullah',
    nim: 'G6401211045',
    groupMembers: [
      { id: 'gm-1', name: 'Maulana Syarif Hidayatullah', nim: 'G6401211045' },
      { id: 'gm-2', name: 'Aulia Putri Maharani', nim: 'G6401211052' },
    ],
    year: '2026',
    graduationMonthYear: 'Mei 2026',
    examDate: '14 Mei 2026',
    usedAi: true,
    aiToolsUsed: 'Grammarly dan ChatGPT',
    aiUsageReason: 'penyuntingan tata bahasa dan pengecekan konsistensi ejaan',
    examiner1Name: 'Dr. Ir. Hendra Kusuma, M.Si.',
    examiner2Name: 'Dr. Rina Permata, S.Kom., M.T.',
    supervisor1Name: 'Dr. Ir. Ahmad Wijaya, M.Kom.',
    supervisor1Nip: '19780512 200501 1 002',
    supervisor2Name: 'Dr. Siti Rahmawati, S.Kom., M.Sc.',
    supervisor2Nip: '19840918 201012 2 001',
    headOfProdiName: 'Dr. Dedi Pratama, M.Kom.',
    headOfProdiNip: '19800415 200801 1 004',
    showSecondOfficial: true,
    headOfDeptName: 'Prof. Dr. Budi Santoso, M.Si.',
    headOfDeptNip: '19720310 199802 1 001',
    headOfDeptTitle: 'Ketua Departemen Ilmu Komputer',
    spacingMode: 'final_1.0',
    marginMode: 'mirror_4333',
    includeTinjauanPustaka: false,
    highlightsId: [
      'Mengembangkan sistem validasi dan pemformatan otomatis dokumen OOXML berbasis PPTA IPB 2026.',
      'Mendeteksi 16 parameter kepatuhan termasuk margin bolak-balik, sitasi CSE, dan satuan SI.',
      'Meningkatkan skor kepatuhan draf tugas akhir mahasiswa dari rata-rata 15% menjadi di atas 95%.',
      'Mendukung seluruh 14 jenis templat tugas akhir IPB dalam bahasa Indonesia dan bahasa Inggris.',
    ],
    highlightsEn: [
      'Developed an automated OOXML validation and formatting engine compliant with IPB PPTA 2026.',
      'Audits 16 official criteria including mirror margins, CSE citations, and SI unit spacing.',
      'Elevated student draft compliance scores automatically from 15% to over 95%.',
      'Supports all 14 official IPB final assignment templates in Indonesian and English.',
    ],
    graphicalAbstractTitleId: 'Otomatisasi Validasi Format Dokumen PPTA IPB',
    graphicalAbstractTitleEn: 'Automated IPB PPTA Document Validation System',
    abstractId:
      'Penulisan tugas akhir di IPB University wajib mematuhi standar penyajian dalam Pedoman Penyajian Tugas Akhir (PPTA) edisi 2026. Pemeriksaan format secara manual memakan waktu dan rentan terhadap ketidakkonsistenan pias bolak-balik, tipografi, penulisan satuan SI, serta pengacuan nama-tahun. Penelitian ini bertujuan mengembangkan sistem otomatisasi pemeriksaan kepatuhan dan pemformatan dokumen OOXML secara langsung di peramban. Metode meliputi pemetaan Suplemen 1 sampai 9 PPTA IPB ke dalam mesin validasi deterministik, pemformatan berkas Word tanpa merusak gambar dan tabel tertanam, serta pembangkitan templat multistrata dwibahasa. Hasil pengujian pada berbagai sampel draf menunjukkan sistem mampu mendeteksi pelanggaran format secara presisi dan meningkatkan skor kepatuhan hingga di atas 95%. Sistem ini diharapkan membantu mahasiswa dan pembimbing mempercepat penyiapan naskah tugas akhir yang rapi serta sesuai standar resmi.',
    keywordsId: 'IPB University, OOXML, otomatisasi dokumen, PPTA 2026, validasi format',
    abstractEn:
      'Final assignments at IPB University must comply with the 2026 Pedoman Penyajian Tugas Akhir (PPTA). Manual compliance checks are time-consuming and prone to errors in mirror margins, typography, SI unit notation, and name-year citations. This study develops a browser-based OOXML compliance auditing and automated formatting system. The methodology translates Supplements 1 through 9 of IPB PPTA into a deterministic rule engine, performs in-place Word XML reformatting while preserving embedded figures and tables, and generates bilingual multi-degree templates. Evaluation across student manuscript drafts demonstrates precise violation detection and automated compliance improvement exceeding 95%. This system assists students and supervisors in accelerating compliant scientific manuscript preparation.',
    keywordsEn: 'document automation, format validation, IPB University, OOXML, PPTA 2026',
    ringkasanId:
      'Ringkasan ini menyajikan gambaran komprehensif latar belakang, metodologi, temuan utama, keunggulan inovasi, dan implikasi praktis tugas akhir dalam format 1 sampai 2 halaman sesuai ketentuan PPTA IPB 2026 untuk program Magister, Doktor, Prototipe, dan Proyek.\n\nPengembangan sistem otomatisasi validasi format dan pembangkitan templat ini memetakan seluruh Suplemen 1 hingga 9 PPTA IPB 2026 secara deterministik sehingga mahasiswa dan pembimbing dapat memastikan kesesuaian pias bolak-balik, tipografi, satuan SI, dan sitasi CSE secara instan di peramban.',
    ringkasanEn:
      'This summary presents a comprehensive overview of the research background, methodology, novel findings, innovation claims, and practical implications within one to two pages per IPB PPTA 2026 guidelines for Master, Doctoral, Prototype, and Project tracks.\n\nThe developed browser-based OOXML validation and template generation system deterministically implements Supplements 1 through 9 of IPB PPTA 2026, enabling instant verification of mirror margins, typography, SI units, and CSE citations.',
    prakata:
      'Puji dan syukur penulis panjatkan kepada Tuhan Yang Maha Esa atas segala karunia-Nya sehingga tugas akhir ini berhasil diselesaikan. Terima kasih penulis ucapkan kepada para pembimbing yang telah membimbing dan banyak memberi saran. Ucapan terima kasih juga disampaikan kepada pembimbing akademik, moderator seminar, dan penguji luar komisi pembimbing, serta ayah, ibu, dan seluruh keluarga atas dukungan, doa, dan kasih sayangnya. Semoga tugas akhir ini bermanfaat bagi pihak yang membutuhkan dan bagi kemajuan ilmu pengetahuan.',
    chapters: getDefaultChaptersForTemplate('skripsi_saintek', 'id', false),
    tables: [],
    references: [
      {
        id: 'ref-1',
        type: 'journal',
        authors: 'Wijaya A',
        year: '2024',
        title: 'Otomatisasi penjaminan mutu dokumen akademik berbasis analisis struktur OOXML',
        source: 'Jurnal Ilmu Komputer dan Agri-Informatika',
        volume: '11',
        issue: '2',
        pages: '112-124',
        doiOrUrl: '10.29244/jika.11.2.112-124',
      },
      {
        id: 'ref-2',
        type: 'journal',
        authors: 'Santoso B, Pratama R, Lestari D',
        year: '2023',
        title: 'Evaluasi kepatuhan gaya sitasi nama-tahun pada naskah tugas akhir perguruan tinggi',
        source: 'Jurnal Teknologi Informasi Indonesia',
        volume: '8',
        issue: '1',
        pages: '45-54',
      },
      {
        id: 'ref-3',
        type: 'book',
        authors: 'Rahmawati S, Putra H',
        year: '2022',
        title: 'Metodologi Penelitian dan Penulisan Ilmiah Modern',
        city: 'Bogor (ID)',
        source: 'Academic Press',
      },
      {
        id: 'ref-4',
        type: 'proceeding',
        authors: 'Achmadi S, Nugroho Y, Dewi K',
        year: '2021',
        title: 'Standardisasi penulisan karya ilmiah multistrata di lingkungan IPB University',
        source: 'Prosiding Seminar Nasional Inovasi Pendidikan Tinggi',
        city: 'Bogor (ID)',
        pages: '88-96',
      },
    ],
    biography:
      'Penulis dilahirkan di Bogor pada tanggal 12 Agustus 2003 sebagai anak pertama dari dua bersaudara. Penulis menyelesaikan pendidikan menengah atas pada tahun 2021 dan pada tahun yang sama diterima sebagai mahasiswa IPB University. Selama masa studi, penulis aktif dalam kegiatan akademik, asisten praktikum, dan berbagai organisasi kemahasiswaan di Kampus IPB Dramaga.',
  };
}

const FONT = PPTA_SPECS.font.primary;
const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
};

function pptaTextRun(
  text: string,
  opts?: { sizePt?: number; bold?: boolean; italics?: boolean; color?: string },
): TextRun {
  return new TextRun({
    text,
    font: FONT,
    size: ptToHalfPoints(opts?.sizePt ?? 12),
    bold: opts?.bold,
    italics: opts?.italics,
    color: opts?.color || '000000',
  });
}

function majorHeading(text: string, pageBreakBefore = true): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    heading: HeadingLevel.HEADING_1,
    pageBreakBefore,
    spacing: { before: 0, after: 480, line: 240 }, // 24 pt after per official 2026 .dotx!
    children: [pptaTextRun(text.toUpperCase(), { sizePt: 14, bold: true })],
  });
}

function bodyParagraph(
  text: string,
  lineVal: number,
  indentFirstLine = true,
  italics = false,
): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.BOTH,
    indent: indentFirstLine ? { firstLine: PPTA_SPECS.indent.firstLineTwips } : undefined,
    spacing: { before: 0, after: 0, line: lineVal },
    children: [pptaTextRun(text, { sizePt: 12, italics })],
  });
}

function emptyLine(count = 1): Paragraph[] {
  return Array.from({ length: count }, () =>
    new Paragraph({
      spacing: { before: 0, after: 0, line: 240 },
      children: [pptaTextRun('', { sizePt: 12 })],
    }),
  );
}

async function fetchIpbLogoBytes(): Promise<Uint8Array | null> {
  try {
    const resp = await fetch('/ipb-logo.png');
    if (!resp.ok) return null;
    const ab = await resp.arrayBuffer();
    return new Uint8Array(ab);
  } catch {
    return null;
  }
}

/**
 * Generates a 100% official PPTA IPB 2026 compliant .docx across all 14 templates (ID & EN),
 * embedding the official 2.5 cm IPB Statuta logo, AI Declaration, Copyright page, Sorotan/Highlights,
 * Graphical Abstract, 200-word Abstract (foreign italicized), Examiner Panel + Approval Page,
 * numbered subchapters, and Supplement 9 abbreviated CSE References!
 */
export async function generatePptaTemplateDocx(data: PptaTemplateData): Promise<Blob> {
  const isEn = data.language === 'en';
  const faculty = IPB_FACULTIES.find((f) => f.code === data.facultyCode) || IPB_FACULTIES[0];
  const tpl = PPTA_TEMPLATES[data.templateId];
  const marginSpec = PPTA_SPECS.margins[data.marginMode];
  const spacingSpec = PPTA_SPECS.spacing[data.spacingMode];
  const logoBytes = await fetchIpbLogoBytes();

  const workTitle = isEn ? tpl.workTitleEn : tpl.workTitleId;
  const primaryTitle = isEn ? data.titleEn : data.titleId;
  const facultyDisplay = isEn ? faculty.englishName : faculty.name;

  const pageMargins = {
    top: cmToTwips(marginSpec.topCm),
    bottom: cmToTwips(marginSpec.bottomCm),
    left: cmToTwips(marginSpec.leftCm),
    right: cmToTwips(marginSpec.rightCm),
    header: cmToTwips(marginSpec.headerCm),
    footer: cmToTwips(marginSpec.footerCm),
  };

  const pageSize = {
    width: PPTA_SPECS.paper.widthTwips,
    height: PPTA_SPECS.paper.heightTwips,
  };

  const authorBlockLines: Paragraph[] = tpl.isGroup
    ? data.groupMembers.map(
        (m) =>
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 40, line: 240 },
            children: [pptaTextRun(`${m.name.toUpperCase()} (${m.nim.toUpperCase()})`, { sizePt: 14, bold: true })],
          }),
      )
    : [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40, line: 240 },
          children: [pptaTextRun(data.authorName.toUpperCase(), { sizePt: 14, bold: true })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 0, line: 240 },
          children: [pptaTextRun(data.nim.toUpperCase(), { sizePt: 14, bold: true })],
        }),
      ];

  // ================= SECTION 1: COVER + AI DECLARATION & COPYRIGHT (Same Page per PPTA 2026!) =================
  const section1Children: Paragraph[] = [
    // Official 2.5 cm IPB Statuta Logo ON TOP (exact order per PPTA 2026 & cover.tex!)
    ...(logoBytes
      ? [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 240, after: 280 },
            children: [
              new ImageRun({
                type: 'png',
                data: logoBytes,
                transformation: { width: 95, height: 95 },
              }),
            ],
          }),
        ]
      : emptyLine(2)),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360, line: 240 },
      children: [pptaTextRun(isEn ? 'IPB UNIVERSITY' : 'INSTITUT PERTANIAN BOGOR', { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 360, line: 240 },
      children: [pptaTextRun(primaryTitle.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360, line: 240 },
      children: [pptaTextRun(workTitle, { sizePt: 14, bold: true })],
    }),
    ...emptyLine(2),
    ...authorBlockLines,
    ...emptyLine(5),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun(facultyDisplay.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun(data.studyProgram.toUpperCase(), { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40, line: 240 },
      children: [pptaTextRun('BOGOR', { sizePt: 14, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0, line: 240 },
      children: [pptaTextRun(data.year, { sizePt: 14, bold: true })],
    }),

    // Official 2026 Declaration Page (includes Mandatory AI Declaration!)
    majorHeading(
      isEn
        ? `DECLARATION ON ${workTitle}, INFORMATION SOURCES, USE OF AI, AND COPYRIGHT TRANSFER`
        : `PERNYATAAN MENGENAI ${workTitle}, SUMBER INFORMASI, PENGGUNAAN AI, DAN PELIMPAHAN HAK CIPTA`,
      true,
    ),
    bodyParagraph(
      isEn
        ? `I hereby declare that the ${workTitle.toLowerCase()} entitled "${primaryTitle}" is one of the requirements to obtain the degree of ${data.degreeName}. This work is my own, completed under the guidance of my supervisor(s), and has not been submitted in any form to any other higher education institution. Sources of information derived or quoted from published or unpublished works by other authors have been cited in the text and included in the References at the end of this ${workTitle.toLowerCase()}.`
        : `Dengan ini saya menyatakan bahwa ${workTitle.toLowerCase()} dengan judul "${primaryTitle}" merupakan salah satu syarat untuk memperoleh gelar ${data.degreeName}. Karya ini adalah karya saya dengan arahan dari dosen pembimbing dan belum diajukan dalam bentuk apa pun kepada perguruan tinggi mana pun. Sumber informasi yang berasal atau dikutip dari karya yang diterbitkan maupun tidak diterbitkan dari penulis lain telah disebutkan dalam teks dan dicantumkan dalam Daftar Pustaka di bagian akhir ${workTitle.toLowerCase()} ini.`,
      240,
      true,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? data.usedAi
          ? `In the preparation of this work, I used the assistance of artificial intelligence, specifically ${data.aiToolsUsed || '[AI tool name]'}, for ${data.aiUsageReason || 'language editing and proofreading'}. After using that tool/service, I reviewed and edited the content as necessary and take full responsibility for the content of this final work.`
          : `In the preparation of this work, I did not use the assistance of artificial intelligence. I take full responsibility for the entire content of this final work.`
        : data.usedAi
          ? `Dalam penyusunan karya ini, saya menggunakan bantuan kecerdasan buatan ${data.aiToolsUsed || '[nama alat/layanan]'} untuk ${data.aiUsageReason || 'penyuntingan bahasa'}. Setelah menggunakan alat/layanan tersebut, saya meninjau dan menyunting konten sesuai kebutuhan serta bertanggung jawab penuh atas isi karya tugas akhir ini.`
          : `Dalam penyusunan karya ini, saya tidak menggunakan bantuan kecerdasan buatan. Saya bertanggung jawab penuh atas seluruh isi karya tugas akhir ini.`,
      240,
      true,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? 'I hereby transfer the copyright of my written work to IPB University.'
        : 'Dengan ini saya melimpahkan hak cipta dari karya tulis saya kepada Institut Pertanian Bogor.',
      240,
      true,
    ),
    ...emptyLine(3),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(`Bogor, ${data.graduationMonthYear}`, { sizePt: 12 })],
    }),
    ...emptyLine(3),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(data.authorName, { sizePt: 12 })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(`${isEn ? 'Student ID (NIM)' : 'NIM'} ${data.nim}`, { sizePt: 12 })],
    }),

    // Official 2026 IPB Copyright block at bottom of the SAME Pernyataan page (exact per pernyataan.tex!)
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 420, after: 40, line: 240 },
      children: [
        pptaTextRun(
          isEn ? `© Copyright by IPB, ${data.year}` : `© Hak Cipta milik IPB, ${data.year}`,
          { sizePt: 14, bold: true },
        ),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 180, line: 240 },
      children: [
        pptaTextRun(
          isEn ? 'Copyright protected by Law' : 'Hak Cipta dilindungi Undang-Undang',
          { sizePt: 14, bold: true },
        ),
      ],
    }),
    bodyParagraph(
      isEn
        ? 'It is prohibited to quote part or the entirety of this written work without citing or mentioning the source. Citation is only for the purposes of education, research, writing scientific papers, compiling reports, writing critiques, or reviewing a problem, and the citation does not inflict harm to IPB.'
        : 'Dilarang mengutip sebagian atau seluruh karya tulis ini tanpa mencantumkan atau menyebutkan sumbernya. Pengutipan hanya untuk kepentingan pendidikan, penelitian, penulisan karya ilmiah, penyusunan laporan, penulisan kritik, atau tinjauan suatu masalah, dan pengutipan tersebut tidak merugikan kepentingan IPB.',
      240,
      false,
    ),
    ...emptyLine(1),
    bodyParagraph(
      isEn
        ? 'It is prohibited to publish and reproduce part or the entirety of this written work in any form without permission from IPB.'
        : 'Dilarang mengumumkan dan memperbanyak sebagian atau seluruh karya tulis ini dalam bentuk apa pun tanpa izin IPB.',
      240,
      false,
    ),
  ];

  // ================= SECTION 2: FRONT MATTER (Lower Roman i, ii, iii... starting at SOROTAN!) =================
  const hasSecondSup = data.supervisor2Name.trim().length > 0;
  const supListId = hasSecondSup
    ? `${data.supervisor1Name} dan ${data.supervisor2Name}`
    : data.supervisor1Name;
  const supListEn = hasSecondSup
    ? `${data.supervisor1Name} and ${data.supervisor2Name}`
    : data.supervisor1Name;

  const sortedKwId = sortKeywordsAlphabetically(data.keywordsId);
  const sortedKwEn = sortKeywordsAlphabetically(data.keywordsEn);

  const graphicalHeadingId = tpl.usesGraphicalSummary ? 'RINGKASAN VISUAL' : 'ABSTRAK GRAFIS';
  const graphicalHeadingEn = tpl.usesGraphicalSummary ? 'GRAPHICAL SUMMARY' : 'GRAPHICAL ABSTRACT';

  const section2Children: (Paragraph | Table | TableOfContents)[] = [
    // 1. SOROTAN / HIGHLIGHTS (Primary language first, then secondary)
    majorHeading(isEn ? 'HIGHLIGHTS' : 'SOROTAN', false),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 160, line: 240 },
      children: [
        pptaTextRun(`${data.authorName.toUpperCase()}. `, { sizePt: 12, bold: true }),
        pptaTextRun(
          isEn
            ? `${data.titleEn}. Supervised by ${supListEn}.`
            : `${data.titleId}. Dibimbing oleh ${supListId}.`,
          { sizePt: 12 },
        ),
      ],
    }),
    ...(isEn ? data.highlightsEn : data.highlightsId)
      .filter((h) => h.trim())
      .map(
        (point) =>
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { left: cmToTwips(0.5), hanging: cmToTwips(0.3) },
            spacing: { after: 80, line: 240 },
            children: [pptaTextRun(`• ${point.trim()}`, { sizePt: 12 })],
          }),
      ),

    majorHeading(isEn ? 'SOROTAN' : 'HIGHLIGHTS', true),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 160, line: 240 },
      children: [
        pptaTextRun(`${data.authorName.toUpperCase()}. `, { sizePt: 12, bold: true }),
        pptaTextRun(
          isEn
            ? `${data.titleId}. Dibimbing oleh ${supListId}.`
            : `${data.titleEn}. Supervised by ${supListEn}.`,
          { sizePt: 12 },
        ),
      ],
    }),
    ...(isEn ? data.highlightsId : data.highlightsEn)
      .filter((h) => h.trim())
      .map(
        (point) =>
          new Paragraph({
            alignment: AlignmentType.BOTH,
            indent: { left: cmToTwips(0.5), hanging: cmToTwips(0.3) },
            spacing: { after: 80, line: 240 },
            children: [pptaTextRun(`• ${point.trim()}`, { sizePt: 12, italics: true })],
          }),
      ),

    // 2. ABSTRAK GRAFIS / RINGKASAN VISUAL (1 page, title <=6 content words below)
    majorHeading(isEn ? graphicalHeadingEn : graphicalHeadingId, true),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: {
                top: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                bottom: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                left: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
                right: { style: BorderStyle.DASHED, size: 6, color: '94A3B8' },
              },
              children: [
                ...emptyLine(5),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    pptaTextRun(
                      isEn
                        ? '[Insert High-Resolution Graphical Abstract Image Here — Minimum 300 DPI]'
                        : '[Sisipkan Gambar Abstrak Grafis / Ringkasan Visual di Sini — Minimal 300 DPI]',
                      { sizePt: 11, italics: true, color: '64748B' },
                    ),
                  ],
                }),
                ...emptyLine(5),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 0, line: 240 },
      children: [
        pptaTextRun(
          isEn ? data.graphicalAbstractTitleEn : data.graphicalAbstractTitleId,
          { sizePt: 12, bold: true },
        ),
      ],
    }),

    // 3. ABSTRAK & ABSTRACT (Primary regular, Foreign ITALIC per official PPTA 2026!)
    majorHeading(isEn ? 'ABSTRACT' : 'ABSTRAK', true),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 160, line: 240 },
      children: [
        pptaTextRun(`${data.authorName.toUpperCase()}. `, { sizePt: 12, bold: true }),
        pptaTextRun(
          isEn
            ? `${data.titleEn}. Supervised by ${supListEn}.`
            : `${data.titleId}. Dibimbing oleh ${supListId}.`,
          { sizePt: 12 },
        ),
      ],
    }),
    bodyParagraph(isEn ? data.abstractEn : data.abstractId, 240, true, false),
    ...emptyLine(1),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 60, line: 240 },
      children: [
        pptaTextRun(isEn ? 'Keywords: ' : 'Kata kunci: ', { sizePt: 12, bold: true }),
        pptaTextRun((isEn ? sortedKwEn : sortedKwId).join(', '), { sizePt: 12 }),
      ],
    }),

    majorHeading(isEn ? 'ABSTRAK' : 'ABSTRACT', true),
    new Paragraph({
      alignment: AlignmentType.BOTH,
      spacing: { after: 160, line: 240 },
      children: [
        pptaTextRun(`${data.authorName.toUpperCase()}. `, { sizePt: 12, bold: true, italics: true }),
        pptaTextRun(
          isEn
            ? `${data.titleId}. Dibimbing oleh ${supListId}.`
            : `${data.titleEn}. Supervised by ${supListEn}.`,
          { sizePt: 12, italics: true },
        ),
      ],
    }),
    // Official 2026 rule: Foreign-language abstract MUST be italicized!
    bodyParagraph(isEn ? data.abstractId : data.abstractEn, 240, true, true),
    ...emptyLine(1),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 60, line: 240 },
      children: [
        pptaTextRun(isEn ? 'Kata kunci: ' : 'Keywords: ', { sizePt: 12, bold: true, italics: true }),
        pptaTextRun((isEn ? sortedKwId : sortedKwEn).join(', '), { sizePt: 12, italics: true }),
      ],
    }),

    // 3b. RINGKASAN & SUMMARY (Official PPTA 2026 page for Tesis, Disertasi, Prototipe, Proyek — up to 2 pages!)
    ...(tpl.usesGraphicalSummary && data.ringkasanId?.trim()
      ? [
          majorHeading(isEn ? 'SUMMARY' : 'RINGKASAN', true),
          new Paragraph({
            alignment: AlignmentType.BOTH,
            spacing: { after: 160, line: 240 },
            children: [
              pptaTextRun(`${data.authorName.toUpperCase()}. `, { sizePt: 12, bold: true }),
              pptaTextRun(
                isEn
                  ? `${data.titleEn}. Supervised by ${supListEn}.`
                  : `${data.titleId}. Dibimbing oleh ${supListId}.`,
                { sizePt: 12 },
              ),
            ],
          }),
          ...(isEn ? data.ringkasanEn || data.ringkasanId : data.ringkasanId)
            .split(/\n+/)
            .filter((x) => x.trim())
            .map((pText) => bodyParagraph(pText.trim(), 240, true, false)),
          ...emptyLine(1),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 60, line: 240 },
            children: [
              pptaTextRun(isEn ? 'Keywords: ' : 'Kata kunci: ', { sizePt: 12, bold: true }),
              pptaTextRun((isEn ? sortedKwEn : sortedKwId).join(', '), { sizePt: 12 }),
            ],
          }),
          ...(data.ringkasanEn?.trim()
            ? [
                majorHeading(isEn ? 'RINGKASAN' : 'SUMMARY', true),
                new Paragraph({
                  alignment: AlignmentType.BOTH,
                  spacing: { after: 160, line: 240 },
                  children: [
                    pptaTextRun(`${data.authorName.toUpperCase()}. `, {
                      sizePt: 12,
                      bold: true,
                      italics: true,
                    }),
                    pptaTextRun(
                      isEn
                        ? `${data.titleId}. Dibimbing oleh ${supListId}.`
                        : `${data.titleEn}. Supervised by ${supListEn}.`,
                      { sizePt: 12, italics: true },
                    ),
                  ],
                }),
                ...(isEn ? data.ringkasanId : data.ringkasanEn)
                  .split(/\n+/)
                  .filter((x) => x.trim())
                  .map((pText) => bodyParagraph(pText.trim(), 240, true, true)),
              ]
            : []),
        ]
      : []),

    // 4. TIM PENGUJI (Even page facing Approval Page)
    new Paragraph({
      pageBreakBefore: true,
      alignment: AlignmentType.LEFT,
      spacing: { before: 600, after: 160, line: 240 },
      children: [
        pptaTextRun(
          data.templateId.startsWith('disertasi')
            ? isEn
              ? 'External Examiners in the Closed Doctoral Examination:'
              : 'Penguji Luar Komisi Pembimbing pada Ujian Tertutup Disertasi:'
            : isEn
              ? `Examiner Panel in the ${workTitle} Exam:`
              : `Tim Penguji pada Ujian ${workTitle}:`,
          { sizePt: 12 },
        ),
      ],
    }),
    new Paragraph({
      indent: { left: cmToTwips(0.5) },
      spacing: { after: 80, line: 240 },
      children: [pptaTextRun(`1  ${data.examiner1Name}`, { sizePt: 12 })],
    }),
    ...(data.examiner2Name.trim()
      ? [
          new Paragraph({
            indent: { left: cmToTwips(0.5) },
            spacing: { after: 160, line: 240 },
            children: [pptaTextRun(`2  ${data.examiner2Name}`, { sizePt: 12 })],
          }),
        ]
      : []),
    ...(data.templateId.startsWith('disertasi')
      ? [
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 240, after: 120, line: 240 },
            children: [
              pptaTextRun(
                isEn
                  ? 'External Promoters in the Open Doctoral Promotion:'
                  : 'Promotor Luar Komisi Pembimbing pada Sidang Promosi Terbuka Disertasi:',
                { sizePt: 12 },
              ),
            ],
          }),
          new Paragraph({
            indent: { left: cmToTwips(0.5) },
            spacing: { after: 80, line: 240 },
            children: [pptaTextRun('1  Nama lengkap dan gelar', { sizePt: 12 })],
          }),
          new Paragraph({
            indent: { left: cmToTwips(0.5) },
            spacing: { after: 80, line: 240 },
            children: [pptaTextRun('2  Nama lengkap dan gelar', { sizePt: 12 })],
          }),
        ]
      : []),

    // 5. LEMBAR PENGESAHAN (Odd page — exact official PPTA 2026 layout: NO title heading, vertical left-info + right-signature-line rows!)
    new Paragraph({
      pageBreakBefore: true,
      spacing: { before: 0, after: 0, line: 240 },
      children: [pptaTextRun('', { sizePt: 12 })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 28, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [
                    pptaTextRun(
                      isEn ? `${workTitle} Title` : `Judul ${workTitle.charAt(0) + workTitle.slice(1).toLowerCase()}`,
                      { sizePt: 12 },
                    ),
                  ],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [new Paragraph({ children: [pptaTextRun(':', { sizePt: 12 })] })],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 69, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 80, line: 240 },
                  children: [pptaTextRun(primaryTitle, { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 28, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 60, line: 240 },
                  children: [pptaTextRun(isEn ? 'Name' : 'Nama', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [new Paragraph({ children: [pptaTextRun(':', { sizePt: 12 })] })],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 69, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 60, line: 240 },
                  children: [pptaTextRun(data.authorName, { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 28, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 120, line: 240 },
                  children: [pptaTextRun(isEn ? 'Student ID (NIM)' : 'NIM', { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 3, type: WidthType.PERCENTAGE },
              children: [new Paragraph({ children: [pptaTextRun(':', { sizePt: 12 })] })],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 69, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 120, line: 240 },
                  children: [pptaTextRun(data.nim, { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 240, after: 200, line: 240 },
      children: [pptaTextRun(isEn ? 'Approved by' : 'Disetujui oleh', { sizePt: 12 })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  spacing: { before: 120, after: 40, line: 240 },
                  children: [pptaTextRun(isEn ? '1st supervisor:' : 'Pembimbing 1:', { sizePt: 12 })],
                }),
                new Paragraph({
                  spacing: { after: 180, line: 240 },
                  children: [pptaTextRun(data.supervisor1Name, { sizePt: 12 })],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 180, line: 240 },
                  children: [pptaTextRun('__________________', { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        ...(hasSecondSup
          ? [
              new TableRow({
                children: [
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 58, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        spacing: { before: 120, after: 40, line: 240 },
                        children: [pptaTextRun(isEn ? '2nd supervisor:' : 'Pembimbing 2:', { sizePt: 12 })],
                      }),
                      new Paragraph({
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun(data.supervisor2Name, { sizePt: 12 })],
                      }),
                    ],
                  }),
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 42, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { after: 180, line: 240 },
                        children: [pptaTextRun('__________________', { sizePt: 12 })],
                      }),
                    ],
                  }),
                ],
              }),
            ]
          : []),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 280, after: 200, line: 240 },
      children: [pptaTextRun(isEn ? 'Acknowledged by' : 'Diketahui oleh', { sizePt: 12 })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  spacing: { before: 120, after: 40, line: 240 },
                  children: [
                    pptaTextRun(
                      isEn ? `Head of ${data.studyProgram} Study Program:` : `Ketua Program Studi ${data.studyProgram}:`,
                      { sizePt: 12 },
                    ),
                  ],
                }),
                new Paragraph({
                  spacing: { after: 20, line: 240 },
                  children: [pptaTextRun(data.headOfProdiName, { sizePt: 12 })],
                }),
                new Paragraph({
                  spacing: { after: 180, line: 240 },
                  children: [
                    pptaTextRun(`${isEn ? 'Employee ID (NIP)' : 'NIP'} ${data.headOfProdiNip}`, { sizePt: 12 }),
                  ],
                }),
              ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.BOTTOM,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 240, line: 240 },
                  children: [pptaTextRun('__________________', { sizePt: 12 })],
                }),
              ],
            }),
          ],
        }),
        ...(data.showSecondOfficial !== false
          ? [
              new TableRow({
                children: [
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 58, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        spacing: { before: 120, after: 40, line: 240 },
                        children: [pptaTextRun(`${data.headOfDeptTitle}:`, { sizePt: 12 })],
                      }),
                      new Paragraph({
                        spacing: { after: 20, line: 240 },
                        children: [pptaTextRun(data.headOfDeptName, { sizePt: 12 })],
                      }),
                      new Paragraph({
                        spacing: { after: 180, line: 240 },
                        children: [
                          pptaTextRun(`${isEn ? 'Employee ID (NIP)' : 'NIP'} ${data.headOfDeptNip}`, { sizePt: 12 }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    borders: NO_BORDERS,
                    width: { size: 42, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.BOTTOM,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { after: 240, line: 240 },
                        children: [pptaTextRun('__________________', { sizePt: 12 })],
                      }),
                    ],
                  }),
                ],
              }),
            ]
          : []),
      ],
    }),
    ...emptyLine(2),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 58, type: WidthType.PERCENTAGE },
              children: data.templateId.startsWith('disertasi')
                ? [
                    new Paragraph({
                      spacing: { after: 40, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Closed Exam Date' : 'Tanggal Ujian Tertutup'}: ${data.examDate}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                    new Paragraph({
                      spacing: { after: 0, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Promotion Exam Date' : 'Tanggal Ujian Promosi'}: ${data.graduationMonthYear}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                  ]
                : [
                    new Paragraph({
                      spacing: { after: 0, line: 240 },
                      children: [
                        pptaTextRun(
                          `${isEn ? 'Exam Date' : 'Tanggal Ujian'}: ${data.examDate}`,
                          { sizePt: 12 },
                        ),
                      ],
                    }),
                  ],
            }),
            new TableCell({
              borders: NO_BORDERS,
              width: { size: 42, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  spacing: { after: 0, line: 240 },
                  children: [
                    pptaTextRun(
                      `${isEn ? 'Completion Date' : 'Tanggal Lulus'}: ${data.graduationMonthYear}`,
                      { sizePt: 12 },
                    ),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    }),

    // 6. PRAKATA / PREFACE
    majorHeading(isEn ? 'PREFACE' : 'PRAKATA', true),
    ...data.prakata
      .split(/\n+/)
      .filter((p) => p.trim())
      .map((p) => bodyParagraph(p.trim(), spacingSpec.lineValue, true)),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(`Bogor, ${data.graduationMonthYear}`, { sizePt: 12 })],
    }),
    ...emptyLine(2),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { line: 240 },
      children: [pptaTextRun(data.authorName, { sizePt: 12 })],
    }),

    // 7. DAFTAR ISI (REAL LIVE WORD TOC FIELD + Auto-Update on Open!), DAFTAR TABEL, DAFTAR GAMBAR
    majorHeading(isEn ? 'TABLE OF CONTENTS' : 'DAFTAR ISI', true),
    new TableOfContents(isEn ? 'Table of Contents' : 'Daftar Isi', {
      hyperlink: true,
      headingStyleRange: '1-3',
    }),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 120, after: 120, line: 240 },
      children: [
        pptaTextRun(
          isEn
            ? '(Tip: When opening in Microsoft Word, click "Yes" to update fields or right-click TOC → Update Field to refresh exact page numbers automatically.)'
            : '(Tip Word: Klik "Yes" saat membuka file atau klik kanan Daftar Isi → Update Field untuk memperbarui nomor halaman otomatis.)',
          { sizePt: 10, italics: true, color: '64748B' },
        ),
      ],
    }),

    majorHeading(isEn ? 'LIST OF TABLES' : 'DAFTAR TABEL', true),
    ...((data.tables && data.tables.length > 0)
      ? data.tables.map(
          (tbl, ti) =>
            new Paragraph({
              spacing: { after: 40, line: 240 },
              children: [
                pptaTextRun(
                  `${tbl.tableNumber.replace(/[.:]+$/, '') || String(ti + 1)}  ${normalizeTableCaptionPpta(tbl.caption)}`,
                  { sizePt: 12 },
                ),
              ],
            }),
        )
      : [
          new Paragraph({
            spacing: { line: 240 },
            children: [
              pptaTextRun(
                isEn
                  ? '1 Summary of primary evaluation parameters (omit list if only 1 table)'
                  : '1 Ringkasan parameter evaluasi utama penelitian (jika tabel hanya satu tidak perlu dibuat daftar)',
                { sizePt: 12 },
              ),
            ],
          }),
        ]),

    majorHeading(isEn ? 'LIST OF FIGURES' : 'DAFTAR GAMBAR', true),
    new Paragraph({
      spacing: { line: 240 },
      children: [
        pptaTextRun(
          isEn
            ? '1 Research methodology flowchart (omit list if only 1 figure)'
            : '1 Bagan alir tahapan penelitian (jika gambar hanya satu tidak perlu dibuat daftar)',
          { sizePt: 12 },
        ),
      ],
    }),
  ];

  // ================= SECTION 3: MAIN BODY (Arabic 1, 2, 3... Top Right / Mirror) =================
  const section3Children: (Paragraph | Table)[] = [];
  const attachedTables = data.tables || [];
  const placedTableIds = new Set<string>();

  const matchesChapterHint = (ch: ChapterContent, hint: AttachedPptaTable['targetChapterHint']) => {
    const idAndTitle = `${ch.id} ${ch.title}`.toLowerCase();
    if (hint === 'pendahuluan') return /pendahuluan|introduction/.test(idAndTitle);
    if (hint === 'metode') return /metode|method/.test(idAndTitle);
    return /hasil|result|deskripsi|description|kasus|case|topik|topic/.test(idAndTitle);
  };

  data.chapters.forEach((ch, chIdx) => {
    section3Children.push(majorHeading(`${ch.roman} ${ch.title.toUpperCase()}`, chIdx > 0));
    for (const sub of ch.subchapters) {
      section3Children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 240, after: 120, line: spacingSpec.lineValue },
          children: [pptaTextRun(`${sub.number} ${sub.title}`, { sizePt: 12, bold: true })],
        }),
      );
      for (const pText of sub.body.split(/\n+/).map((x) => x.trim()).filter(Boolean)) {
        section3Children.push(bodyParagraph(pText, spacingSpec.lineValue, true));
      }
    }

    // Automatically embed any Suplemen 5 tables targeted to this chapter!
    for (const tbl of attachedTables) {
      if (!placedTableIds.has(tbl.id) && matchesChapterHint(ch, tbl.targetChapterHint)) {
        section3Children.push(...buildPptaTableDocxNodes(tbl));
        placedTableIds.add(tbl.id);
      }
    }
  });

  // Fallback: place any remaining unplaced tables before References
  for (const tbl of attachedTables) {
    if (!placedTableIds.has(tbl.id)) {
      section3Children.push(...buildPptaTableDocxNodes(tbl));
      placedTableIds.add(tbl.id);
    }
  }

  // REFERENCES / DAFTAR PUSTAKA (auto-sorted alphabetically + Supplement 9 publisher abbreviation!)
  const sortedRefs = [...data.references].sort((a, b) =>
    a.authors.localeCompare(b.authors, 'id', { sensitivity: 'base' }),
  );
  section3Children.push(majorHeading(isEn ? 'REFERENCES' : 'DAFTAR PUSTAKA', true));
  for (const ref of sortedRefs) {
    const formatted = formatBibliographyCSE(ref, data.language, true);
    section3Children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: {
          left: PPTA_SPECS.indent.hangingBibTwips,
          hanging: PPTA_SPECS.indent.hangingBibTwips,
        },
        spacing: { before: 0, after: 80, line: 240 },
        children: formatted.segments.map((seg) =>
          pptaTextRun(seg.text, { sizePt: 12, italics: seg.italic }),
        ),
      }),
    );
  }

  // APPENDICES & BIOGRAPHY
  section3Children.push(
    majorHeading(isEn ? 'APPENDICES' : 'LAMPIRAN', true),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 120, after: 120, line: 240 },
      children: [
        pptaTextRun(
          isEn ? 'Appendix 1 Supporting research instruments and data' : 'Lampiran 1 Instrumen dan data pendukung penelitian',
          { sizePt: 12 },
        ),
      ],
    }),
    majorHeading(isEn ? 'BIOGRAPHY' : 'RIWAYAT HIDUP', true),
    ...data.biography
      .split(/\n+/)
      .map((p) => p.trim())
      .filter(Boolean)
      .map((p) => bodyParagraph(p, spacingSpec.lineValue, true)),
  );

  const doc = new Document({
    creator: 'IPB Auto PPTA 2026',
    title: primaryTitle,
    features: { updateFields: true },
    evenAndOddHeaderAndFooters: marginSpec.mirror,
    styles: {
      default: {
        document: {
          run: {
            font: FONT,
            size: ptToHalfPoints(12),
            color: '000000',
          },
          paragraph: {
            spacing: { line: spacingSpec.lineValue, before: 0, after: 0 },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: { size: pageSize, margin: pageMargins },
        },
        children: section1Children,
      },
      {
        properties: {
          type: SectionType.NEXT_PAGE,
          page: {
            size: pageSize,
            margin: pageMargins,
            pageNumbers: { start: 1, formatType: NumberFormat.LOWER_ROMAN },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: FONT,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
          even: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: FONT,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
        },
        children: section2Children,
      },
      {
        properties: {
          type: SectionType.NEXT_PAGE,
          titlePage: true,
          page: {
            size: pageSize,
            margin: pageMargins,
            pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: FONT,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
          even: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: FONT,
                    size: ptToHalfPoints(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
          first: new Header({ children: [] }),
        },
        children: section3Children,
      },
    ],
  });

  // Inject <w:mirrorMargins/> into settings.xml when mirror mode is active (exact PPTA 2026!)
  let ab = await (await Packer.toBlob(doc)).arrayBuffer();
  if (marginSpec.mirror) {
    const z = await JSZip.loadAsync(ab);
    const sf = z.file('word/settings.xml');
    if (sf) {
      const sXml = await sf.async('string');
      if (!/<w:mirrorMargins/.test(sXml)) {
        z.file('word/settings.xml', sXml.replace('</w:settings>', '<w:mirrorMargins/></w:settings>'));
        ab = await z.generateAsync({ type: 'arraybuffer' });
      }
    }
  }

  return new Blob([ab], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

/**
 * Generates an intentionally non-compliant student draft .docx containing classic violations
 * across PPTA 2026 (Letter paper, 2.54cm margins, no mirrorMargins, Calibri 11pt, 1.15 spacing,
 * missing AI declaration & Sorotan, >200-word/cited abstract, BAB I, CSE citation mistakes,
 * Supplement 4 SI unit errors like 20oC/25kg/bab ke 4/tahun 2000an, and wrong table caption).
 */
export async function generateBrokenSampleDocx(): Promise<Blob> {
  const brokenDoc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 12240, height: 15840 }, // US Letter (wrong)
            margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 }, // 2.54cm (wrong)
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({
                text: 'ANALISIS PENGARUH KELEMBAPAN TANAH DAN INTENSITAS CAHAYA MATAHARI TERHADAP PERTUMBUHAN VEGETATIF SERTA PRODUKTIVITAS TANAMAN PADI SAWAH DI KABUPATEN BOGOR JAWA BARAT INDONESIA',
                font: 'Calibri',
                size: 26,
                bold: true,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: 'Budi Pratama - A2401211099', font: 'Calibri', size: 22 })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 240, after: 120 },
            children: [new TextRun({ text: 'ABSTRAK', font: 'Calibri', size: 24, bold: true })],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { line: 276 },
            children: [
              new TextRun({
                text: 'Penelitian ini mengkaji hubungan kelembapan tanah dan produktivitas tanaman padi di Kabupaten Bogor. Menurut penelitian sebelumnya (Wijaya, 2024), kelembapan tanah sangat berpengaruh terhadap pertumbuhan vegetatif pada suhu 20oC dengan beban 25kg.',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [
              new TextRun({
                text: 'Kata kunci: padi, kelembapan tanah, IoT, agronomi',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 240, after: 120 },
            children: [new TextRun({ text: 'BAB I PENDAHULUAN', font: 'Arial', size: 24, bold: true })],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { line: 276 },
            children: [
              new TextRun({
                text: 'Produksi pangan nasional merupakan pilar strategis sejak tahun 2000an (Santoso, 2023). Studi terbaru oleh Rahmawati dkk. 2022 serta kolaborasi (Wijaya & Pratama, 2024) pada bab ke 4 mencatat suhu optimal 28oC dengan frekuensi sensor 50Hz dan gaya tekan 100N pada 3.764 sampel lahan. Dalam analisa resiko ini dimana kita melihat aktifitas praktek lapangan masih perlu ditingkatkan.',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 120, after: 80 },
            children: [
              new TextRun({
                text: 'Tabel 1. Ringkasan pengukuran kadar air tanah pada tiga plot pengamatan.',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 240, after: 120 },
            children: [new TextRun({ text: 'BAB II METODE', font: 'Arial', size: 24, bold: true })],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { line: 276 },
            children: [
              new TextRun({
                text: 'Pengambilan data dilakukan di Kebun Percobaan Cikabayan IPB University menggunakan sensor kelembapan tanah 50Hz dengan interval pencatatan setiap 15 menit.',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 240, after: 120 },
            children: [new TextRun({ text: 'DAFTAR PUSTAKA', font: 'Calibri', size: 24, bold: true })],
          }),
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { line: 276 },
            children: [
              new TextRun({
                text: 'Wijaya A. 2024. Sistem pemantauan kelembapan tanah berbasis sensor. Jurnal Agronomi Indonesia 12(1):10-20.',
                font: 'Calibri',
                size: 22,
              }),
            ],
          }),
        ],
      },
    ],
  });

  return Packer.toBlob(brokenDoc);
}
