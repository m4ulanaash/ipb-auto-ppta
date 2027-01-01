import JSZip from 'jszip';
import type { AttachedPptaTable, PptaTemplateData } from './pptaGenerator';
import {
  IPB_FACULTIES,
  PPTA_TEMPLATES,
  type ReferenceEntry,
  type ReferenceType,
  abbreviatePublisherSupplement9,
  sortKeywordsAlphabetically,
} from './pptaRules';
import { normalizeTableCaptionPpta } from './abstractAndTableGen';

/**
 * Smart filename convention inspired by raihanpka/ipb-thesis-latex:
 * e.g. "Skripsi_Ilmu_Komputer_Maulana_Syarif_Mei_2026.docx"
 */
export function buildSmartFileName(data: PptaTemplateData, ext: 'docx' | 'zip' | 'bib'): string {
  const tpl = PPTA_TEMPLATES[data.templateId];
  const sanitize = (s: string) =>
    s
      .trim()
      .replace(/[^a-zA-Z0-9\s-]/g, '')
      .replace(/\s+/g, '_')
      .slice(0, 40);
  const work = sanitize(
    data.language === 'en' ? tpl.workTitleEn : tpl.workTitleId,
  );
  const prodi = sanitize(data.studyProgram || 'IPB');
  const author = sanitize(data.authorName || 'Mahasiswa');
  const datePart = sanitize(data.graduationMonthYear || data.year || '2026');
  return `${work}_${prodi}_${author}_${datePart}.${ext}`;
}

/**
 * Escapes special LaTeX characters safely.
 */
function escTex(text: string): string {
  return text
    .replace(/\\/g, '\\textbackslash{}')
    .replace(/&/g, '\\&')
    .replace(/%/g, '\\%')
    .replace(/\$/g, '\\$')
    .replace(/#/g, '\\#')
    .replace(/_/g, '\\_')
    .replace(/\{/g, '\\{')
    .replace(/\}/g, '\\}')
    .replace(/~/g, '\\textasciitilde{}')
    .replace(/\^/g, '\\textasciicircum{}');
}

/**
 * Converts BibTeX author string ("Wijaya, Ahmad and Santoso, Budi") to CSE format ("Wijaya A, Santoso B").
 */
function bibAuthorsToCse(raw: string): string {
  const people = raw
    .replace(/\s+/g, ' ')
    .split(/\s+and\s+/i)
    .map((p) => p.trim())
    .filter(Boolean);

  return people
    .map((person) => {
      if (person.includes(',')) {
        const [last, rest] = person.split(',').map((s) => s.trim());
        const initials = (rest || '')
          .split(/\s+/)
          .filter(Boolean)
          .map((w) => w[0]?.toUpperCase() || '')
          .join('');
        return initials ? `${last} ${initials}` : last;
      }
      const parts = person.split(/\s+/).filter(Boolean);
      if (parts.length === 1) return parts[0];
      const last = parts[parts.length - 1];
      const initials = parts
        .slice(0, -1)
        .map((w) => w[0]?.toUpperCase() || '')
        .join('');
      return `${last} ${initials}`;
    })
    .join(', ');
}

/**
 * Parses a BibTeX (.bib) string into ReferenceEntry[] compatible with PPTA IPB CSE 9th!
 */
export function parseBibtexToReferences(bibText: string): ReferenceEntry[] {
  const entries: ReferenceEntry[] = [];
  const entryRegex = /@(\w+)\s*\{\s*([^,]+),([\s\S]*?)\n\s*\}(?=\s*@|\s*$)/g;
  let match: RegExpExecArray | null;
  let idx = 0;

  // Normalize endings to help match last entry cleanly
  const normalized = `${bibText.replace(/\r\n/g, '\n').trim()}\n`;

  while ((match = entryRegex.exec(normalized)) !== null) {
    const rawType = match[1].toLowerCase();
    const body = match[3];

    const getField = (name: string): string => {
      const re = new RegExp(`(?:^|[,\\n])\\s*${name}\\s*=\\s*(?:\\{([\\s\\S]*?)\\}|"([\\s\\S]*?)"|(\\d+))`, 'i');
      const m = body.match(re);
      const val = m ? m[1] ?? m[2] ?? m[3] ?? '' : '';
      return val.replace(/\s+/g, ' ').replace(/[{}]/g, '').trim();
    };

    let type: ReferenceType = 'journal';
    if (rawType === 'book' || rawType === 'inbook' || rawType === 'incollection') type = 'book';
    else if (rawType === 'inproceedings' || rawType === 'conference') type = 'proceeding';
    else if (rawType === 'phdthesis' || rawType === 'mastersthesis' || rawType === 'thesis') type = 'thesis';
    else if (rawType === 'misc' || rawType === 'online' || rawType === 'electronic') type = 'website';

    const rawAuthor = getField('author') || getField('editor') || 'Anonim';
    const title = getField('title');
    if (!title) continue;

    const source =
      getField('journal') ||
      getField('journaltitle') ||
      getField('booktitle') ||
      getField('publisher') ||
      getField('school') ||
      getField('institution') ||
      getField('howpublished') ||
      '';

    entries.push({
      id: `bib-${Date.now()}-${idx++}`,
      type,
      authors: bibAuthorsToCse(rawAuthor),
      year: getField('year') || getField('date').slice(0, 4) || '2025',
      title,
      source: type === 'book' ? abbreviatePublisherSupplement9(source) : source,
      city: getField('address') || getField('location') || undefined,
      volume: getField('volume') || undefined,
      issue: getField('number') || getField('issue') || undefined,
      pages: getField('pages').replace(/--/g, '-') || undefined,
      doiOrUrl: getField('doi') || getField('url') || undefined,
      accessedDate: getField('urldate') || undefined,
    });
  }

  return entries;
}

/**
 * Exports ReferenceEntry[] to a clean BibTeX (.bib) file ready for LaTeX / Zotero / Mendeley.
 */
export function exportReferencesToBibtex(refs: ReferenceEntry[]): string {
  return refs
    .map((ref, idx) => {
      const firstSurname = (ref.authors.split(/[,;]/)[0] || 'anonim')
        .trim()
        .split(/\s+/)[0]
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '');
      const key = `${firstSurname || 'ref'}${ref.year || '2025'}${idx > 0 ? String.fromCharCode(97 + (idx % 26)) : ''}`;

      const bibAuthors = ref.authors
        .split(/[;,]/)
        .map((a) => a.trim())
        .filter(Boolean)
        .map((a) => {
          const parts = a.split(/\s+/);
          if (parts.length >= 2) {
            return `${parts[0]}, ${parts.slice(1).join(' ')}`;
          }
          return a;
        })
        .join(' and ');

      const bibType =
        ref.type === 'book'
          ? 'book'
          : ref.type === 'proceeding'
            ? 'inproceedings'
            : ref.type === 'thesis'
              ? 'mastersthesis'
              : ref.type === 'website'
                ? 'online'
                : 'article';

      const lines = [
        `@${bibType}{${key},`,
        `  author    = {${bibAuthors}},`,
        `  year      = {${ref.year}},`,
        `  title     = {${ref.title}},`,
      ];

      if (ref.type === 'journal') {
        if (ref.source) lines.push(`  journal   = {${ref.source}},`);
        if (ref.volume) lines.push(`  volume    = {${ref.volume}},`);
        if (ref.issue) lines.push(`  number    = {${ref.issue}},`);
        if (ref.pages) lines.push(`  pages     = {${ref.pages.replace(/-/g, '--')}},`);
      } else if (ref.type === 'book') {
        if (ref.source) lines.push(`  publisher = {${abbreviatePublisherSupplement9(ref.source)}},`);
        if (ref.city) lines.push(`  address   = {${ref.city}},`);
      } else if (ref.type === 'proceeding') {
        if (ref.source) lines.push(`  booktitle = {${ref.source}},`);
        if (ref.city) lines.push(`  address   = {${ref.city}},`);
        if (ref.pages) lines.push(`  pages     = {${ref.pages.replace(/-/g, '--')}},`);
      } else if (ref.type === 'thesis') {
        lines.push(`  school    = {${ref.source || 'Institut Pertanian Bogor'}},`);
        if (ref.city) lines.push(`  address   = {${ref.city}},`);
      } else {
        if (ref.source) lines.push(`  organization = {${ref.source}},`);
        if (ref.accessedDate) lines.push(`  urldate   = {${ref.accessedDate}},`);
      }

      if (ref.doiOrUrl) {
        if (/^https?:\/\//i.test(ref.doiOrUrl)) {
          lines.push(`  url       = {${ref.doiOrUrl}},`);
        } else {
          lines.push(`  doi       = {${ref.doiOrUrl}},`);
        }
      }
      lines.push('}');
      return lines.join('\n');
    })
    .join('\n\n');
}

function renderLatexBooktabsTable(tbl: AttachedPptaTable): string {
  const colSpec = tbl.alignments.map((a) => (a === 'center' ? 'c' : a === 'right' ? 'r' : 'l')).join('');
  const cleanCaption = escTex(normalizeTableCaptionPpta(tbl.caption));
  const headerLine = tbl.headers.map((h) => `\\textbf{${escTex(h)}}`).join(' & ') + ' \\\\';
  const bodyLines = tbl.rows
    .map((r) => tbl.headers.map((_, ci) => escTex(r[ci] || '')).join(' & ') + ' \\\\')
    .join('\n');

  const notes: string[] = [];
  let idx = 0;
  const letters = 'abcdefghij';
  if (tbl.sourceNote.trim()) {
    notes.push(
      `\\textsuperscript{${letters[idx++]}} ${tbl.language === 'en' ? 'Source' : 'Sumber'}: ${escTex(tbl.sourceNote.trim())}`,
    );
  }
  for (const fn of tbl.footnotes.filter((f) => f.trim())) {
    notes.push(`\\textsuperscript{${letters[idx++] || '*'}} ${escTex(fn.trim())}`);
  }

  return `
\\begin{table}[htbp]
\\centering
\\caption{${cleanCaption}}
\\label{tab:tabel-${tbl.tableNumber.replace(/[^0-9a-zA-Z]/g, '') || '1'}}
\\begin{tabular}{${colSpec}}
\\toprule
${headerLine}
\\midrule
${bodyLines}
\\bottomrule
\\end{tabular}
${notes.length > 0 ? `\\begin{flushleft}\\footnotesize\n${notes.join('\\\\\n')}\n\\end{flushleft}` : ''}
\\end{table}
`;
}

/**
 * Generates a complete Overleaf / Tectonic / LuaLaTeX ready ZIP project adapted to PPTA IPB 2026
 * (inspired by raihanpka/ipb-thesis-latex architecture: modular src/config, src/preliminaries, src/chapters, src/refs).
 */
export async function generateOverleafLatexZip(data: PptaTemplateData): Promise<Blob> {
  const zip = new JSZip();
  const isEn = data.language === 'en';
  const faculty = IPB_FACULTIES.find((f) => f.code === data.facultyCode) || IPB_FACULTIES[0];
  const tpl = PPTA_TEMPLATES[data.templateId];
  const workTitle = isEn ? tpl.workTitleEn : tpl.workTitleId;
  const primaryTitle = isEn ? data.titleEn : data.titleId;
  const kwId = sortKeywordsAlphabetically(data.keywordsId).join(', ');
  const kwEn = sortKeywordsAlphabetically(data.keywordsEn).join(', ');

  // 1. Copy official IPB logo PNG into src/resources/ipb-logo.png
  try {
    const resp = await fetch('/ipb-logo.png');
    if (resp.ok) {
      zip.file('src/resources/ipb-logo.png', await resp.arrayBuffer());
    }
  } catch {
    // ignore if unavailable
  }

  // 2. README-OVERLEAF.md
  zip.file(
    'README-OVERLEAF.md',
    `# Proyek LaTeX PPTA IPB 2026 (Generated by IPB Auto PPTA)

Proyek ini diadaptasi dari standar **PPTA IPB 2026** dan struktur modular \`raihanpka/ipb-thesis-latex\`.

## Cara Pakai di Overleaf (Paling Mudah)
1. Buka [Overleaf](https://www.overleaf.com/) → **New Project** → **Upload Project** → pilih file \`.zip\` ini.
2. Klik **Menu** (pojok kiri atas) → ubah **Compiler** ke **LuaLaTeX** (atau **XeLaTeX**) dan **Main document** ke \`src/main.tex\`.
3. Klik **Recompile** → PDF siap diunduh!

## Cara Kompilasi Lokal (Tectonic / TeX Live)
\`\`\`bash
# Menggunakan Tectonic (ringan, auto-download paket):
tectonic -Z search-path=. -Z search-path=src/config -Z search-path=src src/main.tex

# Atau menggunakan LuaLaTeX + latexmk:
latexmk -lualatex src/main.tex
\`\`\`
`,
  );

  // 3. src/config/ipb-thesis.sty (Self-contained PPTA 2026 LaTeX Style)
  zip.file(
    'src/config/ipb-thesis.sty',
    `\\NeedsTeXFormat{LaTeX2e}
\\ProvidesPackage{ipb-thesis}[2026/12/28 IPB Auto PPTA 2026]

\\RequirePackage{iftex}
\\ifPDFTeX
  \\RequirePackage[T1]{fontenc}
  \\RequirePackage[utf8]{inputenc}
  \\RequirePackage{newtxtext,newtxmath}
\\else
  \\RequirePackage{fontspec}
  \\IfFontExistsTF{Times New Roman}{\\setmainfont{Times New Roman}}{\\setmainfont{TeX Gyre Termes}}
\\fi
\\RequirePackage[${isEn ? 'main=english,indonesian' : 'main=indonesian,english'}]{babel}
\\frenchspacing
\\RequirePackage[a4paper,inner=4cm,outer=3cm,top=3cm,bottom=3cm,headheight=15pt,headsep=12pt]{geometry}
\\RequirePackage{setspace}
\\setstretch{${data.spacingMode === 'final_1.0' ? '1.0' : data.spacingMode === 'draft_1.5' ? '1.5' : '2.0'}}
\\RequirePackage{indentfirst}
\\setlength{\\parindent}{1cm}
\\setlength{\\parskip}{0pt}
\\RequirePackage{graphicx}
\\RequirePackage{booktabs}
\\RequirePackage{array}
\\RequirePackage{titlesec}
\\RequirePackage{fancyhdr}
\\RequirePackage{etoolbox}
\\RequirePackage[hidelinks]{hyperref}
\\RequirePackage[style=authoryear,backend=biber,maxcitenames=2,maxbibnames=10]{biblatex}

% Penomoran Bab Romawi tanpa kata "BAB" (14pt Bold Kapital Tengah)
\\renewcommand{\\thechapter}{\\Roman{chapter}}
\\renewcommand{\\thesection}{\\arabic{chapter}.\\arabic{section}}
\\renewcommand{\\thesubsection}{\\arabic{chapter}.\\arabic{section}.\\arabic{subsection}}
\\titleformat{\\chapter}[block]{\\centering\\fontsize{14pt}{17pt}\\selectfont\\bfseries}{\\thechapter\\hspace{1em}}{0pt}{\\MakeUppercase}
\\titlespacing*{\\chapter}{0pt}{0pt}{24pt}
\\titleformat{\\section}{\\fontsize{12pt}{15pt}\\selectfont\\bfseries}{\\thesection\\hspace{0.8em}}{0pt}{}
\\titlespacing*{\\section}{0pt}{18pt}{8pt}
\\titleformat{\\subsection}{\\fontsize{12pt}{15pt}\\selectfont\\normalfont}{\\thesubsection\\hspace{0.8em}}{0pt}{}
\\titlespacing*{\\subsection}{0pt}{12pt}{6pt}

% Header mirror untuk halaman bolak-balik (nomor halaman pojok atas kanan/kiri)
\\pagestyle{fancy}
\\fancyhf{}
\\fancyhead[RO,LE]{\\thepage}
\\renewcommand{\\headrulewidth}{0pt}
\\fancypagestyle{plain}{\\fancyhf{}\\renewcommand{\\headrulewidth}{0pt}}

\\newcommand{\\ipbprelimheading}[1]{%
  \\clearpage
  \\begin{center}
  {\\fontsize{14pt}{17pt}\\selectfont\\bfseries #1\\par}
  \\end{center}
  \\vspace{12pt}
}
`,
  );

  // 4. src/config/information.tex (Single source of truth)
  zip.file(
    'src/config/information.tex',
    `% Satu sumber kebenaran metadata PPTA IPB 2026
\\newcommand{\\Universitas}{${isEn ? 'IPB University' : 'Institut Pertanian Bogor'}}
\\newcommand{\\JenisTugasAkhir}{${escTex(workTitle)}}
\\newcommand{\\JudulSkripsi}{${escTex(data.titleId)}}
\\newcommand{\\JudulSkripsiInggris}{${escTex(data.titleEn)}}
\\newcommand{\\NamaPenulis}{${escTex(data.authorName)}}
\\newcommand{\\NIM}{${escTex(data.nim)}}
\\newcommand{\\Fakultas}{${escTex(isEn ? faculty.englishName : faculty.name)}}
\\newcommand{\\ProgramStudi}{${escTex(data.studyProgram)}}
\\newcommand{\\GelarSarjana}{${escTex(data.degreeName)}}
\\newcommand{\\KotaUniversitas}{Bogor}
\\newcommand{\\Tahun}{${escTex(data.year)}}
\\newcommand{\\BulanTahunDokumen}{${escTex(data.graduationMonthYear)}}
\\newcommand{\\TanggalUjian}{${escTex(data.examDate)}}
\\newcommand{\\TanggalLulus}{${escTex(data.graduationMonthYear)}}

% Deklarasi Penggunaan AI (Wajib PPTA 2026)
\\newcommand{\\MenggunakanAI}{${data.usedAi ? 'true' : 'false'}}
\\newcommand{\\NamaAlatAI}{${escTex(data.aiToolsUsed)}}
\\newcommand{\\TujuanPenggunaanAI}{${escTex(data.aiUsageReason)}}

% Pembimbing, Penguji, & Pengesahan
\\newcommand{\\NamaPembimbingSatu}{${escTex(data.supervisor1Name)}}
\\newcommand{\\NamaPembimbingDua}{${escTex(data.supervisor2Name)}}
\\newcommand{\\NamaPengujiSatu}{${escTex(data.examiner1Name)}}
\\newcommand{\\NamaPengujiDua}{${escTex(data.examiner2Name)}}
\\newcommand{\\NamaKetuaProgramStudi}{${escTex(data.headOfProdiName)}}
\\newcommand{\\NIPKetuaProgramStudi}{${escTex(data.headOfProdiNip)}}
\\newcommand{\\TampilkanPejabatKedua}{${data.showSecondOfficial !== false ? 'true' : 'false'}}
\\newcommand{\\JabatanPejabatKedua}{${escTex(data.headOfDeptTitle)}}
\\newcommand{\\NamaPejabatKedua}{${escTex(data.headOfDeptName)}}
\\newcommand{\\NIPPejabatKedua}{${escTex(data.headOfDeptNip)}}

% Kata Kunci & Abstrak Grafis
\\newcommand{\\KataKunci}{${escTex(kwId)}}
\\newcommand{\\Keywords}{${escTex(kwEn)}}
\\newcommand{\\JudulAbstrakGrafis}{${escTex(data.graphicalAbstractTitleId)}}
\\newcommand{\\JudulAbstrakGrafisInggris}{${escTex(data.graphicalAbstractTitleEn)}}
`,
  );

  // 5. Preliminaries (Exact 2026 layout inspired by raihanpka/ipb-thesis-latex!)
  zip.file(
    'src/preliminaries/cover.tex',
    `\\thispagestyle{empty}
\\begin{center}
\\vspace*{0.9cm}
\\includegraphics[width=2.5cm]{src/resources/ipb-logo.png}

\\vspace{1.0cm}
{\\fontsize{14pt}{17pt}\\selectfont\\bfseries \\MakeUppercase{\\Universitas}\\par}

\\vspace{1.6cm}
{\\fontsize{14pt}{17pt}\\selectfont\\bfseries \\MakeUppercase{${escTex(primaryTitle)}}\\par}

\\vspace{1.8cm}
{\\fontsize{14pt}{17pt}\\selectfont\\bfseries \\JenisTugasAkhir\\par}

\\vspace{3.8cm}
{\\fontsize{14pt}{17pt}\\selectfont\\bfseries
\\MakeUppercase{\\NamaPenulis}\\par
\\NIM\\par}

\\vspace{3.4cm}
{\\fontsize{14pt}{17pt}\\selectfont\\bfseries
\\MakeUppercase{\\Fakultas}\\par
\\MakeUppercase{\\ProgramStudi}\\par
\\MakeUppercase{\\KotaUniversitas}\\par
\\Tahun\\par}
\\end{center}
`,
  );

  zip.file(
    'src/preliminaries/pernyataan.tex',
    `\\thispagestyle{empty}
\\ipbprelimheading{${isEn ? `DECLARATION ON ${escTex(workTitle)},\\\\INFORMATION SOURCES, USE OF AI, AND\\\\COPYRIGHT TRANSFER` : `PERNYATAAN MENGENAI ${escTex(workTitle)},\\\\SUMBER INFORMASI, PENGGUNAAN AI, DAN\\\\PELIMPAHAN HAK CIPTA`}}

${
  isEn
    ? `I hereby declare that the ${escTex(workTitle.toLowerCase())} entitled \`\`\\JudulSkripsiInggris'' is one of the requirements to obtain the degree of \\GelarSarjana. This work is my own, completed under the guidance of my supervisor(s), and has not been submitted in any form to any other higher education institution. Sources of information derived or quoted from published or unpublished works by other authors have been cited in the text and included in the References at the end of this work.`
    : `Dengan ini saya menyatakan bahwa ${escTex(workTitle.toLowerCase())} dengan judul \`\`\\JudulSkripsi'' merupakan salah satu syarat untuk memperoleh gelar \\GelarSarjana. Karya ini adalah karya saya dengan arahan dari dosen pembimbing dan belum diajukan dalam bentuk apa pun kepada perguruan tinggi mana pun. Sumber informasi yang berasal atau dikutip dari karya yang diterbitkan maupun tidak diterbitkan dari penulis lain telah disebutkan dalam teks dan dicantumkan dalam Daftar Pustaka di bagian akhir karya ini.`
}

\\ifdefstring{\\MenggunakanAI}{true}{%
  ${
    isEn
      ? 'In the preparation of this work, I used the assistance of artificial intelligence, specifically \\NamaAlatAI{}, for \\TujuanPenggunaanAI. After using that tool/service, I reviewed and edited the content as necessary and take full responsibility for the content of this final work.'
      : 'Dalam penyusunan karya ini, saya menggunakan bantuan kecerdasan buatan \\NamaAlatAI{} untuk \\TujuanPenggunaanAI. Setelah menggunakan alat/layanan tersebut, saya meninjau dan menyunting konten sesuai kebutuhan serta bertanggung jawab penuh atas isi karya tugas akhir ini.'
  }
}{%
  ${
    isEn
      ? 'In the preparation of this work, I did not use the assistance of generative artificial intelligence. I take full responsibility for the entire content of this final work.'
      : 'Dalam penyusunan karya ini, saya tidak menggunakan bantuan kecerdasan buatan generatif. Saya bertanggung jawab penuh atas seluruh isi karya tugas akhir ini.'
  }
}

${
  isEn
    ? 'I hereby transfer the copyright of my written work to IPB University.'
    : 'Dengan ini saya melimpahkan hak cipta dari karya tulis saya kepada Institut Pertanian Bogor.'
}

\\vspace{0.6cm}
\\begin{flushright}
\\KotaUniversitas, \\BulanTahunDokumen\\\\[1.2cm]
\\NamaPenulis\\\\
\\NIM
\\end{flushright}

\\vfill
\\begin{center}
{\\fontsize{14pt}{17pt}\\selectfont
\\copyright{} ${isEn ? 'Copyright by IPB, \\Tahun\\\\Copyright protected by Law' : 'Hak Cipta milik IPB, \\Tahun\\\\Hak Cipta dilindungi Undang-Undang'}\\par}
\\end{center}

\\noindent ${
      isEn
        ? 'It is prohibited to quote part or the entirety of this written work without citing or mentioning the source. It is prohibited to publish and reproduce part or the entirety of this written work in any form without permission from IPB.'
        : 'Dilarang mengutip sebagian atau seluruh karya tulis ini tanpa mencantumkan atau menyebutkan sumbernya. Dilarang mengumumkan dan memperbanyak sebagian atau seluruh karya tulis ini dalam bentuk apa pun tanpa izin IPB.'
    }
`,
  );

  zip.file(
    'src/preliminaries/sorotan.tex',
    `\\ipbprelimheading{SOROTAN}
\\noindent\\textbf{\\MakeUppercase{\\NamaPenulis}.} \\JudulSkripsi. Dibimbing oleh \\NamaPembimbingSatu${data.supervisor2Name ? ' dan \\NamaPembimbingDua' : ''}.
\\begin{itemize}
${data.highlightsId
  .filter((h) => h.trim())
  .map((h) => `  \\item ${escTex(h)}`)
  .join('\n')}
\\end{itemize}

\\ipbprelimheading{HIGHLIGHTS}
\\noindent\\textbf{\\MakeUppercase{\\NamaPenulis}.} \\JudulSkripsiInggris. Supervised by \\NamaPembimbingSatu${data.supervisor2Name ? ' and \\NamaPembimbingDua' : ''}.
\\begin{itemize}
${data.highlightsEn
  .filter((h) => h.trim())
  .map((h) => `  \\item \\textit{${escTex(h)}}`)
  .join('\n')}
\\end{itemize}
`,
  );

  zip.file(
    'src/preliminaries/abstrak-grafis.tex',
    `\\ipbprelimheading{${isEn ? 'GRAPHICAL ABSTRACT' : 'ABSTRAK GRAFIS'}}
\\vspace*{\\fill}
\\begin{center}
\\fbox{\\parbox[c][8cm][c]{0.85\\textwidth}{\\centering\\textit{Sisipkan Gambar Abstrak Grafis di Sini (Minimal 300 DPI)}}}

\\vspace{0.6cm}
\\textbf{${isEn ? '\\JudulAbstrakGrafisInggris' : '\\JudulAbstrakGrafis'}}
\\end{center}
\\vspace*{\\fill}
`,
  );

  zip.file(
    'src/abstract/abstract-id.tex',
    `\\ipbprelimheading{ABSTRAK}
\\noindent\\textbf{\\MakeUppercase{\\NamaPenulis}.} \\JudulSkripsi. Dibimbing oleh \\NamaPembimbingSatu${data.supervisor2Name ? ' dan \\NamaPembimbingDua' : ''}.

\\vspace{10pt}
${isEn ? `\\textit{${escTex(data.abstractId)}}` : escTex(data.abstractId)}

\\vspace{10pt}
\\noindent\\textbf{Kata kunci:} \\KataKunci
`,
  );

  zip.file(
    'src/abstract/abstract-en.tex',
    `\\ipbprelimheading{ABSTRACT}
\\begin{otherlanguage}{english}
\\noindent\\textbf{\\MakeUppercase{\\NamaPenulis}.} \\JudulSkripsiInggris. Supervised by \\NamaPembimbingSatu${data.supervisor2Name ? ' and \\NamaPembimbingDua' : ''}.

\\vspace{10pt}
${isEn ? escTex(data.abstractEn) : `\\textit{${escTex(data.abstractEn)}}`}

\\vspace{10pt}
\\noindent\\textbf{\\textit{Keywords:}} \\textit{\\Keywords}
\\end{otherlanguage}
`,
  );

  zip.file(
    'src/preliminaries/tim-penguji.tex',
    `\\clearpage\\thispagestyle{empty}
\\noindent ${isEn ? `Examiner Panel in the ${escTex(workTitle)} Exam:` : `Tim Penguji pada Ujian ${escTex(workTitle)}:`}
\\begin{enumerate}
  \\item \\NamaPengujiSatu
${data.examiner2Name ? '  \\item \\NamaPengujiDua' : ''}
\\end{enumerate}
`,
  );

  zip.file(
    'src/preliminaries/lembar-persetujuan.tex',
    `\\clearpage\\thispagestyle{empty}
\\noindent
\\begin{tabular}{@{}p{3.2cm}@{\\hspace{0.2cm}}p{0.2cm}@{\\hspace{0.2cm}}p{0.62\\textwidth}@{}}
${isEn ? `${escTex(workTitle)} Title` : `Judul ${escTex(workTitle.charAt(0) + workTitle.slice(1).toLowerCase())}`} & : & ${isEn ? '\\JudulSkripsiInggris' : '\\JudulSkripsi'} \\\\
${isEn ? 'Name' : 'Nama'} & : & \\NamaPenulis \\\\
${isEn ? 'Student ID (NIM)' : 'NIM'} & : & \\NIM
\\end{tabular}

\\vspace{2.0cm}
\\begin{center}${isEn ? 'Approved by' : 'Disetujui oleh'}\\end{center}
\\vspace{0.8cm}

\\noindent
\\begin{tabular}{p{8.0cm}>{\\raggedleft\\arraybackslash}p{4.2cm}}
${isEn ? '1st supervisor:' : 'Pembimbing 1:'}\\newline \\NamaPembimbingSatu & \\mbox{}\\newline\\rule{4cm}{0.4pt} ${
      data.supervisor2Name
        ? `\\\\[1.6cm]\n${isEn ? '2nd supervisor:' : 'Pembimbing 2:'}\\newline \\NamaPembimbingDua & \\mbox{}\\newline\\rule{4cm}{0.4pt}`
        : ''
    }
\\end{tabular}

\\vspace{1.4cm}
\\begin{center}${isEn ? 'Acknowledged by' : 'Diketahui oleh'}\\end{center}
\\vspace{0.6cm}

\\noindent
\\begin{tabular}{p{8.0cm}>{\\raggedleft\\arraybackslash}p{4.2cm}}
${isEn ? 'Head of Study Program:' : 'Ketua Program Studi \\ProgramStudi:'}\\newline \\NamaKetuaProgramStudi\\newline NIP \\NIPKetuaProgramStudi & \\mbox{}\\newline\\rule{4cm}{0.4pt}
\\ifdefstring{\\TampilkanPejabatKedua}{true}{\\\\[1.6cm]
\\JabatanPejabatKedua:\\newline \\NamaPejabatKedua\\newline NIP \\NIPPejabatKedua & \\mbox{}\\newline\\rule{4cm}{0.4pt}}{}
\\end{tabular}

\\vfill
\\noindent
\\begin{tabular*}{\\textwidth}{@{\\extracolsep{\\fill}}ll@{}}
${isEn ? 'Exam Date' : 'Tanggal Ujian'}: \\TanggalUjian & ${isEn ? 'Completion Date' : 'Tanggal Lulus'}: \\TanggalLulus
\\end{tabular*}
`,
  );

  zip.file(
    'src/preliminaries/prakata.tex',
    `\\ipbprelimheading{${isEn ? 'PREFACE' : 'PRAKATA'}}
${escTex(data.prakata)}

\\vspace{1.2cm}
\\begin{flushright}
\\KotaUniversitas, \\BulanTahunDokumen\\\\[1.4cm]
\\NamaPenulis
\\end{flushright}
`,
  );

  // 6. Chapters + Embedded Supplement 5 Booktabs Tables
  const attachedTables = data.tables || [];
  const placedIds = new Set<string>();
  const chapterIncludes: string[] = [];

  data.chapters.forEach((ch, idx) => {
    const fileName = `src/chapters/chapter-${idx + 1}.tex`;
    chapterIncludes.push(`\\input{src/chapters/chapter-${idx + 1}}`);
    const sectionsTex = ch.subchapters
      .map(
        (sub) => `\\section{${escTex(sub.title)}}\n${sub.body
          .split(/\n+/)
          .filter((p) => p.trim())
          .map((p) => escTex(p.trim()))
          .join('\n\n')}`,
      )
      .join('\n\n');

    let tablesTex = '';
    const chLower = `${ch.id} ${ch.title}`.toLowerCase();
    for (const tbl of attachedTables) {
      if (placedIds.has(tbl.id)) continue;
      const hit =
        (tbl.targetChapterHint === 'pendahuluan' && /pendahuluan|introduction/.test(chLower)) ||
        (tbl.targetChapterHint === 'metode' && /metode|method/.test(chLower)) ||
        (tbl.targetChapterHint === 'hasil' && /hasil|result|deskripsi|description|kasus|case|topik|topic/.test(chLower));
      if (hit) {
        tablesTex += renderLatexBooktabsTable(tbl);
        placedIds.add(tbl.id);
      }
    }

    zip.file(fileName, `\\chapter{${escTex(ch.title)}}\n\n${sectionsTex}\n${tablesTex}`);
  });

  // 7. Backmatter & BibTeX
  zip.file('src/refs/daftar-pustaka.bib', exportReferencesToBibtex(data.references));
  zip.file(
    'src/backmatter/riwayat-hidup.tex',
    `\\ipbprelimheading{${isEn ? 'BIOGRAPHY' : 'RIWAYAT HIDUP'}}
${escTex(data.biography)}
`,
  );

  // 8. src/main.tex
  zip.file(
    'src/main.tex',
    `\\documentclass[12pt,a4paper,twoside,openany]{book}
\\usepackage{src/config/ipb-thesis}
\\addbibresource{src/refs/daftar-pustaka.bib}
\\input{src/config/information}

\\begin{document}
\\input{src/preliminaries/cover}
\\input{src/preliminaries/pernyataan}

\\frontmatter
\\pagenumbering{roman}
\\input{src/preliminaries/sorotan}
\\input{src/preliminaries/abstrak-grafis}
${isEn ? '\\input{src/abstract/abstract-en}\n\\input{src/abstract/abstract-id}' : '\\input{src/abstract/abstract-id}\n\\input{src/abstract/abstract-en}'}
\\input{src/preliminaries/tim-penguji}
\\input{src/preliminaries/lembar-persetujuan}
\\input{src/preliminaries/prakata}
\\tableofcontents
\\listoftables
\\listoffigures

\\mainmatter
\\pagenumbering{arabic}
${chapterIncludes.join('\n')}

\\clearpage
\\nocite{*}
\\printbibliography[title={${isEn ? 'REFERENCES' : 'DAFTAR PUSTAKA'}}]
\\input{src/backmatter/riwayat-hidup}
\\end{document}
`,
  );

  return zip.generateAsync({ type: 'blob' });
}
