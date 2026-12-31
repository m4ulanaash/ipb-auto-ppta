import {
  PPTA_SPECS,
  countContentWordsExcludingPrepositions,
} from '../../pptaRules';
import { getBlocksByKind, getParagraphsInBlock } from '../sectionSegmenter';
import type { CheckItem, IssueLocation, ParsedDocxContext } from '../types';

export interface CoverFrontMatterOutput {
  checks: CheckItem[];
  hasCoverLogo: boolean;
}

const SCHOOL_ACRONYM_PARENS_RE =
  /(?:SEKOLAH|FAKULTAS)\s+[A-Z\s,&-]{6,}\(([A-Z]{2,6})\)/i;

export function runCoverAndFrontMatterChecks(
  ctx: ParsedDocxContext,
): CoverFrontMatterOutput {
  const checks: CheckItem[] = [];
  const fullJoinedText = ctx.paragraphs
    .filter((p) => !p.isEmpty)
    .map((p) => [p.trimmed, p.textboxText].filter(Boolean).join('\n'))
    .join('\n');

  // ==================== 1. COVER PAGE, IPB LOGO & TITLE ====================
  const coverBlocks = getBlocksByKind(ctx, 'cover');
  const coverIssues: string[] = [];
  const coverFatalIssues: string[] = [];
  const coverFindings: IssueLocation[] = [];
  let hasCoverLogo = false;
  let coverLogoSummary = 'Logo IPB tidak ditemukan';
  let detectedCoverTitle = '';

  if (coverBlocks.length === 0) {
    coverFatalIssues.push('Halaman Sampul tidak ditemukan di awal naskah');
  } else {
    const coverBlock = coverBlocks[0];
    const coverParas = getParagraphsInBlock(ctx, coverBlock);

    // Collect BOTH regular paragraph text AND DrawingML textbox text (official IPB .dotx uses textboxes on cover!)
    const coverAllLines: { text: string; paragraphIndex: number; inTable: boolean }[] = [];
    for (const p of coverParas) {
      if (p.trimmed) {
        coverAllLines.push({ text: p.trimmed, paragraphIndex: p.index, inTable: p.inTable });
      }
      if (p.textboxText) {
        for (const line of p.textboxText.split('\n')) {
          const t = line.trim();
          if (t) coverAllLines.push({ text: t, paragraphIndex: p.index, inTable: p.inTable });
        }
      }
    }
    const coverJoined = coverAllLines.map((l) => l.text).join('\n');

    // 1a. Detect embedded IPB logo image inside Cover block
    const coverImages = coverParas.flatMap((p) => p.images);
    if (coverImages.length === 0) {
      coverFatalIssues.push(
        'Logo IPB belum ada di halaman Sampul (wajib berdiameter 2,5 × 2,5 cm)',
      );
      coverFindings.push({
        checkId: 'cover-logo-and-layout',
        paragraphIndex: coverBlock.startParagraphIdx,
        sectionIndex: coverBlock.sectionIndex,
        label: 'Sisipkan logo resmi IPB berukuran 2,5 × 2,5 cm di Sampul',
        textSnippet: coverAllLines[0]?.text.slice(0, 90) || '',
      });
    } else {
      hasCoverLogo = true;
      const logo = coverImages[0];
      const logoPara = ctx.paragraphs[logo.paragraphIndex];

      if (logo.widthCm !== null && logo.heightCm !== null) {
        coverLogoSummary = `Logo IPB ${logo.widthCm} × ${logo.heightCm} cm`;
        const ratio = logo.widthCm / Math.max(0.01, logo.heightCm);
        const sizeOk =
          logo.widthCm >= 2.1 &&
          logo.widthCm <= 2.9 &&
          logo.heightCm >= 2.1 &&
          logo.heightCm <= 2.9;
        const squareOk = ratio >= 0.85 && ratio <= 1.15;

        if (!squareOk) {
          coverFatalIssues.push(
            `Logo IPB tampak gepeng/tertarik (${logo.widthCm} × ${logo.heightCm} cm); wajib proporsional 2,5 × 2,5 cm`,
          );
          coverFindings.push({
            checkId: 'cover-logo-and-layout',
            paragraphIndex: logo.paragraphIndex,
            label: `Atur ulang ukuran Logo IPB ke 2,5 × 2,5 cm (saat ini ${logo.widthCm} × ${logo.heightCm} cm)`,
            textSnippet: coverAllLines[0]?.text.slice(0, 80) || '',
          });
        } else if (!sizeOk) {
          const isExtreme =
            logo.widthCm < 1.6 || logo.widthCm > 3.6 || logo.heightCm < 1.6 || logo.heightCm > 3.6;
          const msg = `Ukuran Logo IPB ${logo.widthCm} × ${logo.heightCm} cm (standar PPTA: 2,5 × 2,5 cm)`;
          if (isExtreme) coverFatalIssues.push(msg);
          else coverIssues.push(msg);
          coverFindings.push({
            checkId: 'cover-logo-and-layout',
            paragraphIndex: logo.paragraphIndex,
            label: msg,
            textSnippet: coverAllLines[0]?.text.slice(0, 80) || '',
          });
        }
      } else {
        coverLogoSummary = 'Logo IPB terdeteksi';
      }

      // Only check paragraph center alignment for inline logos (anchored logos are positioned via floating coordinates)
      if (!logo.isAnchored && logoPara && !logoPara.inTable && logoPara.jc && logoPara.jc !== 'center') {
        coverIssues.push('Logo IPB di Sampul belum rata tengah');
      }
    }

    // 1b. Cover title detection & <= 15 content words limit
    for (const line of coverAllLines) {
      if (line.inTable) continue;
      const t = line.text;
      if (
        !/^(INSTITUT\s+PERTANIAN\s+BOGOR|IPB\s+UNIVERSITY|BOGOR|SKRIPSI|TESIS|DISERTASI|PROPOSAL(?:\s+PENELITIAN)?|PROTOTIPE|PROYEK|UNDERGRADUATE|MASTER|DISSERTATION|FAKULTAS|SEKOLAH|DEPARTEMEN|PROGRAM\s+STUDI|20\d\d|[A-Z]\d{8,})$/i.test(
          t,
        ) &&
        t.length > detectedCoverTitle.length &&
        t.length >= 20
      ) {
        detectedCoverTitle = t;
      }
    }

    if (detectedCoverTitle) {
      const contentWords = countContentWordsExcludingPrepositions(detectedCoverTitle);
      if (contentWords > PPTA_SPECS.limits2026.titleMaxContentWords) {
        coverIssues.push(
          `Judul sampul ${contentWords} kata inti (batas PPTA: maks. 15 kata di luar kata depan/sambung)`,
        );
        const titleLine = coverAllLines.find((l) => l.text === detectedCoverTitle);
        if (titleLine) {
          coverFindings.push({
            checkId: 'cover-logo-and-layout',
            paragraphIndex: titleLine.paragraphIndex,
            label: `Ringkas judul sampul menjadi maksimal 15 kata inti (saat ini ${contentWords} kata)`,
            textSnippet: detectedCoverTitle.slice(0, 90),
          });
        }
      }
    } else {
      coverIssues.push('Judul tugas akhir di halaman Sampul belum terbaca');
    }

    // 1c. Forbidden school acronym in parentheses (e.g. "(SSMI)")
    for (const line of coverAllLines) {
      const acm = line.text.match(SCHOOL_ACRONYM_PARENS_RE);
      if (acm) {
        coverIssues.push(
          `Hapus singkatan "(${acm[1]})" pada nama sekolah/fakultas di Sampul`,
        );
        coverFindings.push({
          checkId: 'cover-logo-and-layout',
          paragraphIndex: line.paragraphIndex,
          label: `Tulis nama sekolah/fakultas tanpa singkatan "(${acm[1]})"`,
          textSnippet: line.text.slice(0, 90),
          matchTerm: `(${acm[1]})`,
        });
      }
    }

    // 1d. Essential cover elements check
    if (!/\b(INSTITUT\s+PERTANIAN\s+BOGOR|IPB\s+UNIVERSITY|BOGOR)\b/i.test(coverJoined)) {
      coverIssues.push('Nama institusi ("INSTITUT PERTANIAN BOGOR" / "BOGOR") belum ada di Sampul');
    }
    if (!/\b20\d{2}\b/.test(coverJoined)) {
      coverIssues.push('Tahun terbit (mis. 2026) belum tercantum di Sampul');
    }
  }

  const allCoverMsgs = [...coverFatalIssues, ...coverIssues];
  checks.push({
    id: 'cover-logo-and-layout',
    category: 'Sampul & Bagian Awal',
    title: 'Sampul, Logo IPB & Panjang Judul',
    status:
      coverFatalIssues.length > 0
        ? 'fail'
        : coverIssues.length > 0
          ? 'warning'
          : 'pass',
    weight: 9,
    expected:
      'Judul maksimal 15 kata inti, Logo IPB proporsional 2,5 × 2,5 cm, nama sekolah tanpa singkatan kurung, IPB, Bogor, dan tahun.',
    actual:
      coverBlocks.length === 0
        ? 'Halaman Sampul tidak ditemukan'
        : `${coverLogoSummary}${detectedCoverTitle ? ` · Judul ${countContentWordsExcludingPrepositions(detectedCoverTitle)} kata inti` : ''}`,
    recommendation:
      allCoverMsgs[0] || 'Sampul, Logo IPB, dan panjang judul sudah sesuai.',
    autoFixable: false,
    samples: allCoverMsgs.length > 0 ? allCoverMsgs.slice(0, 5) : undefined,
    findings: coverFindings.length > 0 ? coverFindings : undefined,
  });

  // ==================== 2. AI DECLARATION & IPB COPYRIGHT (ONLY FOR FINAL TUGAS AKHIR, NOT PROPOSAL/SEMINAR) ====================
  const isProposalOrSeminar =
    ctx.options.templateId === 'kolokium_sempro' ||
    ctx.options.templateId === 'makalah_semhas';

  if (isProposalOrSeminar) {
    checks.push({
      id: 'ai-declaration-2026',
      category: 'Sampul & Bagian Awal',
      title: 'Deklarasi Penggunaan AI & Hak Cipta',
      status: 'pass',
      isOptionalNeutral: true,
      weight: 8,
      expected: 'Halaman Pernyataan & Pelimpahan Hak Cipta hanya diwajibkan pada naskah Tugas Akhir final.',
      actual: 'Tidak diwajibkan pada Proposal / Makalah Seminar',
      recommendation: 'Sertakan halaman Pernyataan saat menyusun naskah final Skripsi/Tesis/Disertasi.',
      autoFixable: false,
    });
  } else {
    const statementBlocks = getBlocksByKind(ctx, 'statement');
    const statementText =
      statementBlocks.length > 0
        ? getParagraphsInBlock(ctx, statementBlocks[0])
            .map((p) => p.trimmed)
            .join('\n')
        : fullJoinedText;

    const hasAiDeclaration =
      /kecerdasan\s+buatan|penggunaan\s+ai|artificial\s+intelligence|use\s+of\s+ai/i.test(
        statementText,
      ) ||
      /kecerdasan\s+buatan|penggunaan\s+ai|artificial\s+intelligence|use\s+of\s+ai/i.test(
        fullJoinedText,
      );
    const hasIpbCopyright =
      /hak\s+cipta\s+milik\s+ipb|copyright\s+by\s+ipb|melimpahkan\s+hak\s+cipta|transfer\s+the\s+copyright/i.test(
        statementText,
      ) ||
      /hak\s+cipta\s+milik\s+ipb|copyright\s+by\s+ipb|melimpahkan\s+hak\s+cipta|transfer\s+the\s+copyright/i.test(
        fullJoinedText,
      );

    checks.push({
      id: 'ai-declaration-2026',
      category: 'Sampul & Bagian Awal',
      title: 'Deklarasi Penggunaan AI & Hak Cipta IPB',
      status: hasAiDeclaration && hasIpbCopyright ? 'pass' : 'fail',
      weight: 8,
      expected:
        'Halaman Pernyataan memuat deklarasi penggunaan AI (menggunakan atau tidak) dan pelimpahan hak cipta ke IPB.',
      actual: `${hasAiDeclaration ? 'Deklarasi AI ada' : 'Deklarasi AI belum ada'} · ${hasIpbCopyright ? 'Hak Cipta IPB ada' : 'Hak Cipta belum ada'}`,
      recommendation:
        'Tambahkan kalimat deklarasi penggunaan AI dan pelimpahan hak cipta pada halaman Pernyataan.',
      autoFixable: false,
    });
  }

  // ==================== 3. APPROVAL SHEET & LIST (>1 ITEM) RULE ====================
  const approvalIssues: string[] = [];
  const approvalFindings: IssueLocation[] = [];

  const approvalBlocks = getBlocksByKind(ctx, 'approval');
  if (approvalBlocks.length > 0) {
    const apprText = getParagraphsInBlock(ctx, approvalBlocks[0])
      .map((p) => p.trimmed)
      .join('\n');
    if (!/disetujui\s+oleh|approved\s+by/i.test(apprText)) {
      approvalIssues.push('Baris "Disetujui oleh" / "Approved by" belum ada di Lembar Pengesahan');
    }
    if (!/\bnip\b/i.test(apprText)) {
      approvalIssues.push('NIP pembimbing atau ketua program studi belum dicantumkan di Pengesahan');
    }
    if (!/tanggal\s+(?:lulus|kolokium|ujian|pengesahan)|date\s+of\s+graduation/i.test(apprText)) {
      approvalIssues.push('Baris tanggal lulus/kolokium belum ada di Lembar Pengesahan');
    }
  }

  // Count main-body data tables (excluding appendices questionnaires & borderless layout tables)
  const mainDataTables = ctx.tables.filter((t) => {
    if (t.isLayoutTable) return false;
    const blk = ctx.paragraphBlockMap.get(t.startParagraphIdx);
    return blk?.kind !== 'appendices';
  });
  const contentImages = ctx.images.filter((img) => {
    const blk = ctx.paragraphBlockMap.get(img.paragraphIndex);
    if (blk?.kind === 'cover' || blk?.kind === 'graphical_abstract' || blk?.kind === 'approval' || blk?.kind === 'biography') {
      return false;
    }
    return true;
  });

  const listTablesBlocks = getBlocksByKind(ctx, 'list_tables');
  if (listTablesBlocks.length > 0 && mainDataTables.length <= 1) {
    approvalIssues.push(
      `Daftar Tabel dibuat padahal baru ada ${mainDataTables.length} tabel isi (daftar hanya dibuat jika lebih dari 1)`,
    );
    approvalFindings.push({
      checkId: 'approval-and-lists',
      paragraphIndex: listTablesBlocks[0].startParagraphIdx,
      label: `Hapus Daftar Tabel jika jumlah tabel isi ≤ 1`,
      textSnippet: listTablesBlocks[0].headingText.slice(0, 80),
    });
  }

  const listFiguresBlocks = getBlocksByKind(ctx, 'list_figures');
  if (listFiguresBlocks.length > 0) {
    const figCaptionCount = ctx.paragraphs.filter((p) => {
      if (p.inTable) return false;
      const blk = ctx.paragraphBlockMap.get(p.index);
      if (blk?.kind === 'toc' || blk?.kind === 'list_figures') return false;
      return /^(?:Gambar|Figure)\s+\d+/i.test(p.trimmed);
    }).length;
    if (Math.max(contentImages.length, figCaptionCount) <= 1) {
      approvalIssues.push(
        `Daftar Gambar dibuat padahal jumlah gambar isi ≤ 1 (daftar hanya dibuat jika lebih dari 1)`,
      );
      approvalFindings.push({
        checkId: 'approval-and-lists',
        paragraphIndex: listFiguresBlocks[0].startParagraphIdx,
        label: 'Hapus Daftar Gambar jika jumlah gambar isi ≤ 1',
        textSnippet: listFiguresBlocks[0].headingText.slice(0, 80),
      });
    }
  }

  checks.push({
    id: 'approval-and-lists',
    category: 'Sampul & Bagian Awal',
    title: 'Lembar Pengesahan & Daftar Pelengkap',
    status: approvalIssues.length === 0 ? 'pass' : 'warning',
    weight: 4,
    expected:
      'Pengesahan memuat persetujuan, NIP, dan tanggal; Daftar Tabel/Gambar hanya dibuat jika jumlahnya lebih dari satu.',
    actual:
      approvalIssues.length === 0
        ? `${approvalBlocks.length > 0 ? 'Pengesahan lengkap' : 'Daftar pelengkap sesuai'}`
        : `${approvalIssues.length} hal perlu diperiksa`,
    recommendation:
      approvalIssues[0] || 'Lembar Pengesahan dan daftar pelengkap sudah sesuai.',
    autoFixable: false,
    samples: approvalIssues.length > 0 ? approvalIssues : undefined,
    findings: approvalFindings.length > 0 ? approvalFindings : undefined,
  });

  return { checks, hasCoverLogo };
}
