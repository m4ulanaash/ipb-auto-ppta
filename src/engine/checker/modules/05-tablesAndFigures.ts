import type { CheckItem, IssueLocation, ParsedDocxContext } from '../types';

const ALLOWED_TABLE_FONT_RE = /(times\s+new\s+roman|courier\s+new|cambria\s+math)/i;

export function runTablesAndFiguresChecks(ctx: ParsedDocxContext): CheckItem[] {
  const checks: CheckItem[] = [];

  // ==================== 1. MAIN-BODY DATA TABLES (OPEN 3-LINE TABLE, SUPLEMEN 5) ====================
  // Exclude borderless layout/signature tables AND Lampiran questionnaires/FGD/Gantt charts
  const dataTables = ctx.tables.filter((t) => {
    if (t.isLayoutTable) return false;
    const blk = ctx.paragraphBlockMap.get(t.startParagraphIdx);
    return blk?.kind !== 'appendices';
  });

  // Track paragraph indices that are captions directly ABOVE a subsequent table (prevents "(lanjutan)" false positives!)
  const captionAboveAnotherTable = new Set<number>();
  for (const t of ctx.tables) {
    if (t.prevOutsideParagraphIdx !== null) {
      const prev = ctx.paragraphs[t.prevOutsideParagraphIdx];
      if (prev && /^(?:Tabel|Table)\s+\d+/i.test(prev.trimmed)) {
        captionAboveAnotherTable.add(prev.index);
      }
    }
  }

  if (dataTables.length === 0) {
    checks.push({
      id: 'tables-format-suplemen5',
      category: 'Tabel & Ilustrasi',
      title: 'Format Tabel Terbuka',
      status: 'pass',
      isOptionalNeutral: true,
      weight: 6,
      expected: 'Tabel terbuka 3 garis horizontal (tanpa garis vertikal), judul di atas tabel, font Times New Roman 11 pt.',
      actual: 'Tidak ada tabel data di bab isi',
      recommendation: 'Gunakan format tabel terbuka 3 garis horizontal jika menambahkan tabel data.',
      autoFixable: false,
    });
  } else {
    const tableFatal: string[] = [];
    const tableWarnings: string[] = [];
    const tableFindings: IssueLocation[] = [];
    let verticalBorderTableCount = 0;
    let innerGridTableCount = 0;

    for (let i = 0; i < dataTables.length; i++) {
      const tbl = dataTables[i];
      const tblNum = i + 1;
      const prevPara =
        tbl.prevOutsideParagraphIdx !== null
          ? ctx.paragraphs[tbl.prevOutsideParagraphIdx]
          : null;
      const nextPara =
        tbl.nextOutsideParagraphIdx !== null
          ? ctx.paragraphs[tbl.nextOutsideParagraphIdx]
          : null;
      const labelSnippet =
        prevPara && /^(?:Tabel|Table)\s+\d+/i.test(prevPara.trimmed)
          ? prevPara.trimmed.slice(0, 70)
          : tbl.headerRowText.slice(0, 70) || `Tabel #${tblNum}`;

      // 1a. Forbidden vertical borders
      if (tbl.hasVisibleVerticalBorders) {
        verticalBorderTableCount++;
        tableFatal.push(
          `Tabel #${tblNum} ("${labelSnippet}") masih memiliki garis vertikal`,
        );
        tableFindings.push({
          checkId: 'tables-format-suplemen5',
          tableIndex: tbl.index,
          paragraphIndex: tbl.prevOutsideParagraphIdx ?? tbl.startParagraphIdx,
          label: `Hapus garis vertikal pada Tabel #${tblNum} (wajib tabel terbuka 3 garis horizontal)`,
          textSnippet: labelSnippet,
        });
      }

      // 1b. Inner horizontal gridlines between body rows
      if (tbl.hasVisibleInnerHorizontalGrid) {
        innerGridTableCount++;
        tableWarnings.push(
          `Tabel #${tblNum} ("${labelSnippet}") masih menampilkan garis horizontal antarbaris isi`,
        );
      }

      // 1c. Caption placed below table (only if nextPara is NOT the caption for the next table!)
      if (
        (!prevPara || !/^(?:Tabel|Table)\s+\d+/i.test(prevPara.trimmed)) &&
        nextPara &&
        /^(?:Tabel|Table)\s+\d+/i.test(nextPara.trimmed) &&
        !captionAboveAnotherTable.has(nextPara.index) &&
        !/\(lanjutan\)|\(continued\)/i.test(nextPara.trimmed)
      ) {
        tableFatal.push(
          `Judul "${nextPara.trimmed.slice(0, 55)}" berada di bawah tabel (wajib di atas tabel)`,
        );
        tableFindings.push({
          checkId: 'tables-format-suplemen5',
          paragraphIndex: nextPara.index,
          label: 'Pindahkan judul tabel ke bagian atas tabel',
          textSnippet: nextPara.trimmed.slice(0, 90),
        });
      }

      // 1c-2. Detect manually split continuation tables "(lanjutan)"
      if (
        prevPara &&
        /^(?:Tabel|Table)\s+\d+/i.test(prevPara.trimmed) &&
        /\((?:lanjutan|continued)\)/i.test(prevPara.trimmed)
      ) {
        tableWarnings.push(
          `Tabel #${tblNum} ("${prevPara.trimmed.slice(0, 55)}") dipecah manual dengan "(lanjutan)"; sebaiknya gabung jadi 1 tabel dengan Repeat Header Row`,
        );
        if (tableFindings.length < 20) {
          tableFindings.push({
            checkId: 'tables-format-suplemen5',
            paragraphIndex: prevPara.index,
            label: 'Gabungkan tabel terpecah manual (lanjutan) menjadi 1 tabel dengan Repeat Header Row',
            textSnippet: prevPara.trimmed.slice(0, 90),
          });
        }
      }

      // 1d. Table cell font & size
      const foreignCellFont = tbl.cellFonts.find((f) => !ALLOWED_TABLE_FONT_RE.test(f));
      if (foreignCellFont) {
        tableWarnings.push(`Tabel #${tblNum} memakai huruf ${foreignCellFont} (seharusnya Times New Roman)`);
      }
      if (tbl.cellSizesPt.length > 0) {
        const oversizedCells = tbl.cellSizesPt.filter((pt) => pt >= 12).length;
        if (oversizedCells / tbl.cellSizesPt.length > 0.5) {
          tableWarnings.push(
            `Isi Tabel #${tblNum} berukuran ≥12 pt (standar tabel 11 pt, atau 9–10 pt untuk tabel lebar)`,
          );
        }
      }
    }

    const allTblIssues = [...tableFatal, ...tableWarnings];
    checks.push({
      id: 'tables-format-suplemen5',
      category: 'Tabel & Ilustrasi',
      title: 'Format Tabel Terbuka (Suplemen 5)',
      status:
        tableFatal.length > 0
          ? 'fail'
          : tableWarnings.length > 0
            ? 'warning'
            : 'pass',
      weight: 7,
      expected:
        'Tabel bab isi memakai 3 garis horizontal tanpa garis vertikal, judul di atas tabel, dan huruf Times New Roman 11 pt.',
      actual:
        allTblIssues.length === 0
          ? `${dataTables.length} tabel isi sudah sesuai standar tabel terbuka`
          : `${dataTables.length} tabel diperiksa${verticalBorderTableCount > 0 ? ` · ${verticalBorderTableCount} bergaris vertikal` : ''}${innerGridTableCount > 0 ? ` · ${innerGridTableCount} bergaris dalam` : ''}`,
      recommendation:
        allTblIssues[0] || 'Seluruh tabel data sudah memakai format tabel terbuka 3 garis horizontal.',
      autoFixable: verticalBorderTableCount > 0 || innerGridTableCount > 0,
      samples: allTblIssues.slice(0, 5),
      findings: tableFindings.length > 0 ? tableFindings : undefined,
    });
  }

  // ==================== 2. CAPTIONS & ILLUSTRATION REFERENCES ====================
  const captionIssues: string[] = [];
  const captionFindings: IssueLocation[] = [];

  for (const p of ctx.paragraphs) {
    if (p.inTable || p.isEmpty) continue;
    const blk = ctx.paragraphBlockMap.get(p.index);
    if (
      blk &&
      (blk.kind === 'toc' ||
        blk.kind === 'list_tables' ||
        blk.kind === 'list_figures' ||
        blk.kind === 'list_appendices' ||
        blk.kind === 'bibliography' ||
        blk.kind === 'cover')
    ) {
      continue;
    }

    const t = p.trimmed;
    const isTableCaption = /^(?:Tabel|Table)\s+\d+/i.test(t) && t.length < 220;
    const isFigCaption = /^(?:Gambar|Figure)\s+\d+/i.test(t) && t.length < 220;

    if (isTableCaption || isFigCaption) {
      const punctAfterNum = t.match(/^(?:Tabel|Table|Gambar|Figure)\s+\d+(?:\.\d+)?([\.\:])/i);
      if (punctAfterNum) {
        captionIssues.push(
          `Hapus tanda "${punctAfterNum[1]}" setelah nomor pada "${t.slice(0, 55)}"`,
        );
        if (captionFindings.length < 20) {
          captionFindings.push({
            checkId: 'captions-format',
            paragraphIndex: p.index,
            label: 'Hapus titik atau titik dua setelah nomor Tabel/Gambar',
            textSnippet: t.slice(0, 90),
            matchTerm: punctAfterNum[0],
          });
        }
      }
      if (isTableCaption && /\.$/.test(t)) {
        captionIssues.push(
          `Hapus tanda titik di akhir judul tabel "${t.slice(0, 55)}"`,
        );
        if (captionFindings.length < 20) {
          captionFindings.push({
            checkId: 'captions-format',
            paragraphIndex: p.index,
            label: 'Judul tabel tidak diakhiri tanda titik',
            textSnippet: t.slice(0, 90),
          });
        }
      }
      continue;
    }

    if (blk?.kind === 'chapter' && t.length > 20) {
      const hollowRef = t.match(
        /\bhasil(?:nya)?\s+(?:dapat\s+dilihat|disajikan)\s+pada\s+(?:Tabel|Gambar)\s+\d+/i,
      );
      if (hollowRef) {
        captionIssues.push(
          `Sertakan isi temuan saat merujuk "${hollowRef[0]}" (hindari kalimat pengantar kosong)`,
        );
        if (captionFindings.length < 20) {
          captionFindings.push({
            checkId: 'captions-format',
            paragraphIndex: p.index,
            label: 'Sertakan ringkasan temuan saat merujuk Tabel/Gambar',
            textSnippet: t.slice(0, 90),
            matchTerm: hollowRef[0],
          });
        }
      }
      const lowerRef = t.match(/\b(?:tabel|gambar)\s+\d+\b/);
      if (lowerRef) {
        captionIssues.push(
          `Awali "${lowerRef[0]}" dengan huruf kapital karena diikuti nomor`,
        );
        if (captionFindings.length < 20) {
          captionFindings.push({
            checkId: 'captions-format',
            paragraphIndex: p.index,
            label: `Ubah "${lowerRef[0]}" menjadi huruf awal kapital`,
            textSnippet: t.slice(0, 90),
            matchTerm: lowerRef[0],
          });
        }
      }
    }
  }

  checks.push({
    id: 'captions-format',
    category: 'Tabel & Ilustrasi',
    title: 'Judul & Perujukan Tabel/Gambar',
    status: captionIssues.length === 0 ? 'pass' : 'warning',
    weight: 4,
    expected:
      'Format "Tabel 1  Judul tanpa titik akhir" atau "Gambar 1  Judul", tanpa titik setelah nomor, dan rujukan memakai huruf kapital.',
    actual:
      captionIssues.length === 0
        ? 'Judul dan perujukan tabel/gambar sudah sesuai'
        : `${captionIssues.length} temuan judul atau perujukan`,
    recommendation:
      'Hapus titik setelah nomor Tabel/Gambar, hapus titik akhir judul tabel, dan kapitalisasi rujukan Tabel/Gambar.',
    autoFixable: true,
    samples: captionIssues.slice(0, 5),
    findings: captionFindings.length > 0 ? captionFindings : undefined,
  });

  // ==================== 3. CONTENT IMAGE RESOLUTION (>=300 DPI) ====================
  const contentImages = ctx.images.filter((img) => {
    const blk = ctx.paragraphBlockMap.get(img.paragraphIndex);
    // Exclude Cover logo, Approval signatures, Biography profile photo, and small inline icons
    if (
      blk?.kind === 'cover' ||
      blk?.kind === 'approval' ||
      blk?.kind === 'biography'
    ) {
      return false;
    }
    if (
      img.widthCm !== null &&
      img.widthCm <= 3.5 &&
      img.heightCm !== null &&
      img.heightCm <= 3.5
    ) {
      return false;
    }
    return img.pixelWidth !== null && img.pixelHeight !== null;
  });

  const lowResIssues: string[] = [];
  const lowResFindings: IssueLocation[] = [];

  for (const img of contentImages) {
    const dpi = img.effectiveDpi ?? 0;
    if (dpi > 0 && dpi < 250) {
      const sizeStr =
        img.widthCm && img.heightCm ? `${img.widthCm} × ${img.heightCm} cm` : 'lebar cetak';
      const msg = `${img.fileName} (${img.pixelWidth}×${img.pixelHeight} px pada ${sizeStr}, sekitar ${dpi} DPI)`;
      lowResIssues.push(msg);
      lowResFindings.push({
        checkId: 'image-dpi-suplemen6',
        paragraphIndex: img.paragraphIndex,
        label: `Resolusi gambar sekitar ${dpi} DPI (disarankan minimal 300 DPI)`,
        textSnippet: ctx.paragraphs[img.paragraphIndex]?.trimmed.slice(0, 80) || img.fileName,
      });
    }
  }

  checks.push({
    id: 'image-dpi-suplemen6',
    category: 'Tabel & Ilustrasi',
    title: 'Ketajaman Gambar & Grafik (≥300 DPI)',
    status: lowResIssues.length === 0 ? 'pass' : 'warning',
    isOptionalNeutral: contentImages.length === 0,
    weight: 4,
    expected: 'Gambar, grafik, dan peta diekspor minimal 300 DPI agar tidak pecah saat dicetak.',
    actual:
      contentImages.length === 0
        ? 'Tidak ada gambar bitmap besar di bab isi'
        : `${contentImages.length - lowResIssues.length}/${contentImages.length} gambar cukup tajam`,
    recommendation:
      lowResIssues.length > 0
        ? 'Ekspor ulang gambar atau grafik dengan resolusi minimal 300 DPI (format PNG atau TIFF).'
        : 'Seluruh gambar memenuhi ketajaman cetak.',
    autoFixable: false,
    samples: lowResIssues.length > 0 ? lowResIssues.slice(0, 5) : undefined,
    findings: lowResFindings.length > 0 ? lowResFindings : undefined,
  });

  return checks;
}
