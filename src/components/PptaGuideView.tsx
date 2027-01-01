import type React from 'react';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Check,
  CheckCircle2,
  Copy,
  Download,
  ExternalLink,
  Loader2,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { searchReferencesByQuery } from '../engine/crossrefClient';
import {
  type KbbiDictionary,
  checkTextWithKbbi,
  loadKbbiDictionary,
  lookupWordInKbbi,
} from '../engine/kbbiSpellchecker';
import {
  EYD_REPLACEMENTS,
  detectEydAndAcademicStyleViolations,
  detectSupplement4Violations,
  inspectImagePixelSize,
} from '../engine/pptaChecker';
import { autoFixEydInText, autoFixSupplement4InText } from '../engine/pptaFormatter';
import {
  IPB_FACULTIES,
  type ReferenceType,
  SUPPLEMENT_3_TRL_DOMAINS,
  SUPPLEMENT_7_AUTHOR_RULES,
  SUPPLEMENT_9_PUBLISHERS,
  TRL_LEVELS_BY_DOMAIN,
  type TrlDomainId,
  abbreviatePublisherSupplement9,
  countContentWordsExcludingPrepositions,
  formatBibliographyCSE,
  formatInTextCitationCSE,
  getTrlTargetsForDomain,
} from '../engine/pptaRules';

export type GuideTopicId =
  | 'format'
  | 'covers'
  | 'numbers'
  | 'tables-citations'
  | 'tool-eyd'
  | 'tool-si'
  | 'tool-dpi'
  | 'tool-citation'
  | 'tool-trl';

interface PptaGuideViewProps {
  topic: GuideTopicId;
  onNavigateTopic: (topic: GuideTopicId) => void;
}

const FORMAT_SPEC_ROWS: { group: string; rule: string; detail: string }[] = [
  {
    group: 'Kertas & Margin',
    rule: 'Ukuran Kertas',
    detail: 'A4 (21,0 × 29,7 cm), HVS 80 gram untuk cetak fisik.',
  },
  {
    group: 'Kertas & Margin',
    rule: 'Pias Bolak-Balik (Mirror)',
    detail: 'Pias dalam 4 cm; pias luar, atas, dan bawah masing-masing 3 cm.',
  },
  {
    group: 'Kertas & Margin',
    rule: 'Nomor Halaman',
    detail: 'Pojok kanan atas (halaman ganjil) dan kiri atas (halaman genap), 2 cm dari tepi atas dan 3 cm dari samping.',
  },
  {
    group: 'Kertas & Margin',
    rule: 'Paritas Halaman Awal',
    detail: 'Tim Penguji diletakkan pada halaman genap (kiri) berhadapan dengan Lembar Pengesahan pada halaman ganjil (kanan), keduanya tanpa nomor halaman.',
  },
  {
    group: 'Tipografi & Bab',
    rule: 'Jenis & Ukuran Huruf',
    detail: 'Times New Roman 12 pt untuk badan teks. Khusus kode atau keluaran komputer diperbolehkan Courier New 11 pt.',
  },
  {
    group: 'Tipografi & Bab',
    rule: 'Spasi & Paragraf',
    detail: 'Spasi 1,0 (tunggal), rata kanan-kiri (justify), indentasi baris pertama 1 cm.',
  },
  {
    group: 'Tipografi & Bab',
    rule: 'Hierarki Judul Bab',
    detail: 'Maksimal 3 tingkat: Judul Bab 14 pt kapital tebal tanpa awalan "BAB", Subbab 12 pt tebal, Sub-subbab 12 pt tidak tebal. Setiap bab baru dimulai di halaman baru.',
  },
  {
    group: 'Ketentuan 2026',
    rule: 'Dasar Hukum & Masa Transisi',
    detail: 'Peraturan Rektor IPB No. 48 Tahun 2025 (15 Desember 2025) mencabut PPKI IV 2019 dan wajib berlaku paling lambat Semester Ganjil 2026/2027.',
  },
  {
    group: 'Ketentuan 2026',
    rule: 'Dokumen Digital & Penanda Hak Cipta',
    detail: 'Repositori digital menggunakan latar sampul putih dengan penanda hak cipta / watermark resmi IPB di sisi kiri halaman (sesuai Tabel 4 PPTA & templat resmi). Cetak fisik bersifat opsional.',
  },
  {
    group: 'Ketentuan 2026',
    rule: 'Deklarasi AI, Etika, & Hak Cipta',
    detail: 'Wajib menyertakan deklarasi penggunaan Generative AI dan pelimpahan hak cipta IPB. Riset manusia/hewan/sosial humaniora wajib klirens etik (KEPK, KEH, atau KEPSH di kep.ipb.ac.id).',
  },
  {
    group: 'Ketentuan 2026',
    rule: 'Tugas Akhir Berkelompok',
    detail: 'Khusus strata Sarjana & Sarjana Terapan (2-5 mahasiswa, pembimbing utama wajib dosen IPB). Tersedia 2 model: seminar/sidang individu atau seluruhnya berkelompok.',
  },
  {
    group: 'Ketentuan 2026',
    rule: 'Batas Panjang Naskah',
    detail: 'Judul maksimal 15 kata inti (maks. 3 baris segitiga terbalik), Abstrak maksimal 200 kata (bahasa asing dicetak miring), pustaka ≥80% dalam 10 tahun terakhir, Similarity Index maksimal 25%.',
  },
];

const NUMBER_COMPARISON_ROWS: [string, string][] = [
  ['tiga kg; 5 keranjang', '3 kg; lima keranjang'],
  ['Gaya 100N; 50Hz', 'Gaya 100 N; 50 Hz'],
  ['20oC; 20° C', '20 °C'],
  ['3.764 (di dalam teks)', '3764 (titik ribuan mulai 5 digit, mis. 37.412)'],
  ['3,4, 0,5, 4,5 m s⁻¹', '3,4; 0,5; 4,5 m s⁻¹ (pisahkan dengan titik koma)'],
  ['bab ke 4; tahun 2000an', 'bab ke-4; tahun 2000-an'],
  ['30 botol diisi air.', 'Sampel air diisikan ke 30 botol.'],
  ['tahun 1974-1978 (teks)', '1974 sampai 1978 (teks) atau 1974–1978 (tabel)'],
];

const SAMPLE_SI_TEXT =
  'Pada bab ke 4 penelitian tahun 2000an ini, sebanyak 3.764 sampel diuji pada suhu 20oC dengan gaya 100N dan frekuensi 50Hz serta kadar berturut-turut 3,4, 0,5, 4,5 mg.';

const SAMPLE_EYD_TEXT =
  'Peneltian ini terdiri dari analisa mikroba yang mempengaruhi budidaya didalam laboratorium, namun hasilnya sangat menarik. Tetapi metode ini disebabkan karena kurangnya standarisasi pada pukul 13:30.';

const EYD_DICTIONARY_ROWS = EYD_REPLACEMENTS.map(([_re, standard, msg]) => {
  const wrongMatch = msg.match(/"([^"]+)"/);
  const wrong = wrongMatch ? wrongMatch[1] : '-';
  const refMatch = msg.match(/\(([^)]+)\)\s*$/);
  const category = refMatch ? refMatch[1] : 'EYD V';
  return { wrong, standard, category };
});

export const PptaGuideView: React.FC<PptaGuideViewProps> = ({ topic, onNavigateTopic }) => {
  // Cover color quick search
  const [facultyQuery, setFacultyQuery] = useState('');

  // TKT Calculator state
  const [trlDomain, setTrlDomain] = useState<TrlDomainId>('software');
  const [completedLevels, setCompletedLevels] = useState<number[]>([]);
  const activeTrlLevels = TRL_LEVELS_BY_DOMAIN[trlDomain];
  const achievedTrl = completedLevels.length > 0 ? Math.max(...completedLevels) : 0;

  // Full Local KBBI VI (118,512 lemmas) + EYD V spelling checker state (starts clean)
  const [eydToolMode, setEydToolMode] = useState<'checker' | 'dictionary'>('checker');
  const [eydInput, setEydInput] = useState('');
  const [eydCheckTujuan, setEydCheckTujuan] = useState(false);
  const [eydDictSearch, setEydDictSearch] = useState('');
  const [kbbiDict, setKbbiDict] = useState<KbbiDictionary | null>(null);
  const [kbbiLoading, setKbbiLoading] = useState(false);
  const [kbbiError, setKbbiError] = useState<string | null>(null);

  useEffect(() => {
    if (topic !== 'tool-eyd' || kbbiDict) return;
    let cancelled = false;
    setKbbiLoading(true);
    setKbbiError(null);
    loadKbbiDictionary()
      .then((dict) => {
        if (!cancelled) setKbbiDict(dict);
      })
      .catch((err) => {
        if (!cancelled) {
          setKbbiError(err instanceof Error ? err.message : 'Gagal memuat kamus KBBI VI lokal.');
        }
      })
      .finally(() => {
        if (!cancelled) setKbbiLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [topic, kbbiDict]);

  const eydIssues = eydInput.trim()
    ? detectEydAndAcademicStyleViolations(eydInput, eydCheckTujuan)
    : [];
  const eydAutoFixed = autoFixEydInText(eydInput);
  const kbbiResult = useMemo(() => {
    if (!kbbiDict || !eydInput.trim()) return null;
    return checkTextWithKbbi(eydInput, kbbiDict);
  }, [kbbiDict, eydInput]);

  const kbbiLookup = useMemo(() => {
    if (!kbbiDict || !eydDictSearch.trim()) return null;
    return lookupWordInKbbi(eydDictSearch, kbbiDict);
  }, [kbbiDict, eydDictSearch]);

  const handleApplyKbbiSuggestion = (wrongWord: string, suggestion: string) => {
    const escaped = wrongWord.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`\\b${escaped}\\b`, 'gi');
    setEydInput((prev) =>
      prev.replace(re, (match) =>
        match[0] === match[0].toUpperCase()
          ? suggestion[0].toUpperCase() + suggestion.slice(1)
          : suggestion,
      ),
    );
  };

  const filteredEydDict = EYD_DICTIONARY_ROWS.filter(
    (row) =>
      row.wrong.toLowerCase().includes(eydDictSearch.toLowerCase()) ||
      row.standard.toLowerCase().includes(eydDictSearch.toLowerCase()) ||
      row.category.toLowerCase().includes(eydDictSearch.toLowerCase()),
  );

  // SI & Number tester state (starts clean)
  const [sup4Input, setSup4Input] = useState('');
  const sup4Issues = detectSupplement4Violations(sup4Input);
  const sup4AutoFixed = autoFixSupplement4InText(sup4Input);

  // DPI & Visual title checker state
  const [gaTitleInput, setGaTitleInput] = useState('');
  const gaContentWords = countContentWordsExcludingPrepositions(gaTitleInput);
  const imgInputRef = useRef<HTMLInputElement>(null);
  const lastImgUrlRef = useRef<string | null>(null);
  const [imgError, setImgError] = useState<string | null>(null);
  const [checkedImg, setCheckedImg] = useState<{
    name: string;
    url: string;
    width: number;
    height: number;
    sizeKb: number;
    dpiAt14cm: number;
    dpiAt10cm: number;
  } | null>(null);

  useEffect(() => {
    return () => {
      if (lastImgUrlRef.current) {
        URL.revokeObjectURL(lastImgUrlRef.current);
        lastImgUrlRef.current = null;
      }
    };
  }, []);

  // Citation & Publisher tool state
  const [citationToolMode, setCitationToolMode] = useState<'builder' | 'publishers'>('builder');
  const [citeType, setCiteType] = useState<ReferenceType>('book');
  const [authors, setAuthors] = useState('');
  const [year, setYear] = useState('');
  const [title, setTitle] = useState('');
  const [source, setSource] = useState('');
  const [city, setCity] = useState('');
  const [volume, setVolume] = useState('');
  const [issue, setIssue] = useState('');
  const [pages, setPages] = useState('');
  const [doiOrUrl, setDoiOrUrl] = useState('');
  const [crQuery, setCrQuery] = useState('');
  const [crLoading, setCrLoading] = useState(false);
  const [crError, setCrError] = useState<string | null>(null);
  const [pubSearch, setPubSearch] = useState('');
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const inTextId = formatInTextCitationCSE(authors, year, 'id', title);
  const bib = formatBibliographyCSE(
    {
      id: 'preview',
      type: citeType,
      authors,
      year,
      title,
      source,
      city,
      volume,
      issue,
      pages,
      doiOrUrl: doiOrUrl || undefined,
    },
    'id',
    true,
  );
  const trlTargets = getTrlTargetsForDomain(trlDomain);

  const filteredFaculties = IPB_FACULTIES.filter(
    (f) =>
      f.name.toLowerCase().includes(facultyQuery.toLowerCase()) ||
      f.code.toLowerCase().includes(facultyQuery.toLowerCase()) ||
      f.coverColorName.toLowerCase().includes(facultyQuery.toLowerCase()),
  );

  const filteredPublishers = SUPPLEMENT_9_PUBLISHERS.filter(
    (p) =>
      p.full.toLowerCase().includes(pubSearch.toLowerCase()) ||
      p.abbr.toLowerCase().includes(pubSearch.toLowerCase()),
  );

  const handleImageDpiCheck = async (file: File | undefined) => {
    if (!file) return;
    setImgError(null);
    if (file.size > 20 * 1024 * 1024) {
      setImgError('Ukuran berkas gambar melebihi batas aman 20 MB.');
      return;
    }
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    const url = URL.createObjectURL(file);
    let dim: { width: number; height: number } | null = inspectImagePixelSize(bytes);
    if (!dim) {
      dim = await new Promise<{ width: number; height: number } | null>((resolve) => {
        const el = new window.Image();
        el.onload = () => resolve({ width: el.naturalWidth, height: el.naturalHeight });
        el.onerror = () => resolve(null);
        el.src = url;
      });
    }
    if (!dim) {
      URL.revokeObjectURL(url);
      setImgError('Dimensi gambar tidak dapat dibaca. Gunakan berkas PNG, JPG, atau WebP yang valid.');
      return;
    }
    if (lastImgUrlRef.current) {
      URL.revokeObjectURL(lastImgUrlRef.current);
    }
    lastImgUrlRef.current = url;
    setCheckedImg({
      name: file.name,
      url,
      width: dim.width,
      height: dim.height,
      sizeKb: Math.round(file.size / 1024),
      dpiAt14cm: Math.round(dim.width / (14 / 2.54)),
      dpiAt10cm: Math.round(dim.width / (10 / 2.54)),
    });
  };

  const handleQuickCitationLookup = async () => {
    if (!crQuery.trim()) return;
    setCrLoading(true);
    setCrError(null);
    try {
      const results = await searchReferencesByQuery(crQuery);
      if (results.length === 0) {
        setCrError('Artikel atau DOI tidak ditemukan.');
        return;
      }
      const top = results[0];
      setCiteType(top.type);
      setAuthors(top.authors);
      setYear(top.year);
      setTitle(top.title);
      setSource(top.source);
      setCity(top.city || '');
      setVolume(top.volume || '');
      setIssue(top.issue || '');
      setPages(top.pages || '');
      setDoiOrUrl(top.doiOrUrl || '');
    } catch (e) {
      setCrError(e instanceof Error ? e.message : 'Gagal mengambil data pustaka.');
    } finally {
      setCrLoading(false);
    }
  };

  const copyText = async (key: string, val: string) => {
    if (!navigator.clipboard?.writeText) return;
    try {
      await navigator.clipboard.writeText(val);
      setCopiedKey(key);
      setTimeout(() => setCopiedKey(null), 1500);
    } catch {
      // Clipboard access blocked or unavailable; keep button state unchanged
    }
  };

  const inputCls =
    'w-full rounded-xl border border-[#1b1e23]/15 bg-[#f7faff]/60 px-3.5 py-2 text-[13px] text-[#1b1e23] transition focus:border-[#0b2545] focus:bg-white focus:outline-none';

  const cardCls =
    'rounded-2xl border border-[#1b1e23]/10 bg-white p-6';

  // ==================== 1. TATA LETAK & TIPOGRAFI ====================
  if (topic === 'format') {
    const groups = Array.from(new Set(FORMAT_SPEC_ROWS.map((r) => r.group)));
    return (
      <div className={cardCls}>
        <div className="border-b border-slate-100 pb-4">
          <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
            Tata Letak &amp; Tipografi PPTA 2026
          </h2>
          <p className="mt-1 text-[13px] text-slate-500">
            Ringkasan standar kertas, margin, penomoran halaman, dan ketentuan penulisan tugas akhir IPB University.
          </p>
        </div>

        <div className="mt-5 space-y-6">
          {groups.map((group) => (
            <section key={group}>
              <h3 className="mb-2.5 text-[12px] font-bold uppercase tracking-wider text-[#0B2545]">
                {group}
              </h3>
              <div className="overflow-hidden rounded-xl border border-slate-200/80">
                <table className="w-full text-left text-[13px]">
                  <tbody className="divide-y divide-slate-100">
                    {FORMAT_SPEC_ROWS.filter((r) => r.group === group).map((row) => (
                      <tr key={row.rule}>
                        <td className="w-48 bg-slate-50/70 px-4 py-3 font-semibold text-slate-800 align-top">
                          {row.rule}
                        </td>
                        <td className="px-4 py-3 leading-relaxed text-slate-600">{row.detail}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          ))}
        </div>
      </div>
    );
  }

  // ==================== 2. WARNA SAMPUL FAKULTAS ====================
  if (topic === 'covers') {
    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
              Warna Sampul Fakultas &amp; Sekolah
            </h2>
            <p className="mt-1 text-[13px] text-slate-500">
              Berlaku khusus jika naskah dicetak fisik. Dokumen repositori digital tetap berlatar putih.
            </p>
          </div>
          <div className="relative w-full sm:w-64">
            <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
            <input
              type="text"
              value={facultyQuery}
              onChange={(e) => setFacultyQuery(e.target.value)}
              placeholder="Cari fakultas atau warna..."
              className="w-full rounded-xl border border-slate-200 bg-slate-50/70 py-2 pl-9 pr-3 text-[13px] focus:border-[#0B2545] focus:bg-white focus:outline-none"
            />
          </div>
        </div>

        <div className="mt-5 grid grid-cols-1 gap-3 sm:grid-cols-2">
          {filteredFaculties.length === 0 ? (
            <div className="col-span-full rounded-xl border border-dashed border-slate-200 bg-slate-50/60 px-4 py-8 text-center text-[13px] text-slate-500">
              Tidak ada fakultas atau warna sampul yang cocok dengan &ldquo;{facultyQuery.trim()}&rdquo;.
            </div>
          ) : (
            filteredFaculties.map((f) => (
              <div
                key={f.code}
                className="flex items-center gap-3.5 rounded-xl border border-slate-200/80 bg-white p-3.5 transition hover:border-slate-300"
              >
                <div
                  className="flex h-11 min-w-[68px] shrink-0 items-center justify-center rounded-lg border border-black/10 px-2 text-[10px] font-extrabold tracking-tight"
                  style={{ backgroundColor: f.coverHex, color: f.inkHex }}
                >
                  {f.code.replace('_', ' ')}
                </div>
                <div className="min-w-0">
                  <div className="text-[13px] font-semibold text-slate-900">{f.name}</div>
                  <div className="mt-0.5 text-[12px] text-slate-500">
                    {f.coverColorName} · {f.bindingType}
                  </div>
                </div>
              </div>
            ))
          )}
        </div>
      </div>
    );
  }

  // ==================== 3. KAIDAH ANGKA & SATUAN ====================
  if (topic === 'numbers') {
    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
              Kaidah Penulisan Angka &amp; Satuan SI
            </h2>
            <p className="mt-1 text-[13px] text-slate-500">
              Perbandingan contoh penulisan yang keliru dan penulisan yang benar sesuai pedoman IPB.
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigateTopic('tool-si')}
            className="inline-flex shrink-0 items-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white transition hover:bg-[#133866]"
          >
            Uji Paragraf Langsung
            <ArrowRight className="h-3.5 w-3.5" />
          </button>
        </div>

        <div className="mt-5 overflow-hidden rounded-xl border border-slate-200/80 text-[13px]">
          <table className="w-full text-left">
            <thead className="bg-slate-50 text-[11.5px] font-bold uppercase tracking-wider text-slate-500">
              <tr>
                <th className="px-4 py-3">Penulisan Keliru</th>
                <th className="px-4 py-3">Penulisan Benar</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {NUMBER_COMPARISON_ROWS.map(([wrong, right], i) => (
                <tr key={i}>
                  <td className="px-4 py-3 font-mono text-[12px] text-rose-700 line-through">
                    {wrong}
                  </td>
                  <td className="px-4 py-3 font-mono text-[12px] font-semibold text-teal-800">
                    {right}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  // ==================== 4. ATURAN TABEL, GAMBAR, & SITASI ====================
  if (topic === 'tables-citations') {
    return (
      <div className="space-y-5">
        <div className={cardCls}>
          <div className="border-b border-slate-100 pb-4">
            <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
              Aturan Tabel, Gambar, &amp; Sitasi
            </h2>
            <p className="mt-1 text-[13px] text-slate-500">
              Panduan penyajian ilustrasi ilmiah serta pengacuan nama pengarang gaya CSE edisi ke-9.
            </p>
          </div>

          <div className="mt-5 grid grid-cols-1 gap-6 md:grid-cols-2">
            <section>
              <h3 className="text-[13px] font-bold uppercase tracking-wider text-[#0B2545]">
                Standar Tabel Terbuka
              </h3>
              <ul className="mt-3 space-y-2 text-[13px] leading-relaxed text-slate-600">
                <li>
                  <strong className="text-slate-900">Judul tabel:</strong> diletakkan di atas tabel,
                  rata tengah, angka Arab tanpa titik (mis. <code>Tabel 1</code>), tanpa tanda titik di akhir kalimat.
                </li>
                <li>
                  <strong className="text-slate-900">Garis pembatas:</strong> hanya 3 garis
                  horizontal (atas 1 pt, bawah judul kolom 0,5 pt, dasar 1 pt) tanpa garis vertikal.
                </li>
                <li>
                  <strong className="text-slate-900">Catatan kaki:</strong> menggunakan huruf kecil
                  superskrip (<code>a, b, c</code>) berukuran 10 pt, dengan sumber di baris pertama.
                </li>
                <li>
                  <strong className="text-slate-900">Daftar Tabel:</strong> tidak perlu dibuat jika
                  hanya terdapat satu tabel dalam naskah.
                </li>
              </ul>
            </section>

            <section>
              <h3 className="text-[13px] font-bold uppercase tracking-wider text-[#0B2545]">
                Standar Gambar &amp; Visual
              </h3>
              <ul className="mt-3 space-y-2 text-[13px] leading-relaxed text-slate-600">
                <li>
                  <strong className="text-slate-900">Resolusi minimum:</strong> 300 DPI agar tidak
                  pecah saat dicetak (lebar 14 cm memerlukan minimal 1654 piksel).
                </li>
                <li>
                  <strong className="text-slate-900">Judul gambar:</strong> diletakkan di bawah
                  gambar, rata tengah, angka Arab tanpa titik (mis. <code>Gambar 1</code>).
                </li>
                <li>
                  <strong className="text-slate-900">Abstrak Grafis (opsional):</strong> 1 halaman
                  penuh, judul diletakkan di bawah gambar maksimal 6 kata inti.
                </li>
                <li>
                  <strong className="text-slate-900">Penggunaan AI:</strong> wajib dicantumkan di
                  halaman pernyataan apabila gambar dibuat dengan bantuan AI.
                </li>
              </ul>
            </section>
          </div>

          {/* CSL Download Bar */}
          <div className="mt-6 flex flex-col gap-3 rounded-xl border border-slate-200/80 bg-slate-50/70 px-4 py-3.5 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <div className="text-[13px] font-bold text-slate-900">
                File Gaya Sitasi Resmi IPB (.csl)
              </div>
              <p className="text-[12px] text-slate-500">
                Pasang di Zotero atau Mendeley untuk memformat sitasi CSE otomatis.
              </p>
            </div>
            <div className="flex flex-wrap gap-2">
              <a
                href="/csl/ipb.csl"
                download="ipb.csl"
                className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-3.5 py-2 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
              >
                <Download className="h-3.5 w-3.5" /> Bahasa Indonesia
              </a>
              <a
                href="/csl/ipb-en.csl"
                download="ipb-en.csl"
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
              >
                <Download className="h-3.5 w-3.5" /> Bahasa Inggris
              </a>
            </div>
          </div>
        </div>

        {/* Author Name Rules Table */}
        <div className={cardCls}>
          <h3 className="text-[15px] font-bold text-slate-900">
            Penulisan Nama Pengarang dari Berbagai Negara
          </h3>
          <div className="mt-4 overflow-x-auto rounded-xl border border-slate-200/80 text-[12.5px]">
            <table className="w-full text-left">
              <thead className="bg-slate-50 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                <tr>
                  <th className="px-4 py-2.5">Asal &amp; Kaidah</th>
                  <th className="px-4 py-2.5">Daftar Pustaka</th>
                  <th className="px-4 py-2.5">Sitasi Teks</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {SUPPLEMENT_7_AUTHOR_RULES.map((r, i) => (
                  <tr key={i}>
                    <td className="px-4 py-3">
                      <div className="font-semibold text-slate-900">{r.origin}</div>
                      <div className="mt-0.5 text-[11.5px] text-slate-500">{r.rule}</div>
                    </td>
                    <td className="px-4 py-3 font-mono text-[12px]">
                      <div className="text-slate-400">{r.original}</div>
                      <div className="font-semibold text-[#0B2545]">{r.bibliography}</div>
                    </td>
                    <td className="px-4 py-3 font-mono text-[12px] font-semibold text-teal-800">
                      {r.inText}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  }

  // ==================== 5A. ALAT: CEK EJAAN & KBBI VI (EYD V) ====================
  if (topic === 'tool-eyd') {
    const unknownOnlyFindings = kbbiResult
      ? kbbiResult.findings.filter((f) => f.kind === 'unknown')
      : [];

    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-[#1b1e23]/[0.08] pb-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-[18px] font-semibold tracking-[-0.015em] text-[#1b1e23]">
                Cek Ejaan &amp; KBBI VI (EYD V)
              </h2>
              {kbbiDict ? (
                <span className="rounded-md bg-teal-50 px-2 py-0.5 text-[11px] font-semibold text-[#0f766e]">
                  {kbbiDict.version} · {kbbiDict.count.toLocaleString('id-ID')} lema lokal
                </span>
              ) : kbbiLoading ? (
                <span className="inline-flex items-center gap-1 rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-500">
                  <Loader2 className="h-3 w-3 animate-spin" /> Memuat KBBI VI...
                </span>
              ) : null}
            </div>
            <p className="mt-1 text-[13px] text-[#4c5056]">
              Pemeriksa typo lokal penuh berbasis KBBI Edisi VI + kaidah EYD V dan gaya ilmiah Bab IV PPTA 2026.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-xl bg-slate-100 p-1 text-[12px] font-semibold">
              <button
                type="button"
                onClick={() => setEydToolMode('checker')}
                className={`rounded-lg px-3 py-1.5 transition ${
                  eydToolMode === 'checker'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                Pemeriksa Teks
              </button>
              <button
                type="button"
                onClick={() => setEydToolMode('dictionary')}
                className={`rounded-lg px-3 py-1.5 transition ${
                  eydToolMode === 'dictionary'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                Cek Kata KBBI VI
              </button>
            </div>
            {eydToolMode === 'checker' && (
              <>
                <button
                  type="button"
                  onClick={() => setEydInput(SAMPLE_EYD_TEXT)}
                  className="rounded-xl border border-[#1b1e23]/12 bg-white px-3 py-1.5 text-[12px] font-medium text-[#1b1e23] transition hover:bg-[#f7faff]"
                >
                  Isi Contoh
                </button>
                <button
                  type="button"
                  onClick={() => setEydInput('')}
                  className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-2 text-rose-700 transition hover:bg-rose-50"
                  title="Kosongkan semua"
                  aria-label="Kosongkan semua"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </>
            )}
          </div>
        </div>

        {kbbiError && (
          <div className="mt-4 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-[12.5px] font-medium text-rose-800">
            {kbbiError}
          </div>
        )}

        {eydToolMode === 'checker' ? (
          <div className="mt-5 space-y-4">
            <div>
              <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                <label htmlFor="pg-eyd-input" className="text-[12.5px] font-semibold text-[#1b1e23]">
                  Paragraf Uji
                </label>
                <label className="inline-flex cursor-pointer items-center gap-2 text-[12px] font-medium text-[#4c5056]">
                  <input
                    type="checkbox"
                    checked={eydCheckTujuan}
                    onChange={(e) => setEydCheckTujuan(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-[#0f766e]"
                  />
                  Periksa sebagai bagian Tujuan (larangan "mengetahui/memahami")
                </label>
              </div>
              <textarea
                id="pg-eyd-input"
                rows={5}
                value={eydInput}
                onChange={(e) => setEydInput(e.target.value)}
                placeholder="Tempel teks paragraf di sini atau klik Isi Contoh di kanan atas..."
                className={inputCls}
              />
            </div>

            {eydInput.trim() ? (
              <div className="space-y-4">
                {/* 1. Full KBBI VI Unknown / Typo Words with Clickable Suggestions */}
                {kbbiResult && (
                  <div>
                    <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                      <span className="text-[12.5px] font-semibold text-[#1b1e23]">
                        Pemeriksaan Kamus KBBI VI ({kbbiResult.totalWordsChecked} kata diperiksa)
                      </span>
                      <span className="text-[11.5px] font-medium text-[#4c5056]">
                        {kbbiResult.validWordsCount} valid KBBI · {unknownOnlyFindings.length} tidak terdaftar
                      </span>
                    </div>

                    {unknownOnlyFindings.length === 0 ? (
                      <div className="flex items-center gap-2 rounded-xl border border-teal-200 bg-teal-50/50 p-3 text-[12.5px] font-medium text-teal-900">
                        <CheckCircle2 className="h-4 w-4 shrink-0 text-[#0f766e]" />
                        Seluruh kata pada paragraf terdaftar di KBBI VI (atau bentuk imbuhan bakunya).
                      </div>
                    ) : (
                      <div className="space-y-2">
                        {unknownOnlyFindings.map((item) => (
                          <div
                            key={item.normalized}
                            className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-3.5"
                          >
                            <div className="flex flex-wrap items-center justify-between gap-2">
                              <div className="flex items-center gap-2">
                                <span className="rounded-md bg-rose-100 px-2 py-0.5 font-mono text-[12.5px] font-bold text-rose-900">
                                  {item.word}
                                </span>
                                {item.occurrences > 1 && (
                                  <span className="text-[11px] font-semibold text-rose-700">
                                    ({item.occurrences}×)
                                  </span>
                                )}
                                <span className="text-[12px] text-slate-600">{item.note}</span>
                              </div>
                              <div className="flex items-center gap-2 text-[11.5px] font-medium">
                                <a
                                  href={item.kbbiKemdikbudUrl}
                                  target="_blank"
                                  rel="noreferrer"
                                  className="inline-flex items-center gap-1 text-[#0b2545] hover:underline"
                                >
                                  KBBI VI <ExternalLink className="h-3 w-3" />
                                </a>
                                <span className="text-slate-300">·</span>
                                <a
                                  href={item.kbbiWebUrl}
                                  target="_blank"
                                  rel="noreferrer"
                                  className="inline-flex items-center gap-1 text-slate-500 hover:text-slate-800 hover:underline"
                                >
                                  kbbi.web.id <ExternalLink className="h-3 w-3" />
                                </a>
                              </div>
                            </div>

                            {item.suggestions.length > 0 && (
                              <div className="mt-2 flex flex-wrap items-center gap-1.5">
                                <span className="text-[11.5px] font-medium text-slate-500">
                                  Saran (klik untuk ganti):
                                </span>
                                {item.suggestions.map((sug) => (
                                  <button
                                    key={sug}
                                    type="button"
                                    onClick={() => handleApplyKbbiSuggestion(item.word, sug)}
                                    className="rounded-lg border border-teal-200 bg-white px-2.5 py-0.5 text-[12px] font-semibold text-[#0f766e] transition hover:border-[#0f766e] hover:bg-teal-50"
                                  >
                                    {sug}
                                  </button>
                                ))}
                              </div>
                            )}
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                )}

                {/* 2. EYD V & Academic Style Checks (PPTA Bab IV) */}
                <div>
                  <div className="mb-2 text-[12.5px] font-semibold text-[#1b1e23]">
                    Kaidah EYD V &amp; Bahasa Ilmiah PPTA ({eydIssues.length} temuan)
                  </div>
                  {eydIssues.length === 0 ? (
                    <div className="flex items-center gap-2 rounded-xl border border-teal-200 bg-teal-50/50 p-3 text-[12.5px] font-medium text-teal-900">
                      <CheckCircle2 className="h-4 w-4 shrink-0 text-[#0f766e]" />
                      Tidak ditemukan pelanggaran kaidah EYD V atau gaya bahasa ilmiah PPTA 2026.
                    </div>
                  ) : (
                    <ul className="space-y-1.5 rounded-xl border border-amber-200/80 bg-amber-50/50 p-4 text-[12.5px] text-amber-950">
                      {eydIssues.map((iss, i) => (
                        <li key={i}>• {iss}</li>
                      ))}
                    </ul>
                  )}
                </div>

                {/* 3. Auto-fixed EYD Output */}
                {eydAutoFixed.count > 0 && (
                  <div className="rounded-xl border border-teal-200/80 bg-teal-50/40 p-4">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[12.5px] font-semibold text-teal-800">
                        Hasil Perbaikan Otomatis EYD V ({eydAutoFixed.count} koreksi)
                      </span>
                      <button
                        type="button"
                        onClick={() => copyText('eyd-fixed', eydAutoFixed.text)}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-[#0B2545] px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
                      >
                        {copiedKey === 'eyd-fixed' ? (
                          <Check className="h-3.5 w-3.5" />
                        ) : (
                          <Copy className="h-3.5 w-3.5" />
                        )}
                        {copiedKey === 'eyd-fixed' ? 'Tersalin' : 'Salin Hasil'}
                      </button>
                    </div>
                    <p className="mt-2.5 font-ppta text-[15px] leading-relaxed text-slate-900">
                      {eydAutoFixed.text}
                    </p>
                  </div>
                )}
              </div>
            ) : (
              <div className="rounded-xl border border-dashed border-[#1b1e23]/15 bg-[#f7faff] px-5 py-8 text-center text-[13px] text-[#4c5056]">
                Masukkan paragraf di atas untuk memeriksa ejaan dengan kamus KBBI VI penuh (118.512 lema) beserta kaidah EYD V PPTA 2026.
              </div>
            )}
          </div>
        ) : (
          <div className="mt-5 space-y-4">
            <div className="relative">
              <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="text"
                value={eydDictSearch}
                onChange={(e) => setEydDictSearch(e.target.value)}
                placeholder="Ketik kata apa saja untuk cek status KBBI VI (mis. memengaruhi, budidaya, siniar, peneltian)..."
                className="w-full rounded-xl border border-slate-200 bg-slate-50/70 py-2 pl-9 pr-3 text-[13px] focus:border-[#0B2545] focus:bg-white focus:outline-none"
              />
            </div>

            {/* Instant Live KBBI VI Verdict Card */}
            {kbbiLookup && eydDictSearch.trim() && (
              <div
                className={`rounded-xl border p-4 text-[13px] ${
                  kbbiLookup.status === 'exact' || kbbiLookup.status === 'derived'
                    ? 'border-teal-200 bg-teal-50/50 text-teal-950'
                    : kbbiLookup.status === 'nonstandard'
                      ? 'border-amber-200 bg-amber-50/60 text-amber-950'
                      : 'border-rose-200 bg-rose-50/50 text-rose-950'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-semibold">
                    {kbbiLookup.status === 'exact' && (
                      <>
                        "{eydDictSearch.trim()}" terdaftar sebagai lema baku di KBBI VI.
                      </>
                    )}
                    {kbbiLookup.status === 'derived' && (
                      <>
                        "{eydDictSearch.trim()}" merupakan bentuk berimbuhan valid dari lema KBBI VI.
                      </>
                    )}
                    {kbbiLookup.status === 'nonstandard' && (
                      <>
                        "{eydDictSearch.trim()}" adalah bentuk tidak baku. Gunakan:{' '}
                        <span className="rounded bg-white px-1.5 py-0.5 font-bold text-[#0f766e]">
                          {kbbiLookup.standardReplacement}
                        </span>
                      </>
                    )}
                    {kbbiLookup.status === 'not_found' && (
                      <>"{eydDictSearch.trim()}" tidak ditemukan di kamus KBBI VI lokal.</>
                    )}
                  </div>
                  <div className="flex items-center gap-2 text-[12px] font-semibold">
                    <a
                      href={`https://kbbi.kemdikbud.go.id/entri/${encodeURIComponent(
                        kbbiLookup.standardReplacement || eydDictSearch.trim(),
                      )}`}
                      target="_blank"
                      rel="noreferrer"
                      className="inline-flex items-center gap-1 text-[#0b2545] hover:underline"
                    >
                      Buka KBBI VI Daring <ExternalLink className="h-3.5 w-3.5" />
                    </a>
                    <span className="text-slate-300">·</span>
                    <a
                      href={`https://kbbi.web.id/${encodeURIComponent(
                        kbbiLookup.standardReplacement || eydDictSearch.trim(),
                      )}`}
                      target="_blank"
                      rel="noreferrer"
                      className="inline-flex items-center gap-1 text-slate-600 hover:underline"
                    >
                      kbbi.web.id <ExternalLink className="h-3.5 w-3.5" />
                    </a>
                  </div>
                </div>

                {kbbiLookup.suggestions.length > 0 && kbbiLookup.status === 'not_found' && (
                  <div className="mt-2.5 flex flex-wrap items-center gap-1.5 text-[12px]">
                    <span className="text-slate-600">Mungkin maksud Anda:</span>
                    {kbbiLookup.suggestions.map((s) => (
                      <button
                        key={s}
                        type="button"
                        onClick={() => setEydDictSearch(s)}
                        className="rounded-lg border border-slate-200 bg-white px-2.5 py-0.5 font-semibold text-[#0b2545] hover:border-[#0b2545]"
                      >
                        {s}
                      </button>
                    ))}
                  </div>
                )}

                {kbbiLookup.prefixMatches.length > 0 && (
                  <div className="mt-2.5 flex flex-wrap items-center gap-1.5 text-[11.5px]">
                    <span className="text-slate-500">Lema terkait di KBBI VI:</span>
                    {kbbiLookup.prefixMatches.slice(0, 14).map((w) => (
                      <span
                        key={w}
                        className="rounded-md bg-white/80 px-2 py-0.5 font-medium text-slate-700"
                      >
                        {w}
                      </span>
                    ))}
                  </div>
                )}
              </div>
            )}

            {/* Official PPTA Tabel 21-26 Non-Standard -> Standard Reference Table */}
            <div>
              <div className="mb-2 text-[12px] font-semibold text-[#4c5056]">
                Daftar Pasangan Tidak Baku &rarr; Baku Resmi PPTA 2026 ({filteredEydDict.length})
              </div>
              <div className="max-h-[420px] overflow-y-auto rounded-xl border border-slate-200/80 text-[13px]">
                <table className="w-full text-left">
                  <thead className="sticky top-0 bg-slate-50 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                    <tr>
                      <th className="px-4 py-2.5">Bentuk Tidak Baku</th>
                      <th className="px-4 py-2.5">Bentuk Baku (EYD V / KBBI VI)</th>
                      <th className="px-4 py-2.5">Acuan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredEydDict.map((row, i) => (
                      <tr key={i}>
                        <td className="px-4 py-2.5 text-rose-700 line-through decoration-rose-300">
                          {row.wrong}
                        </td>
                        <td className="px-4 py-2.5 font-semibold text-teal-800">{row.standard}</td>
                        <td className="px-4 py-2.5 text-[12px] text-slate-500">{row.category}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  // ==================== 5. ALAT: UJI ANGKA & SATUAN ====================
  if (topic === 'tool-si') {
    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-[#1b1e23]/[0.08] pb-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-[18px] font-semibold tracking-[-0.015em] text-[#1b1e23]">
              Uji Penulisan Angka &amp; Satuan SI
            </h2>
            <p className="mt-1 text-[13px] text-[#4c5056]">
              Tempel potongan paragraf untuk memeriksa dan memperbaiki spasi satuan, derajat, serta bilangan.
            </p>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => onNavigateTopic('numbers')}
              className="rounded-xl border border-[#1b1e23]/12 bg-white px-3 py-1.5 text-[12px] font-medium text-[#4c5056] transition hover:bg-[#f7faff] hover:text-[#1b1e23]"
            >
              Lihat Kaidah
            </button>
            <button
              type="button"
              onClick={() => setSup4Input(SAMPLE_SI_TEXT)}
              className="rounded-xl border border-[#1b1e23]/12 bg-white px-3 py-1.5 text-[12px] font-medium text-[#1b1e23] transition hover:bg-[#f7faff]"
            >
              Isi Contoh
            </button>
            <button
              type="button"
              onClick={() => setSup4Input('')}
              className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-2 text-rose-700 transition hover:bg-rose-50"
              title="Kosongkan semua"
              aria-label="Kosongkan semua"
            >
              <Trash2 className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>

        <div className="mt-5 space-y-4">
          <div>
            <label htmlFor="pg-si-input" className="mb-1.5 block text-[12.5px] font-semibold text-[#1b1e23]">
              Paragraf Uji
            </label>
            <textarea
              id="pg-si-input"
              rows={4}
              value={sup4Input}
              onChange={(e) => setSup4Input(e.target.value)}
              placeholder="Tempel teks paragraf di sini atau klik Isi Contoh di kanan atas..."
              className={inputCls}
            />
          </div>

          {sup4Input.trim() ? (
            <div>
              <div className="mb-2 text-[12.5px] font-semibold text-[#1b1e23]">
                Hasil Pemeriksaan ({sup4Issues.length} temuan)
              </div>
              {sup4Issues.length === 0 ? (
                <div className="flex items-center gap-2 rounded-xl border border-teal-200 bg-teal-50/50 p-3.5 text-[13px] font-medium text-teal-900">
                  <CheckCircle2 className="h-4 w-4 text-[#0f766e]" /> Penulisan angka dan satuan sudah sesuai.
                </div>
              ) : (
                <ul className="space-y-1.5 rounded-xl border border-amber-200/80 bg-amber-50/50 p-4 text-[12.5px] text-amber-950">
                  {sup4Issues.map((iss, i) => (
                    <li key={i}>• {iss}</li>
                  ))}
                </ul>
              )}
            </div>
          ) : (
            <div className="rounded-xl border border-dashed border-[#1b1e23]/15 bg-[#f7faff] px-5 py-8 text-center text-[13px] text-[#4c5056]">
              Masukkan paragraf di atas untuk mulai memeriksa penulisan angka dan satuan SI.
            </div>
          )}

          {sup4AutoFixed.count > 0 && (
            <div className="rounded-xl border border-teal-200/80 bg-teal-50/40 p-4">
              <div className="flex items-center justify-between gap-2">
                <span className="text-[12.5px] font-semibold text-teal-800">
                  Hasil Perbaikan Otomatis ({sup4AutoFixed.count} koreksi)
                </span>
                <button
                  type="button"
                  onClick={() => copyText('si-fixed', sup4AutoFixed.text)}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#0B2545] px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
                >
                  {copiedKey === 'si-fixed' ? (
                    <Check className="h-3.5 w-3.5" />
                  ) : (
                    <Copy className="h-3.5 w-3.5" />
                  )}
                  {copiedKey === 'si-fixed' ? 'Tersalin' : 'Salin Hasil'}
                </button>
              </div>
              <p className="mt-2.5 font-ppta text-[15px] leading-relaxed text-slate-900">
                {sup4AutoFixed.text}
              </p>
            </div>
          )}
        </div>
      </div>
    );
  }

  // ==================== 6. ALAT: PEMERIKSA RESOLUSI GAMBAR ====================
  if (topic === 'tool-dpi') {
    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
              Pemeriksa Resolusi Gambar (300 DPI)
            </h2>
            <p className="mt-1 text-[13px] text-slate-500">
              Pastikan gambar cukup tajam sebelum dimasukkan ke Word. Lebar penuh 14 cm membutuhkan minimal 1654 piksel.
            </p>
          </div>
          <div>
            <input
              ref={imgInputRef}
              type="file"
              accept="image/png,image/jpeg,image/webp"
              className="hidden"
              onChange={(e) => {
                handleImageDpiCheck(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
            {checkedImg && (
              <button
                type="button"
                onClick={() => imgInputRef.current?.click()}
                className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-[12.5px] font-semibold text-slate-700 transition hover:bg-slate-50"
              >
                <Upload className="h-4 w-4" /> Ganti Gambar
              </button>
            )}
          </div>
        </div>

        {/* Visual title word counter */}
        {imgError && (
          <div
            role="alert"
            className="mt-4 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-[12.5px] font-medium text-rose-800"
          >
            {imgError}
          </div>
        )}
        <div className="mt-5">
          <div className="mb-1.5 flex items-center justify-between">
            <label htmlFor="pg-ga-title" className="text-[12.5px] font-semibold text-slate-700">
              Cek Panjang Judul Gambar / Abstrak Grafis (Maks. 6 Kata Inti)
            </label>
            <span
              className={`rounded-md px-2 py-0.5 text-[11.5px] font-bold tabular-nums ${
                gaContentWords <= 6 ? 'bg-teal-50 text-teal-800' : 'bg-rose-50 text-rose-700'
              }`}
            >
              {gaContentWords} / 6 kata inti
            </span>
          </div>
          <input
            id="pg-ga-title"
            type="text"
            value={gaTitleInput}
            onChange={(e) => setGaTitleInput(e.target.value)}
            placeholder="Ketik judul singkat gambar..."
            className={inputCls}
          />
        </div>

        {checkedImg ? (
          <div className="mt-6 grid grid-cols-1 gap-5 border-t border-slate-100 pt-5 lg:grid-cols-12">
            <div className="space-y-3 lg:col-span-5">
              <div
                className={`flex items-center gap-2.5 rounded-xl border p-3.5 text-[12.5px] font-semibold ${
                  checkedImg.dpiAt14cm >= 300
                    ? 'border-teal-200 bg-teal-50/50 text-teal-900'
                    : checkedImg.dpiAt14cm >= 200
                      ? 'border-amber-200 bg-amber-50/60 text-amber-900'
                      : 'border-rose-200 bg-rose-50/60 text-rose-900'
                }`}
              >
                {checkedImg.dpiAt14cm >= 300 ? (
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-teal-600" />
                ) : (
                  <AlertTriangle className="h-4 w-4 shrink-0" />
                )}
                <span>
                  {checkedImg.dpiAt14cm >= 300
                    ? `Memenuhi standar (${checkedImg.dpiAt14cm} DPI pada lebar 14 cm)`
                    : checkedImg.dpiAt14cm >= 200
                      ? `Cukup (${checkedImg.dpiAt14cm} DPI di 14 cm, idealnya 1654 px ke atas)`
                      : `Kurang tajam (${checkedImg.dpiAt14cm} DPI di 14 cm, berisiko pecah)`}
                </span>
              </div>
              <div className="grid grid-cols-2 gap-2.5">
                <div className="rounded-xl border border-slate-100 bg-slate-50/70 p-3">
                  <div className="text-[11px] text-slate-500">Dimensi Piksel</div>
                  <div className="mt-0.5 font-mono text-[13.5px] font-bold text-slate-900">
                    {checkedImg.width} × {checkedImg.height} px
                  </div>
                </div>
                <div className="rounded-xl border border-slate-100 bg-slate-50/70 p-3">
                  <div className="text-[11px] text-slate-500">Ukuran Berkas</div>
                  <div className="mt-0.5 font-mono text-[13.5px] font-bold text-slate-900">
                    {checkedImg.sizeKb} KB
                  </div>
                </div>
                <div className="rounded-xl border border-slate-100 bg-slate-50/70 p-3">
                  <div className="text-[11px] text-slate-500">DPI Lebar 14 cm</div>
                  <div className="mt-0.5 font-mono text-[13.5px] font-bold text-[#0B2545]">
                    ~{checkedImg.dpiAt14cm} DPI
                  </div>
                </div>
                <div className="rounded-xl border border-slate-100 bg-slate-50/70 p-3">
                  <div className="text-[11px] text-slate-500">DPI Lebar 10 cm</div>
                  <div className="mt-0.5 font-mono text-[13.5px] font-bold text-teal-700">
                    ~{checkedImg.dpiAt10cm} DPI
                  </div>
                </div>
              </div>
            </div>

            <div className="rounded-xl border border-slate-200/80 bg-slate-50/70 p-5 text-center lg:col-span-7">
              <div className="mx-auto max-w-md rounded-lg bg-white p-4 shadow-xs">
                <img
                  src={checkedImg.url}
                  alt={checkedImg.name}
                  className="mx-auto max-h-56 rounded object-contain"
                />
                {gaTitleInput.trim() && (
                  <p className="mt-3 font-ppta text-[14px] font-bold text-slate-900">
                    {gaTitleInput}
                  </p>
                )}
              </div>
              <p className="mt-2.5 text-[11.5px] text-slate-500">{checkedImg.name}</p>
            </div>
          </div>
        ) : (
          <div className="mt-6 flex flex-col items-center justify-center gap-3 rounded-xl border border-dashed border-slate-300 bg-slate-50/60 px-6 py-10 text-center">
            <p className="text-[13px] text-slate-500">
              Belum ada gambar yang dipilih. Pilih berkas PNG atau JPG untuk melihat dimensi dan estimasi DPI cetak.
            </p>
            <button
              type="button"
              onClick={() => imgInputRef.current?.click()}
              className="inline-flex items-center gap-2 rounded-xl bg-[#0B2545] px-4 py-2.5 text-[12.5px] font-semibold text-white transition hover:bg-[#133866]"
            >
              <Upload className="h-4 w-4" /> Pilih Gambar
            </button>
          </div>
        )}
      </div>
    );
  }

  // ==================== 7. ALAT: FORMAT SITASI & PENERBIT ====================
  if (topic === 'tool-citation') {
    return (
      <div className={cardCls}>
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 xl:flex-row xl:items-center xl:justify-between">
          <div className="min-w-0">
            <h2 className="text-[18px] font-bold tracking-tight text-slate-900">
              Format Sitasi &amp; Singkatan Penerbit
            </h2>
            <p className="mt-1 text-[13px] text-slate-500">
              Susun daftar pustaka bergaya CSE edisi ke-9 atau cari singkatan resmi nama penerbit.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex shrink-0 rounded-xl bg-slate-100 p-1 text-[12.5px] font-semibold">
              <button
                type="button"
                onClick={() => setCitationToolMode('builder')}
                className={`rounded-lg px-3.5 py-1.5 transition ${
                  citationToolMode === 'builder'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Buat Sitasi
              </button>
              <button
                type="button"
                onClick={() => setCitationToolMode('publishers')}
                className={`rounded-lg px-3.5 py-1.5 transition ${
                  citationToolMode === 'publishers'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Kamus Penerbit ({SUPPLEMENT_9_PUBLISHERS.length})
              </button>
            </div>
            {citationToolMode === 'builder' && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    setCiteType('book');
                    setAuthors('Puspitawati H, Simanjuntak M, Hayati L');
                    setYear('2025');
                    setTitle('Kajian Ketahanan Keluarga dan Ekologi Manusia');
                    setSource('Academic Press');
                    setCity('New York (US)');
                    setVolume('');
                    setIssue('');
                    setPages('');
                    setDoiOrUrl('');
                    setCrError(null);
                  }}
                  className="rounded-xl border border-slate-200 bg-white px-3 py-1.5 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
                >
                  Isi Contoh
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setAuthors('');
                    setYear('');
                    setTitle('');
                    setSource('');
                    setCity('');
                    setVolume('');
                    setIssue('');
                    setPages('');
                    setDoiOrUrl('');
                    setCrQuery('');
                    setCrError(null);
                  }}
                  className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-2 text-rose-700 transition hover:bg-rose-50"
                  title="Kosongkan semua"
                  aria-label="Kosongkan semua"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </>
            )}
          </div>
        </div>

        {citationToolMode === 'builder' ? (
          <div className="mt-5 space-y-5">
            {/* Search by DOI or Title */}
            <div>
              <label htmlFor="pg-cr-query" className="mb-1.5 block text-[12.5px] font-semibold text-slate-700">
                Cari Otomatis dari DOI atau Judul Artikel
              </label>
              <div className="flex flex-col gap-2 rounded-xl border border-slate-200 bg-slate-50/70 p-1.5 transition focus-within:border-[#0B2545] focus-within:bg-white sm:flex-row sm:items-center">
                <div className="flex flex-1 items-center gap-2 px-2">
                  <Search className="h-4 w-4 shrink-0 text-slate-400" />
                  <input
                    id="pg-cr-query"
                    type="text"
                    value={crQuery}
                    onChange={(e) => setCrQuery(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        handleQuickCitationLookup();
                      }
                    }}
                    placeholder="Tempel DOI (mis. 10.1038/...) atau judul artikel..."
                    className="w-full bg-transparent py-1.5 text-[13px] text-slate-800 placeholder:text-slate-400 focus:outline-none"
                  />
                </div>
                <button
                  type="button"
                  onClick={handleQuickCitationLookup}
                  disabled={crLoading || !crQuery.trim()}
                  className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-[12.5px] font-semibold text-white transition hover:bg-[#0B5D56] disabled:opacity-40"
                >
                  {crLoading ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <Search className="h-3.5 w-3.5" />
                  )}
                  Isi Otomatis
                </button>
              </div>
              {crError && <p className="mt-1.5 text-[12px] font-medium text-rose-700">{crError}</p>}
            </div>

            {/* Form */}
            <div className="grid grid-cols-1 gap-3.5 sm:grid-cols-6">
              <div className="sm:col-span-2">
                <label htmlFor="pg-cite-type" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  Jenis Pustaka
                </label>
                <select
                  id="pg-cite-type"
                  value={citeType}
                  onChange={(e) => setCiteType(e.target.value as ReferenceType)}
                  className={inputCls}
                >
                  <option value="book">Buku</option>
                  <option value="journal">Artikel Jurnal</option>
                  <option value="proceeding">Prosiding Seminar</option>
                  <option value="thesis">Skripsi / Tesis / Disertasi / TA</option>
                  <option value="patent">Paten</option>
                  <option value="newspaper">Surat Kabar</option>
                  <option value="legal">Dokumen Legal (UU / PP / Permen)</option>
                </select>
              </div>
              <div className="sm:col-span-3">
                <label htmlFor="pg-field-1" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  {citeType === 'legal'
                    ? 'Singkatan Dokumen (mis. UU / Permen)'
                    : citeType === 'patent'
                      ? 'Nama Penemu Paten'
                      : 'Nama Penulis (kosongkan jika tanpa penulis)'}
                </label>
                <input id="pg-field-1"
                  type="text"
                  value={authors}
                  onChange={(e) => setAuthors(e.target.value)}
                  placeholder={
                    citeType === 'legal'
                      ? 'Contoh: Permen'
                      : 'Contoh: Puspitawati H, Simanjuntak M'
                  }
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-1">
                <label htmlFor="pg-field-2" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  Tahun
                </label>
                <input id="pg-field-2"
                  type="text"
                  value={year}
                  onChange={(e) => setYear(e.target.value)}
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-6">
                <label htmlFor="pg-field-3" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  {citeType === 'legal' ? 'Nama Lengkap Peraturan / Dokumen Legal' : 'Judul Karya'}
                </label>
                <input id="pg-field-3"
                  type="text"
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-4">
                <label htmlFor="pg-field-4" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  {citeType === 'book'
                    ? 'Nama Penerbit'
                    : citeType === 'patent'
                      ? 'Lembaga Pemegang Paten'
                      : citeType === 'newspaper'
                        ? 'Nama Surat Kabar'
                        : citeType === 'legal'
                          ? 'Keterangan Tambahan (Opsional)'
                          : 'Nama Jurnal / Prosiding / Institusi'}
                </label>
                <input id="pg-field-4"
                  type="text"
                  value={source}
                  onChange={(e) => setSource(e.target.value)}
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-2">
                <label htmlFor="pg-field-5" className="mb-1 block text-[12px] font-semibold text-slate-600">
                  {citeType === 'patent' ? 'Nomor Paten' : 'Kota (Opsional)'}
                </label>
                <input id="pg-field-5"
                  type="text"
                  value={citeType === 'patent' ? doiOrUrl : city}
                  onChange={(e) =>
                    citeType === 'patent' ? setDoiOrUrl(e.target.value) : setCity(e.target.value)
                  }
                  placeholder={citeType === 'patent' ? 'Paten Indonesia ID S000010062' : 'Bogor'}
                  className={inputCls}
                />
              </div>
            </div>

            {/* Output Preview */}
            <div className="rounded-xl border border-slate-200/80 bg-slate-50/70 p-4">
              {authors.trim() || title.trim() ? (
                <>
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/70 pb-3">
                    <div className="flex flex-wrap items-center gap-3 text-[12.5px]">
                      <span className="text-slate-500">
                        Sitasi Teks:{' '}
                        <code className="rounded-md border border-slate-200 bg-white px-2 py-0.5 font-bold text-[#0B2545]">
                          {inTextId}
                        </code>
                      </span>
                      {citeType === 'book' && source.trim() && (
                        <span className="text-teal-800">
                          Singkatan Penerbit:{' '}
                          <strong>{abbreviatePublisherSupplement9(source)}</strong>
                        </span>
                      )}
                    </div>
                    <button
                      type="button"
                      onClick={() => copyText('bib9', bib.plain)}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0B2545] px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
                    >
                      {copiedKey === 'bib9' ? (
                        <Check className="h-3.5 w-3.5" />
                      ) : (
                        <Copy className="h-3.5 w-3.5" />
                      )}
                      {copiedKey === 'bib9' ? 'Tersalin' : 'Salin Daftar Pustaka'}
                    </button>
                  </div>
                  <p className="mt-3 font-ppta text-[15px] leading-relaxed text-slate-900">
                    {bib.segments.map((seg, i) =>
                      seg.italic ? <em key={i}>{seg.text}</em> : <span key={i}>{seg.text}</span>,
                    )}
                  </p>
                </>
              ) : (
                <p className="py-2 text-center text-[13px] text-slate-500">
                  Isi data pustaka di atas atau cari melalui DOI untuk melihat hasil format sitasi.
                </p>
              )}
            </div>
          </div>
        ) : (
          <div className="mt-5 space-y-3">
            <div className="relative">
              <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="text"
                value={pubSearch}
                onChange={(e) => setPubSearch(e.target.value)}
                placeholder="Cari nama penerbit (mis. Wiley, Elsevier, IPB Press)..."
                className="w-full rounded-xl border border-slate-200 bg-slate-50/70 py-2 pl-9 pr-3 text-[13px] focus:border-[#0B2545] focus:bg-white focus:outline-none"
              />
            </div>
            <div className="max-h-[460px] overflow-y-auto rounded-xl border border-slate-200/80 text-[13px]">
              <table className="w-full text-left">
                <thead className="sticky top-0 bg-slate-50 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  <tr>
                    <th className="px-4 py-2.5">Nama Lengkap Penerbit</th>
                    <th className="px-4 py-2.5">Singkatan Resmi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredPublishers.map((p, i) => (
                    <tr key={i}>
                      <td className="px-4 py-2.5 text-slate-700">{p.full}</td>
                      <td className="px-4 py-2.5 font-mono text-[12px] font-bold text-teal-800">
                        {p.abbr}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    );
  }

  // ==================== 8. ALAT: PENILAIAN TKT (PROTOTIPE) ====================
  return (
    <div className={cardCls}>
      <div className="flex flex-col gap-4 border-b border-[#1b1e23]/[0.08] pb-4 md:flex-row md:items-center md:justify-between">
        <div>
          <h2 className="text-[18px] font-semibold tracking-[-0.015em] text-[#1b1e23]">
            Penilaian Tingkat Kesiapan Teknologi (TKT)
          </h2>
          <p className="mt-1 text-[13px] text-[#4c5056]">
            Khusus jalur Tugas Akhir Prototipe atau Riset Terapan. Centang indikator yang telah dicapai.
          </p>
        </div>
        <div className="flex items-center gap-2">
          {completedLevels.length > 0 && (
            <button
              type="button"
              onClick={() => setCompletedLevels([])}
              className="rounded-xl border border-rose-200/80 bg-rose-50/40 p-2 text-rose-700 transition hover:bg-rose-50"
              title="Reset pilihan"
              aria-label="Reset pilihan"
            >
              <Trash2 className="h-3.5 w-3.5" />
            </button>
          )}
          <div className="inline-flex shrink-0 items-center rounded-xl bg-[#0b2545] px-4 py-2 text-white">
            <div>
              <div className="text-[11px] font-medium text-white/70">Capaian Saat Ini</div>
              <div className="text-[17px] font-semibold tabular-nums">
                TKT Level {achievedTrl} <span className="text-[12px] font-normal text-white/60">/ 9</span>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Subtle Progress Meter */}
      <div className="mt-4 h-1.5 w-full overflow-hidden rounded-full bg-[#ebf0f7]">
        <div
          className="h-full rounded-full bg-[#0f766e] transition-all duration-300"
          style={{ width: `${Math.round((achievedTrl / 9) * 100)}%` }}
        />
      </div>

      {/* Official PPTA 2026 Multistrata TKT Targets */}
      <div className="mt-4 grid grid-cols-1 gap-2 sm:grid-cols-3">
        {trlTargets.map((t) => {
          const met = achievedTrl >= t.minLevel;
          return (
            <div
              key={t.strata}
              className={`rounded-xl border px-3 py-2.5 text-[12px] transition ${
                met
                  ? 'border-teal-200 bg-teal-50/50 text-teal-900'
                  : 'border-[#1b1e23]/[0.08] bg-[#f7faff] text-[#4c5056]'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-[#1b1e23]">{t.strata}</span>
                <span
                  className={`rounded-md px-1.5 py-0.5 text-[11px] font-bold tabular-nums ${
                    met ? 'bg-[#0f766e] text-white' : 'bg-[#ebf0f7] text-[#0b2545]'
                  }`}
                >
                  TKT {t.minLevel}-{t.maxLevel}
                </span>
              </div>
              <p className="mt-1 text-[11.5px] leading-snug text-[#4c5056]">{t.note}</p>
            </div>
          );
        })}
      </div>

      <div className="mt-4 flex flex-wrap gap-1.5">
        {SUPPLEMENT_3_TRL_DOMAINS.map((d) => (
          <button
            key={d.id}
            type="button"
            onClick={() => setTrlDomain(d.id)}
            className={`rounded-lg px-3 py-1.5 text-[12px] font-semibold transition ${
              trlDomain === d.id
                ? 'bg-slate-900 text-white'
                : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
            }`}
          >
            {d.label}
          </button>
        ))}
      </div>

      <div className="mt-4 space-y-2">
        {activeTrlLevels.map((item) => {
          const checked = completedLevels.includes(item.level);
          return (
            <label
              key={item.level}
              className={`flex cursor-pointer items-start gap-3.5 rounded-xl border p-3.5 transition ${
                checked
                  ? 'border-teal-200 bg-teal-50/40'
                  : 'border-slate-200/70 bg-white hover:bg-slate-50'
              }`}
            >
              <input
                type="checkbox"
                checked={checked}
                onChange={() =>
                  setCompletedLevels((prev) =>
                    prev.includes(item.level)
                      ? prev.filter((x) => x !== item.level)
                      : [...prev, item.level].sort((a, b) => a - b),
                  )
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-[#0F766E]"
              />
              <div className="flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="rounded-md bg-[#0B2545] px-2 py-0.5 text-[11px] font-bold text-white">
                    TKT {item.level}
                  </span>
                  <span className="text-[11.5px] font-medium text-slate-400">{item.phase}</span>
                  <span className="text-[13px] font-semibold text-slate-900">{item.title}</span>
                </div>
                <p className="mt-1 text-[12.5px] leading-relaxed text-slate-600">
                  {item.indicator}
                </p>
              </div>
            </label>
          );
        })}
      </div>
    </div>
  );
};
