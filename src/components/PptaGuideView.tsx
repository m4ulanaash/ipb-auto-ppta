import React, { useRef, useState } from 'react';
import {
  AlertTriangle,
  Calculator,
  Check,
  CheckCircle2,
  Copy,
  Download,
  FlaskConical,
  Image,
  Loader2,
  Palette,
  Quote,
  Ruler,
  Search,
  Upload,
  Wand2,
} from 'lucide-react';
import { searchReferencesByQuery } from '../engine/crossrefClient';
import { detectSupplement4Violations, inspectImagePixelSize } from '../engine/pptaChecker';
import { autoFixSupplement4InText } from '../engine/pptaFormatter';
import {
  IPB_FACULTIES,
  ReferenceType,
  SUPPLEMENT_3_TRL_DOMAINS,
  SUPPLEMENT_7_AUTHOR_RULES,
  SUPPLEMENT_9_PUBLISHERS,
  TRL_LEVELS,
  abbreviatePublisherSupplement9,
  countContentWordsExcludingPrepositions,
  formatBibliographyCSE,
  formatInTextCitationCSE,
} from '../engine/pptaRules';

type GuideSubTab = 'suplemen1' | 'suplemen3' | 'suplemen4' | 'suplemen56' | 'suplemen789';

export const PptaGuideView: React.FC = () => {
  const [subTab, setSubTab] = useState<GuideSubTab>('suplemen1');

  // Suplemen 3 TRL Calculator state
  const [trlDomain, setTrlDomain] = useState<string>('software');
  const [completedLevels, setCompletedLevels] = useState<number[]>([1, 2, 3, 4]);

  // Suplemen 4 Live Tester
  const [sup4Input, setSup4Input] = useState(
    'Pada bab ke 4 penelitian tahun 2000an ini, sebanyak 3.764 sampel diuji pada suhu 20oC dengan gaya 100N dan frekuensi 50Hz serta kadar berturut-turut 3,4, 0,5, 4,5 mg.',
  );
  const sup4Issues = detectSupplement4Violations(sup4Input);
  const sup4AutoFixed = autoFixSupplement4InText(sup4Input);

  // Suplemen 6 Graphical Abstract Title & 300 DPI Checker
  const [gaTitleInput, setGaTitleInput] = useState(
    'Otomatisasi Validasi Format Dokumen PPTA IPB',
  );
  const gaContentWords = countContentWordsExcludingPrepositions(gaTitleInput);
  const imgInputRef = useRef<HTMLInputElement>(null);
  const [checkedImg, setCheckedImg] = useState<{
    name: string;
    url: string;
    width: number;
    height: number;
    sizeKb: number;
    dpiAt14cm: number;
    dpiAt10cm: number;
  } | null>(null);

  // Suplemen 7-9 Citation & Publisher Finder
  const [citeType, setCiteType] = useState<ReferenceType>('book');
  const [authors, setAuthors] = useState('Puspitawati H, Simanjuntak M, Hayati L');
  const [year, setYear] = useState('2025');
  const [title, setTitle] = useState('Kajian Ketahanan Keluarga dan Ekologi Manusia');
  const [source, setSource] = useState('Academic Press');
  const [city, setCity] = useState('New York (US)');
  const [volume, setVolume] = useState('11');
  const [issue, setIssue] = useState('2');
  const [pages, setPages] = useState('45-58');
  const [doiOrUrl, setDoiOrUrl] = useState('');
  const [crQuery, setCrQuery] = useState('');
  const [crLoading, setCrLoading] = useState(false);
  const [crError, setCrError] = useState<string | null>(null);
  const [pubSearch, setPubSearch] = useState('');
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const inTextId = formatInTextCitationCSE(authors, year, 'id');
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

  const handleImageDpiCheck = async (file: File | undefined) => {
    if (!file) return;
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
    if (!dim) return;
    const dpiAt14cm = Math.round(dim.width / (14 / 2.54));
    const dpiAt10cm = Math.round(dim.width / (10 / 2.54));
    setCheckedImg({
      name: file.name,
      url,
      width: dim.width,
      height: dim.height,
      sizeKb: Math.round(file.size / 1024),
      dpiAt14cm,
      dpiAt10cm,
    });
  };

  const handleQuickCrossrefFill = async () => {
    if (!crQuery.trim()) return;
    setCrLoading(true);
    setCrError(null);
    try {
      const results = await searchReferencesByQuery(crQuery);
      if (results.length === 0) {
        setCrError('Tidak ditemukan artikel/DOI di Crossref.');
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
      setCrError(e instanceof Error ? e.message : 'Gagal mengambil data Crossref.');
    } finally {
      setCrLoading(false);
    }
  };

  const achievedTrl = completedLevels.length > 0 ? Math.max(...completedLevels) : 0;

  const filteredPublishers = SUPPLEMENT_9_PUBLISHERS.filter(
    (p) =>
      p.full.toLowerCase().includes(pubSearch.toLowerCase()) ||
      p.abbr.toLowerCase().includes(pubSearch.toLowerCase()),
  );

  const copyText = (key: string, val: string) => {
    navigator.clipboard?.writeText(val);
    setCopiedKey(key);
    setTimeout(() => setCopiedKey(null), 1500);
  };

  const inputCls =
    'w-full rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2 text-[13px] font-medium text-slate-800 transition focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10';

  return (
    <div className="space-y-5">
      {/* Single-Row Clean Segmented Sub-Navigation */}
      <div className="grid grid-cols-2 gap-1 rounded-2xl border border-slate-200/80 bg-white p-1.5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] sm:grid-cols-5">
        {(
          [
            ['suplemen1', 'Aturan & Sampul', <Ruler className="h-3.5 w-3.5" />],
            ['suplemen3', 'Kalkulator TKT', <Calculator className="h-3.5 w-3.5" />],
            ['suplemen4', 'Angka & SI', <FlaskConical className="h-3.5 w-3.5" />],
            ['suplemen56', 'Tabel & 300 DPI', <Image className="h-3.5 w-3.5" />],
            ['suplemen789', 'Sitasi & Penerbit', <Quote className="h-3.5 w-3.5" />],
          ] as const
        ).map(([id, label, icon]) => (
          <button
            key={id}
            type="button"
            onClick={() => setSubTab(id)}
            className={`inline-flex items-center justify-center gap-1.5 rounded-xl px-3 py-2 text-[12.5px] font-semibold transition ${
              subTab === id
                ? 'bg-[#0B2545] text-white shadow-xs'
                : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            {icon}
            <span className="truncate">{label}</span>
          </button>
        ))}
      </div>

      {/* SUPLEMEN 1: ATURAN 2026 & WARNA SAMPUL */}
      {subTab === 'suplemen1' && (
        <div className="space-y-5">
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
            <h2 className="text-[16px] font-bold tracking-tight text-slate-900">
              Ringkasan Ketentuan PPTA IPB University (Edisi 2026)
            </h2>
            <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-4">
              {[
                {
                  title: 'Kertas & Mirror Margin',
                  items: [
                    'Kertas A4 (21,0 × 29,7 cm), HVS 80 gr',
                    'Bolak-balik (Mirror): Dalam 4 cm, Luar/Atas/Bawah 3 cm',
                    'Nomor halaman pojok atas (3 cm samping, 2 cm atas)',
                    'Pengesahan di halaman gasal, Tim Penguji di halaman genap',
                  ],
                },
                {
                  title: 'Tipografi & Bab',
                  items: [
                    'Times New Roman 12 pt (Courier New 11 pt khusus kode)',
                    'Spasi 1,0 tunggal, Justify, indent paragraf 1 cm',
                    'Maks. 3 level bab: H1 14pt Bold Kapital, H2 12pt Bold, H3 non-bold',
                    'Setiap bab baru mulai di halaman baru termasuk Daftar Pustaka',
                  ],
                },
                {
                  title: 'Aturan Baru 2026',
                  items: [
                    'Deklarasi AI wajib pada halaman Pernyataan & © Hak Cipta IPB',
                    'Similarity Index (Turnitin) maksimal 25%',
                    'Judul maks. 15 kata inti, 3 baris segitiga terbalik, Logo IPB 2,5 cm',
                    'Volume kata: S1/D4 5.000–20.000; S2/S3 10.000–40.000 kata',
                  ],
                },
                {
                  title: 'Digital vs Cetak Fisik',
                  items: [
                    'Utama (Repositori Digital): latar putih tanpa warna sampul',
                    'Wajib watermark resmi IPB sisi kiri (opacity 50%)',
                    'Cetak fisik bersifat opsional sesuai permintaan pembimbing',
                    'Sorotan 3–5 poin (≤100 kar.) & Abstrak ≤200 kata (asing italic)',
                  ],
                },
              ].map((card) => (
                <div
                  key={card.title}
                  className="rounded-xl border border-slate-200/70 bg-slate-50/50 p-4"
                >
                  <h3 className="text-[12px] font-bold uppercase tracking-wider text-[#0B2545]">
                    {card.title}
                  </h3>
                  <ul className="mt-2.5 space-y-1.5 text-[12px] leading-relaxed text-slate-600">
                    {card.items.map((it, idx) => (
                      <li key={idx} className="flex gap-2">
                        <span className="mt-1.5 h-1 w-1 shrink-0 rounded-full bg-slate-400" />
                        <span>{it}</span>
                      </li>
                    ))}
                  </ul>
                </div>
              ))}
            </div>
          </div>

          {/* Pantone-style Official 2026 Cover Colors */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="inline-flex items-center gap-2 text-[15px] font-bold text-slate-900">
                  <Palette className="h-4 w-4 text-[#0B2545]" />
                  Warna Sampul Cetak Fisik Resmi 2026
                </h3>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  Mencakup pembaruan 2026: FTT (Merah), FISEMA (Hijau Toska), FKGiz (Sage), SSMI (Terakota), SB (Marun), dan SV (Magenta).
                </p>
              </div>
              <span className="rounded-lg bg-slate-100 px-2.5 py-1 text-[11px] font-semibold text-slate-600">
                {IPB_FACULTIES.length} Fakultas &amp; Sekolah
              </span>
            </div>
            <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
              {IPB_FACULTIES.map((f) => (
                <div
                  key={f.code}
                  className="flex items-center gap-3 rounded-xl border border-slate-200/80 bg-white p-3 transition hover:border-slate-300"
                >
                  <div
                    className="flex h-11 min-w-[64px] shrink-0 items-center justify-center rounded-lg border border-black/10 px-1.5 text-[9.5px] font-extrabold tracking-tight"
                    style={{ backgroundColor: f.coverHex, color: f.inkHex }}
                  >
                    {f.code.replace('_', ' ')}
                  </div>
                  <div className="min-w-0">
                    <div className="truncate text-[12.5px] font-semibold text-slate-900">{f.name}</div>
                    <div className="mt-0.5 text-[11.5px] text-slate-500">
                      {f.coverColorName} • {f.bindingType}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* SUPLEMEN 3: KALKULATOR TKT / TRL */}
      {subTab === 'suplemen3' && (
        <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
          <div className="flex flex-col gap-4 border-b border-slate-100 pb-5 md:flex-row md:items-center md:justify-between">
            <div>
              <h2 className="text-[16px] font-bold text-slate-900">
                Kalkulator Tingkat Kesiapan Teknologi (TKT / TRL)
              </h2>
              <p className="mt-0.5 text-[12px] text-slate-500">
                Centang indikator yang telah tercapai untuk menentukan level TKT Tugas Akhir Prototipe atau Riset Terapan.
              </p>
            </div>
            <div className="inline-flex items-center gap-3 rounded-xl bg-[#0B2545] px-5 py-3 text-white">
              <div>
                <div className="text-[10px] font-semibold uppercase tracking-widest text-white/60">
                  Capaian Saat Ini
                </div>
                <div className="text-xl font-extrabold tabular-nums">TKT Level {achievedTrl}</div>
              </div>
            </div>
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
            {TRL_LEVELS.map((item) => {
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
                      <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-500">
                        {item.phase}
                      </span>
                      <span className="text-[13px] font-semibold text-slate-900">{item.title}</span>
                    </div>
                    <p className="mt-1 text-[12px] text-slate-600">{item.indicator}</p>
                  </div>
                </label>
              );
            })}
          </div>
        </div>
      )}

      {/* SUPLEMEN 4: ANGKA, SATUAN SI & LAMBANG + LIVE TESTER */}
      {subTab === 'suplemen4' && (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-6">
            <div className="flex items-center gap-2">
              <Wand2 className="h-4 w-4 text-[#0B2545]" />
              <h3 className="text-[15px] font-bold text-slate-900">
                Uji &amp; Auto-Fix Angka / Satuan SI
              </h3>
            </div>
            <label className="mt-4 mb-1.5 block text-[12px] font-medium text-slate-600">
              Tempel paragraf uji (Suplemen 4)
            </label>
            <textarea
              rows={4}
              value={sup4Input}
              onChange={(e) => setSup4Input(e.target.value)}
              className={inputCls}
            />

            <div className="mt-4 space-y-3">
              <div className="text-[12px] font-semibold text-slate-700">
                Temuan ({sup4Issues.length})
              </div>
              {sup4Issues.length === 0 ? (
                <div className="flex items-center gap-2 rounded-xl border border-teal-200 bg-teal-50/50 p-3 text-[12.5px] font-semibold text-teal-800">
                  <CheckCircle2 className="h-4 w-4" /> Tidak ada pelanggaran Suplemen 4!
                </div>
              ) : (
                <ul className="space-y-1 rounded-xl border border-amber-200/80 bg-amber-50/50 p-3.5 text-[12px] text-amber-950">
                  {sup4Issues.map((iss, i) => (
                    <li key={i}>• {iss}</li>
                  ))}
                </ul>
              )}

              {sup4AutoFixed.count > 0 && (
                <div className="rounded-xl border border-teal-200/80 bg-teal-50/40 p-3.5">
                  <div className="text-[12px] font-semibold text-teal-800">
                    Hasil Auto-Fix ({sup4AutoFixed.count} perbaikan)
                  </div>
                  <p className="mt-1.5 font-ppta text-[14.5px] leading-relaxed text-slate-900">
                    {sup4AutoFixed.text}
                  </p>
                </div>
              )}
            </div>
          </div>

          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-6">
            <h3 className="text-[15px] font-bold text-slate-900">
              Pedoman Salah vs Benar (Suplemen 4)
            </h3>
            <div className="mt-4 overflow-hidden rounded-xl border border-slate-200/80 text-[12px]">
              <table className="w-full text-left">
                <thead className="bg-slate-50 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  <tr>
                    <th className="px-3.5 py-2.5">Salah</th>
                    <th className="px-3.5 py-2.5">Benar (PPTA IPB)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {[
                    ['tiga kg; 5 keranjang', '3 kg; lima keranjang'],
                    ['Gaya 100N; 50Hz', 'Gaya 100 N; 50 Hz'],
                    ['20oC; 20° C', '20 °C'],
                    ['3.764 (di teks)', '3764 (titik mulai ≥5 digit: 37.412)'],
                    ['3,4, 0,5, 4,5 m s⁻¹', '3,4; 0,5; 4,5 m s⁻¹ (pisah ;)'],
                    ['bab ke 4; tahun 2000an', 'bab ke-4; tahun 2000-an'],
                    ['30 botol diisi air.', 'Sampel air diisikan ke 30 botol.'],
                    ['tahun 1974-1978 (teks)', '1974 sampai 1978 (teks) / 1974–1978 (tabel)'],
                  ].map(([w, r], i) => (
                    <tr key={i}>
                      <td className="px-3.5 py-2.5 font-mono text-[11.5px] text-rose-700 line-through">{w}</td>
                      <td className="px-3.5 py-2.5 font-mono text-[11.5px] font-semibold text-teal-800">{r}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* SUPLEMEN 5 & 6: TABEL, GAMBAR, & 300 DPI CHECKER */}
      {subTab === 'suplemen56' && (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-6">
            <h3 className="text-[15px] font-bold text-slate-900">
              Suplemen 5: Pedoman Tabel Terbuka
            </h3>
            <ul className="mt-3 space-y-2 text-[12.5px] leading-relaxed text-slate-600">
              <li>• <strong className="text-slate-900">Nomor &amp; Judul:</strong> Di atas tabel, rata tengah, angka Arab tanpa titik (<code>Tabel 1</code>), frasa ringkas tanpa titik akhir.</li>
              <li>• <strong className="text-slate-900">Garis:</strong> Hanya 3 garis horizontal (atas 1 pt, bawah header 0,5 pt, dasar 1 pt) tanpa garis vertikal.</li>
              <li>• <strong className="text-slate-900">Catatan Kaki:</strong> Superscript huruf kecil (<code>a, b, c</code>), font Times New Roman 10 pt, sumber di baris pertama.</li>
              <li>• <strong className="text-slate-900">Daftar Tabel:</strong> Tidak perlu dibuat jika hanya terdapat satu tabel.</li>
            </ul>
          </div>

          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-6">
            <h3 className="text-[15px] font-bold text-slate-900">
              Suplemen 6: Gambar &amp; Abstrak Grafis
            </h3>
            <ul className="mt-3 space-y-2 text-[12.5px] leading-relaxed text-slate-600">
              <li>• <strong className="text-slate-900">Resolusi Minimum:</strong> 300 dpi, warna ramah buta warna (ColorBrewer / ColorOracle).</li>
              <li>• <strong className="text-slate-900">Abstrak Grafis:</strong> 1 halaman penuh, judul di <strong>bawah gambar</strong> maksimal 6 kata inti.</li>
              <li>• <strong className="text-slate-900">Deklarasi AI:</strong> Wajib dicantumkan jika visual dibuat dengan bantuan AI.</li>
            </ul>

            <div className="mt-4 border-t border-slate-100 pt-4">
              <div className="mb-1.5 flex items-center justify-between">
                <label className="text-[12px] font-medium text-slate-600">
                  Cek Judul Abstrak Grafis (Maks. 6 Kata Inti)
                </label>
                <span
                  className={`rounded-md px-2 py-0.5 text-[11px] font-bold tabular-nums ${
                    gaContentWords <= 6 ? 'bg-teal-50 text-teal-800' : 'bg-rose-50 text-rose-700'
                  }`}
                >
                  {gaContentWords} / 6 kata
                </span>
              </div>
              <input
                type="text"
                value={gaTitleInput}
                onChange={(e) => setGaTitleInput(e.target.value)}
                className={inputCls}
              />
            </div>
          </div>

          {/* Interactive 300 DPI Image & Graphical Abstract Checker */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-12">
            <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <div>
                <h3 className="text-[15px] font-bold text-slate-900">
                  Cek Resolusi Gambar &amp; Abstrak Grafis ≥ 300 DPI (Suplemen 6)
                </h3>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  Uji file PNG/JPG sebelum masuk Word — lebar penuh A4 (14 cm) membutuhkan minimal <strong>1654 px</strong> untuk 300 DPI.
                </p>
              </div>
              <div>
                <input
                  ref={imgInputRef}
                  type="file"
                  accept="image/png,image/jpeg,image/webp"
                  className="hidden"
                  onChange={(e) => handleImageDpiCheck(e.target.files?.[0])}
                />
                <button
                  type="button"
                  onClick={() => imgInputRef.current?.click()}
                  className="inline-flex items-center gap-2 rounded-xl bg-[#0B2545] px-4 py-2.5 text-[12.5px] font-semibold text-white shadow-xs transition hover:bg-[#133866]"
                >
                  <Upload className="h-4 w-4" /> Pilih Gambar (PNG / JPG)
                </button>
              </div>
            </div>

            {checkedImg && (
              <div className="mt-5 grid grid-cols-1 gap-5 border-t border-slate-100 pt-5 lg:grid-cols-12">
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
                        ? `LOLOS ≥300 DPI (${checkedImg.dpiAt14cm} DPI pada lebar 14 cm)`
                        : checkedImg.dpiAt14cm >= 200
                          ? `CUKUP (${checkedImg.dpiAt14cm} DPI di 14 cm — idealnya ≥1654 px)`
                          : `KURANG TAJAM (${checkedImg.dpiAt14cm} DPI di 14 cm — berisiko pecah)`}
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
                      <div className="text-[11px] text-slate-500">Ukuran File</div>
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

                <div className="studio-canvas rounded-xl border border-slate-200/80 p-5 text-center lg:col-span-7">
                  <div className="mx-auto max-w-md rounded-lg bg-white p-4 shadow-sm">
                    <img
                      src={checkedImg.url}
                      alt={checkedImg.name}
                      className="mx-auto max-h-52 rounded object-contain"
                    />
                    <p className="mt-3 font-ppta text-[14px] font-bold text-slate-900">
                      {gaTitleInput}
                    </p>
                  </div>
                  <p className="mt-2.5 text-[11px] text-slate-500">
                    {checkedImg.name} • Judul di bawah gambar ({gaContentWords}/6 kata inti)
                  </p>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* SUPLEMEN 7, 8, & 9: SITASI CSE, NAMA PENULIS MANCANEGARA, KAMUS PENERBIT */}
      {subTab === 'suplemen789' && (
        <div className="space-y-5">
          {/* Clean CSL Download Strip */}
          <div className="flex flex-col gap-3 rounded-2xl border border-slate-200/80 bg-white px-5 py-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)] sm:flex-row sm:items-center sm:justify-between">
            <div>
              <div className="text-[13.5px] font-bold text-slate-900">
                File CSL Sitasi Resmi IPB (Zotero, Mendeley &amp; Pandoc)
              </div>
              <p className="mt-0.5 text-[12px] text-slate-500">
                Adaptasi <code>auriza/csl-ipb</code> &amp; <code>raihanpka/ipb-thesis-latex</code> untuk sitasi CSE 9th otomatis.
              </p>
            </div>
            <div className="flex flex-wrap gap-2">
              <a
                href="/csl/ipb.csl"
                download="ipb.csl"
                className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-3.5 py-2 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
              >
                <Download className="h-3.5 w-3.5" /> ipb.csl (ID)
              </a>
              <a
                href="/csl/ipb-en.csl"
                download="ipb-en.csl"
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[12px] font-semibold text-slate-700 transition hover:bg-slate-50"
              >
                <Download className="h-3.5 w-3.5" /> ipb-en.csl (EN)
              </a>
            </div>
          </div>

          {/* Interactive Citation & Crossref Auto-Fill */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
            <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 md:flex-row md:items-center md:justify-between">
              <div>
                <h3 className="text-[15px] font-bold text-slate-900">
                  Generator Sitasi CSE 9th + Auto-Fill DOI Crossref
                </h3>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  Tempel DOI atau judul artikel ilmiah untuk mengisi form otomatis sesuai Suplemen 8 &amp; 9.
                </p>
              </div>
            </div>

            {/* Sleek Unified Search Bar */}
            <div className="mt-4 flex flex-col gap-2 rounded-xl border border-slate-200 bg-slate-50/70 p-1.5 transition focus-within:border-[#0B2545] focus-within:bg-white focus-within:ring-2 focus-within:ring-[#0B2545]/10 sm:flex-row sm:items-center">
              <div className="flex flex-1 items-center gap-2 px-2">
                <Search className="h-4 w-4 shrink-0 text-slate-400" />
                <input
                  type="text"
                  value={crQuery}
                  onChange={(e) => setCrQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      handleQuickCrossrefFill();
                    }
                  }}
                  placeholder="Paste DOI (mis. 10.1038/s41586-020-2649-2) atau ketik judul paper..."
                  className="w-full bg-transparent py-1.5 text-[13px] text-slate-800 placeholder:text-slate-400 focus:outline-none"
                />
              </div>
              <button
                type="button"
                onClick={handleQuickCrossrefFill}
                disabled={crLoading || !crQuery.trim()}
                className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-[12.5px] font-semibold text-white transition hover:bg-[#0B5D56] disabled:opacity-40"
              >
                {crLoading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Search className="h-3.5 w-3.5" />}
                Auto-Fill Crossref
              </button>
            </div>
            {crError && <p className="mt-2 text-[12px] font-medium text-rose-700">{crError}</p>}

            {/* Properly Labeled 2-Column Grid */}
            <div className="mt-5 grid grid-cols-1 gap-3.5 sm:grid-cols-6">
              <div className="sm:col-span-2">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Jenis Pustaka
                </label>
                <select
                  value={citeType}
                  onChange={(e) => setCiteType(e.target.value as ReferenceType)}
                  className={inputCls}
                >
                  <option value="book">Buku (Auto-Singkat Penerbit)</option>
                  <option value="journal">Artikel Jurnal</option>
                  <option value="proceeding">Prosiding Seminar</option>
                  <option value="thesis">Skripsi / Tesis</option>
                </select>
              </div>
              <div className="sm:col-span-3">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Penulis (Nama Belakang + Inisial)
                </label>
                <input
                  type="text"
                  value={authors}
                  onChange={(e) => setAuthors(e.target.value)}
                  placeholder="Contoh: Puspitawati H, Simanjuntak M"
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-1">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Tahun
                </label>
                <input
                  type="text"
                  value={year}
                  onChange={(e) => setYear(e.target.value)}
                  placeholder="2025"
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-6">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Judul Buku / Artikel
                </label>
                <input
                  type="text"
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-4">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  {citeType === 'book' ? 'Nama Penerbit (Otomatis Disingkat Suplemen 9)' : 'Nama Jurnal / Prosiding'}
                </label>
                <input
                  type="text"
                  value={source}
                  onChange={(e) => setSource(e.target.value)}
                  className={inputCls}
                />
              </div>
              <div className="sm:col-span-2">
                <label className="mb-1 block text-[12px] font-medium text-slate-600">
                  Kota (Kode Negara)
                </label>
                <input
                  type="text"
                  value={city}
                  onChange={(e) => setCity(e.target.value)}
                  placeholder="Bogor (ID)"
                  className={inputCls}
                />
              </div>
            </div>

            {/* Clean Output Preview Card */}
            <div className="mt-5 rounded-xl border border-slate-200/80 bg-slate-50/70 p-4">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/70 pb-3">
                <div className="flex flex-wrap items-center gap-3 text-[12px]">
                  <span className="text-slate-500">
                    Sitasi Teks:{' '}
                    <code className="rounded-md border border-slate-200 bg-white px-2 py-0.5 font-bold text-[#0B2545]">
                      {inTextId}
                    </code>
                  </span>
                  {citeType === 'book' && (
                    <span className="text-teal-800">
                      Singkatan Suplemen 9: <strong>{abbreviatePublisherSupplement9(source)}</strong>
                    </span>
                  )}
                </div>
                <button
                  type="button"
                  onClick={() => copyText('bib9', bib.plain)}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#0B2545] px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-[#133866]"
                >
                  {copiedKey === 'bib9' ? <Check className="h-3.5 w-3.5" /> : <Copy className="h-3.5 w-3.5" />}
                  {copiedKey === 'bib9' ? 'Tersalin!' : 'Salin Daftar Pustaka'}
                </button>
              </div>
              <p className="mt-3 font-ppta text-[15px] leading-relaxed text-slate-900">
                {bib.segments.map((seg, i) =>
                  seg.italic ? <em key={i}>{seg.text}</em> : <span key={i}>{seg.text}</span>,
                )}
              </p>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
            {/* Suplemen 7 Table */}
            <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-7">
              <h3 className="text-[15px] font-bold text-slate-900">
                Suplemen 7: Nama Pengarang Mancanegara
              </h3>
              <div className="mt-3.5 overflow-x-auto rounded-xl border border-slate-200/80 text-[12px]">
                <table className="w-full text-left">
                  <thead className="bg-slate-50 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                    <tr>
                      <th className="px-3.5 py-2.5">Asal / Aturan</th>
                      <th className="px-3.5 py-2.5">Daftar Pustaka</th>
                      <th className="px-3.5 py-2.5">Teks</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {SUPPLEMENT_7_AUTHOR_RULES.map((r, i) => (
                      <tr key={i}>
                        <td className="px-3.5 py-2.5">
                          <div className="font-semibold text-slate-900">{r.origin}</div>
                          <div className="mt-0.5 text-[11px] text-slate-500">{r.rule}</div>
                        </td>
                        <td className="px-3.5 py-2.5 font-mono text-[11.5px]">
                          <div className="text-slate-400">{r.original}</div>
                          <div className="font-semibold text-[#0B2545]">{r.bibliography}</div>
                        </td>
                        <td className="px-3.5 py-2.5 font-mono text-[11.5px] font-semibold text-teal-800">
                          {r.inText}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Suplemen 9 Searchable Publisher Abbreviations */}
            <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-5">
              <h3 className="text-[15px] font-bold text-slate-900">
                Suplemen 9: Kamus Singkatan Penerbit ({SUPPLEMENT_9_PUBLISHERS.length})
              </h3>
              <div className="relative mt-3.5">
                <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
                <input
                  type="text"
                  value={pubSearch}
                  onChange={(e) => setPubSearch(e.target.value)}
                  placeholder="Cari penerbit (Wiley, Elsevier, Press)..."
                  className="w-full rounded-xl border border-slate-200 bg-slate-50/70 py-2 pl-9 pr-3 text-[13px] focus:border-[#0B2545] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0B2545]/10"
                />
              </div>
              <div className="mt-3 max-h-[380px] overflow-y-auto rounded-xl border border-slate-200/80 text-[12px]">
                <table className="w-full text-left">
                  <thead className="sticky top-0 bg-slate-50 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                    <tr>
                      <th className="px-3.5 py-2">Nama Lengkap</th>
                      <th className="px-3.5 py-2">Singkatan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredPublishers.map((p, i) => (
                      <tr key={i}>
                        <td className="px-3.5 py-2 text-slate-700">{p.full}</td>
                        <td className="px-3.5 py-2 font-mono text-[11.5px] font-bold text-teal-800">
                          {p.abbr}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
