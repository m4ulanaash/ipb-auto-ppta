import type React from 'react';
import { useEffect, useRef, useState } from 'react';
import {
  AlignJustify,
  ArrowRight,
  BookOpen,
  FileCheck2,
  FileText,
  GraduationCap,
  Image as ImageIcon,
  Quote,
  Ruler,
  Table2,
  Type,
} from 'lucide-react';

export type WelcomeTargetTab = 'workbench' | 'template' | 'studio' | 'guide';

interface WelcomeViewProps {
  onEnterApp: (tab: WelcomeTargetTab) => void;
}

export const WelcomeView: React.FC<WelcomeViewProps> = ({ onEnterApp }) => {
  const stageRef = useRef<HTMLElement>(null);
  const [sweepKey, setSweepKey] = useState<number>(0);

  // Smooth, zero-rerender pointer parallax on desktop devices with fine pointer
  useEffect(() => {
    const el = stageRef.current;
    if (!el) return;

    const prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    const isFinePointer = window.matchMedia('(pointer: fine)').matches;
    if (prefersReduced || !isFinePointer) return;

    let targetX = 0;
    let targetY = 0;
    let currentX = 0;
    let currentY = 0;
    let rafId = 0;

    const tick = () => {
      currentX += (targetX - currentX) * 0.09;
      currentY += (targetY - currentY) * 0.09;
      el.style.setProperty('--mx', currentX.toFixed(4));
      el.style.setProperty('--my', currentY.toFixed(4));

      if (Math.abs(targetX - currentX) > 0.001 || Math.abs(targetY - currentY) > 0.001) {
        rafId = window.requestAnimationFrame(tick);
      } else {
        rafId = 0;
      }
    };

    const handleMove = (evt: PointerEvent) => {
      const rect = el.getBoundingClientRect();
      if (rect.width === 0 || rect.height === 0) return;
      const nx = (evt.clientX - rect.left) / rect.width;
      const ny = (evt.clientY - rect.top) / rect.height;
      targetX = (nx - 0.5) * 2;
      targetY = (ny - 0.5) * 2;
      el.style.setProperty('--px', `${(nx * 100).toFixed(1)}%`);
      el.style.setProperty('--py', `${(ny * 100).toFixed(1)}%`);
      if (!rafId) {
        rafId = window.requestAnimationFrame(tick);
      }
    };

    const handleLeave = () => {
      targetX = 0;
      targetY = 0;
      if (!rafId) {
        rafId = window.requestAnimationFrame(tick);
      }
    };

    el.addEventListener('pointermove', handleMove, { passive: true });
    el.addEventListener('pointerleave', handleLeave);

    return () => {
      el.removeEventListener('pointermove', handleMove);
      el.removeEventListener('pointerleave', handleLeave);
      if (rafId) window.cancelAnimationFrame(rafId);
    };
  }, []);

  const iconTileBase =
    'pointer-events-auto flex items-center justify-center rounded-2xl border border-[#1b1e23]/10 bg-white shadow-[0_14px_30px_-10px_rgba(11,37,69,0.18)] transition duration-300 ease-out hover:scale-110 hover:rotate-0 hover:border-[#0f766e]/40 hover:shadow-[0_18px_36px_-10px_rgba(11,37,69,0.24)]';

  const pillTileBase =
    'pointer-events-auto flex items-center gap-2 rounded-2xl border bg-white shadow-[0_14px_30px_-10px_rgba(11,37,69,0.18)] transition duration-300 ease-out hover:scale-110 hover:rotate-0 hover:shadow-[0_18px_36px_-10px_rgba(11,37,69,0.24)]';

  return (
    <div className="flex h-[100dvh] flex-col overflow-hidden bg-[#f7faff] text-[#1b1e23]">
      {/* Clean Top Navigation Bar (No Login / Signup) */}
      <header className="relative z-20 shrink-0 border-b border-[#1b1e23]/[0.08] bg-white/95 backdrop-blur-sm">
        <div className="mx-auto flex h-14 max-w-6xl items-center justify-between gap-3 px-4 sm:h-15 sm:px-6 lg:px-8">
          <div className="flex items-center gap-2.5">
            <img
              src="/ipb-logo.png"
              alt="Logo IPB"
              className="h-7 w-7 shrink-0 object-contain"
            />
            <span className="text-[14.5px] font-semibold tracking-[-0.015em] text-[#1b1e23] sm:text-[15px]">
              PPTA Pilot
            </span>
          </div>

          <nav className="hidden items-center gap-1 md:flex" aria-label="Menu utama">
            {(
              [
                ['workbench', 'Periksa & Rapikan'],
                ['template', 'Buat Baru'],
                ['studio', 'Alat Bantu'],
                ['guide', 'Panduan & Tutorial'],
              ] as const
            ).map(([tab, label]) => (
              <button
                key={tab}
                type="button"
                onClick={() => onEnterApp(tab)}
                className="rounded-lg px-3 py-2 text-[13px] font-medium text-[#4c5056] transition hover:bg-[#ebf0f7]/80 hover:text-[#1b1e23] lg:px-3.5 lg:text-[13.5px]"
              >
                {label}
              </button>
            ))}
          </nav>

          <button
            type="button"
            onClick={() => onEnterApp('workbench')}
            className="ts-button px-3.5 py-1.5 text-[12.5px] sm:px-4 sm:py-2 sm:text-[13px]"
          >
            Mulai Sekarang
          </button>
        </div>
      </header>

      {/* Single-Screen Non-Scroll Centered Hero Stage */}
      <main
        ref={stageRef}
        className="relative flex min-h-0 flex-1 flex-col items-center justify-center overflow-hidden px-4 sm:px-6 lg:px-8"
      >
        {/* Subtle Drafting Paper Dot Grid & Pointer Sheen */}
        <div
          aria-hidden="true"
          className="welcome-drafting-grid pointer-events-none absolute inset-0"
        />
        <div
          aria-hidden="true"
          className="welcome-pointer-sheen pointer-events-none absolute inset-0 hidden md:block"
        />

        {/* Tablet & Desktop 10-Sticker Perimeter Constellation (md+) */}
        <div className="pointer-events-none absolute inset-0 z-10 mx-auto hidden max-w-[1380px] md:block">
          {/* 1. Top-Left Outer: Naskah Word */}
          <div
            className="welcome-parallax absolute top-[12%] left-[5%] lg:left-[8%]"
            style={{ ['--depth' as string]: '15' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.18s' }}>
              <div className="welcome-float-a">
                <div
                  title="Naskah Word (.docx)"
                  className={`${iconTileBase} -rotate-12 p-3.5 lg:p-4`}
                >
                  <FileText className="h-7 w-7 text-[#0b2545] lg:h-9 lg:w-9" strokeWidth={1.75} />
                </div>
              </div>
            </div>
          </div>

          {/* 2. Top-Left Inner: Kertas A4 & Margin */}
          <div
            className="welcome-parallax absolute top-[9%] left-[23%] lg:left-[26%]"
            style={{ ['--depth' as string]: '22' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.26s' }}>
              <div className="welcome-float-b">
                <div
                  title="Kertas A4 & Margin 4-3-3-3 cm"
                  className={`${pillTileBase} rotate-6 border-[#1b1e23]/10 px-3.5 py-2.5 text-[13.5px] font-bold text-[#0b2545] hover:border-[#0f766e]/40 lg:px-4 lg:py-3 lg:text-[15px]`}
                >
                  <Ruler className="h-4.5 w-4.5 text-[#0f766e] lg:h-5 lg:w-5" strokeWidth={1.85} />
                  <span>A4</span>
                </div>
              </div>
            </div>
          </div>

          {/* 3. Top-Right Inner: Times New Roman 12 pt */}
          <div
            className="welcome-parallax absolute top-[9%] right-[23%] lg:right-[26%]"
            style={{ ['--depth' as string]: '20' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.30s' }}>
              <div className="welcome-float-c">
                <div
                  title="Times New Roman 12 pt"
                  className={`${pillTileBase} -rotate-6 border-[#1b1e23]/10 px-3.5 py-2.5 font-ppta text-[14.5px] font-bold text-[#0b2545] hover:border-[#0f766e]/40 lg:px-4 lg:py-3 lg:text-[16px]`}
                >
                  <Type className="h-4.5 w-4.5 text-[#0b2545]/80 lg:h-5 lg:w-5" strokeWidth={1.85} />
                  <span>12 pt</span>
                </div>
              </div>
            </div>
          </div>

          {/* 4. Top-Right Outer: Tugas Akhir IPB */}
          <div
            className="welcome-parallax absolute top-[12%] right-[5%] lg:right-[8%]"
            style={{ ['--depth' as string]: '16' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.22s' }}>
              <div className="welcome-float-b">
                <div
                  title="Skripsi, Tesis, & Disertasi IPB"
                  className={`${iconTileBase} rotate-12 p-3.5 lg:p-4`}
                >
                  <GraduationCap
                    className="h-7 w-7 text-[#0b2545] lg:h-9 lg:w-9"
                    strokeWidth={1.75}
                  />
                </div>
              </div>
            </div>
          </div>

          {/* 5. Mid-Left Flank: Skor Kepatuhan 100% */}
          <div
            className="welcome-parallax absolute top-[48%] left-[3%] -translate-y-1/2 lg:left-[6.5%]"
            style={{ ['--depth' as string]: '24' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.34s' }}>
              <div className="welcome-float-c">
                <div
                  title="Skor Kepatuhan PPTA 100%"
                  className={`${pillTileBase} rotate-6 border-[#0f766e]/25 px-3.5 py-2.5 text-[13.5px] font-bold text-[#0f766e] hover:border-[#0f766e]/50 hover:bg-teal-50/40 lg:px-4.5 lg:py-3 lg:text-[15.5px]`}
                >
                  <FileCheck2 className="h-5 w-5 lg:h-5.5 lg:w-5.5" strokeWidth={2} />
                  <span>100%</span>
                </div>
              </div>
            </div>
          </div>

          {/* 6. Mid-Right Flank: Sitasi CSE et al. */}
          <div
            className="welcome-parallax absolute top-[48%] right-[3%] -translate-y-1/2 lg:right-[6.5%]"
            style={{ ['--depth' as string]: '23' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.38s' }}>
              <div className="welcome-float-a">
                <div
                  title="Sitasi CSE 9th & Cetak Miring et al."
                  className={`${pillTileBase} -rotate-6 border-[#1b1e23]/10 px-3.5 py-2.5 font-ppta text-[15px] font-bold italic text-[#0b2545] hover:border-[#0f766e]/40 lg:px-4.5 lg:py-3 lg:text-[17px]`}
                >
                  <Quote className="h-4.5 w-4.5 not-italic text-[#0f766e] lg:h-5 lg:w-5" />
                  <span>et al.</span>
                </div>
              </div>
            </div>
          </div>

          {/* 7. Bottom-Left Outer: Pedoman PPTA 2026 */}
          <div
            className="welcome-parallax absolute bottom-[14%] left-[6%] lg:left-[10%]"
            style={{ ['--depth' as string]: '14' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.42s' }}>
              <div className="welcome-float-b">
                <div
                  title="Pedoman Penyajian Tugas Akhir 2026"
                  className={`${iconTileBase} -rotate-8 p-3.5 lg:p-4`}
                >
                  <BookOpen
                    className="h-7 w-7 text-[#0b2545]/90 lg:h-8.5 lg:w-8.5"
                    strokeWidth={1.75}
                  />
                </div>
              </div>
            </div>
          </div>

          {/* 8. Bottom-Left Inner: Paragraf Justify & Indentasi */}
          <div
            className="welcome-parallax absolute bottom-[10%] left-[25%] lg:left-[29%]"
            style={{ ['--depth' as string]: '17' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.48s' }}>
              <div className="welcome-float-a">
                <div
                  title="Paragraf Rata Kanan-Kiri & Indentasi 1 cm"
                  className={`${iconTileBase} rotate-10 p-3 lg:p-3.5`}
                >
                  <AlignJustify
                    className="h-6.5 w-6.5 text-[#0b2545]/85 lg:h-8 lg:w-8"
                    strokeWidth={1.75}
                  />
                </div>
              </div>
            </div>
          </div>

          {/* 9. Bottom-Right Inner: Resolusi Gambar >= 300 DPI */}
          <div
            className="welcome-parallax absolute right-[25%] bottom-[10%] lg:right-[29%]"
            style={{ ['--depth' as string]: '18' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.50s' }}>
              <div className="welcome-float-c">
                <div
                  title="Pemeriksa Resolusi Gambar >= 300 DPI"
                  className={`${iconTileBase} -rotate-10 p-3 lg:p-3.5`}
                >
                  <ImageIcon
                    className="h-6.5 w-6.5 text-[#0f766e] lg:h-8 lg:w-8"
                    strokeWidth={1.75}
                  />
                </div>
              </div>
            </div>
          </div>

          {/* 10. Bottom-Right Outer: Tabel 3 Garis Horizontal */}
          <div
            className="welcome-parallax absolute right-[6%] bottom-[14%] lg:right-[10%]"
            style={{ ['--depth' as string]: '13' }}
          >
            <div className="welcome-sticker-pop" style={{ animationDelay: '0.46s' }}>
              <div className="welcome-float-b">
                <div
                  title="Tabel 3 Garis Horizontal PPTA"
                  className={`${iconTileBase} rotate-8 p-3.5 lg:p-4`}
                >
                  <Table2 className="h-7 w-7 text-[#0f766e] lg:h-8.5 lg:w-8.5" strokeWidth={1.75} />
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Centered Hero Composition */}
        <div className="relative z-10 mx-auto flex w-full max-w-3xl flex-col items-center py-4 text-center md:-mt-2">
          {/* Mobile Top 3-Sticker Arc (< md) */}
          <div
            aria-hidden="true"
            className="mb-8 flex w-full max-w-[340px] items-center justify-between px-1 md:hidden"
          >
            <div className="welcome-sticker-pop translate-y-2" style={{ animationDelay: '0.20s' }}>
              <div className="welcome-float-a">
                <div className="flex -rotate-12 items-center justify-center rounded-2xl border border-[#1b1e23]/10 bg-white p-3 shadow-[0_10px_24px_-8px_rgba(11,37,69,0.18)]">
                  <FileText className="h-6 w-6 text-[#0b2545]" strokeWidth={1.75} />
                </div>
              </div>
            </div>
            <div className="welcome-sticker-pop -translate-y-2" style={{ animationDelay: '0.28s' }}>
              <div className="welcome-float-c">
                <div className="flex rotate-3 items-center gap-1.5 rounded-2xl border border-[#1b1e23]/10 bg-white px-3 py-2 text-[12.5px] font-bold text-[#0b2545] shadow-[0_10px_24px_-8px_rgba(11,37,69,0.16)]">
                  <Ruler className="h-4 w-4 text-[#0f766e]" strokeWidth={1.85} />
                  <span>A4</span>
                </div>
              </div>
            </div>
            <div className="welcome-sticker-pop translate-y-2" style={{ animationDelay: '0.34s' }}>
              <div className="welcome-float-b">
                <div className="flex rotate-12 items-center justify-center rounded-2xl border border-[#1b1e23]/10 bg-white p-3 shadow-[0_10px_24px_-8px_rgba(11,37,69,0.18)]">
                  <GraduationCap className="h-6 w-6 text-[#0b2545]" strokeWidth={1.75} />
                </div>
              </div>
            </div>
          </div>

          {/* Signature Word-Cursor Sweep Highlight Headline */}
          <h1 className="mx-auto max-w-full text-[24px] font-bold leading-[1.16] tracking-[-0.03em] text-[#1b1e23] min-[360px]:text-[28px] min-[390px]:text-[31px] sm:max-w-xl sm:text-[44px] md:max-w-[540px] md:text-[46px] lg:max-w-3xl lg:text-[56px]">
            <span className="welcome-enter block" style={{ animationDelay: '0.04s' }}>
              Format tugas akhir IPB
            </span>

            <span
              className="welcome-enter mt-7 block sm:mt-6"
              style={{ animationDelay: '0.16s' }}
            >
              <button
                type="button"
                key={sweepKey}
                onClick={() => setSweepKey((k) => k + 1)}
                title="Klik untuk memutar ulang animasi"
                className="relative inline-block cursor-pointer select-none border-0 bg-transparent px-2.5 py-0.5 text-[#0b2545] sm:px-3"
              >
                {/* Animated selection highlight fill sweeping left -> right */}
                <span
                  aria-hidden="true"
                  className="welcome-highlight-fill pointer-events-none absolute inset-0 rounded-[4px] bg-[#0b2545]/[0.09]"
                />

                {/* Temporary Word red-squiggle underline cleared as caret sweeps past */}
                <span
                  aria-hidden="true"
                  className="welcome-squiggle-line pointer-events-none absolute right-2.5 bottom-0 left-2.5 h-[5px] sm:right-3 sm:left-3"
                />

                <span className="relative z-10 whitespace-nowrap">rapi sesuai PPTA 2026</span>

                {/* Sliding Word Caret + Auto PPTA Flag */}
                <span
                  aria-hidden="true"
                  className="welcome-caret-track pointer-events-none absolute top-0 bottom-0 z-20"
                >
                  <span className="welcome-caret-bar absolute top-0 bottom-0 -left-[1.5px] w-[2.5px] bg-[#0f766e]" />
                  <span className="absolute -top-5 -right-0.5 whitespace-nowrap rounded-t-md rounded-br-md bg-[#0f766e] px-1.5 py-0.5 font-sans text-[9.5px] font-semibold leading-tight tracking-normal text-white shadow-xs sm:px-2 sm:text-[10px]">
                    Auto PPTA
                  </span>
                </span>
              </button>
            </span>
          </h1>

          {/* Dual Action CTAs (Responsive Stacked on Mobile, Inline on Tablet+) */}
          <div
            className="welcome-enter mt-7 flex w-full max-w-[300px] flex-col items-stretch justify-center gap-2.5 sm:mt-8 sm:max-w-none sm:flex-row sm:items-center sm:gap-3"
            style={{ animationDelay: '0.52s' }}
          >
            <button
              type="button"
              onClick={() => onEnterApp('workbench')}
              className="ts-button px-5 py-2.5 text-[14px] sm:px-6"
            >
              Periksa Naskah
              <ArrowRight className="h-4 w-4" />
            </button>
            <button
              type="button"
              onClick={() => onEnterApp('template')}
              className="inline-flex items-center justify-center gap-2 rounded-xl border border-[#1b1e23]/15 bg-white px-5 py-2.5 text-[14px] font-semibold text-[#1b1e23] transition hover:border-[#1b1e23]/30 hover:bg-[#ebf0f7]/50 sm:px-6"
            >
              Buat Naskah Baru
            </button>
          </div>

          {/* Mobile Bottom 3-Sticker Arc (< md) */}
          <div
            aria-hidden="true"
            className="mt-8 flex w-full max-w-[340px] items-center justify-between px-1 md:hidden"
          >
            <div className="welcome-sticker-pop -translate-y-1.5" style={{ animationDelay: '0.42s' }}>
              <div className="welcome-float-c">
                <div className="flex rotate-6 items-center gap-1.5 rounded-2xl border border-[#0f766e]/25 bg-white px-3 py-2 text-[12.5px] font-bold text-[#0f766e] shadow-[0_10px_24px_-8px_rgba(15,118,110,0.18)]">
                  <FileCheck2 className="h-4 w-4" />
                  <span>100%</span>
                </div>
              </div>
            </div>
            <div className="welcome-sticker-pop translate-y-2.5" style={{ animationDelay: '0.48s' }}>
              <div className="welcome-float-b">
                <div className="flex -rotate-6 items-center justify-center rounded-2xl border border-[#1b1e23]/10 bg-white p-2.5 shadow-[0_10px_24px_-8px_rgba(11,37,69,0.16)]">
                  <Table2 className="h-5.5 w-5.5 text-[#0f766e]" strokeWidth={1.75} />
                </div>
              </div>
            </div>
            <div className="welcome-sticker-pop -translate-y-1.5" style={{ animationDelay: '0.54s' }}>
              <div className="welcome-float-a">
                <div className="flex -rotate-6 items-center gap-1.5 rounded-2xl border border-[#1b1e23]/10 bg-white px-3 py-2 font-ppta text-[13.5px] font-bold italic text-[#0b2545] shadow-[0_10px_24px_-8px_rgba(11,37,69,0.16)]">
                  <Quote className="h-3.5 w-3.5 not-italic text-[#0f766e]" />
                  <span>et al.</span>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Mobile Quick Links Footer (gives 1-tap access to Alat Bantu & Panduan on small screens) */}
        <div
          className="welcome-enter absolute right-0 bottom-3 left-0 z-10 flex flex-col items-center gap-1.5 px-4 text-center md:bottom-4"
          style={{ animationDelay: '0.62s' }}
        >
          <div className="flex items-center justify-center gap-4 text-[12.5px] font-medium text-[#4c5056] md:hidden">
            <button
              type="button"
              onClick={() => onEnterApp('studio')}
              className="rounded-lg px-2 py-1 transition hover:bg-white hover:text-[#0b2545]"
            >
              Alat Bantu
            </button>
            <span aria-hidden="true" className="text-[#1b1e23]/20">
              ·
            </span>
            <button
              type="button"
              onClick={() => onEnterApp('guide')}
              className="rounded-lg px-2 py-1 transition hover:bg-white hover:text-[#0b2545]"
            >
              Panduan & Tutorial
            </button>
          </div>
          <p className="text-[11px] leading-snug text-[#4c5056]/75">
            Alat bantu independen (bukan produk resmi IPB University) · Berkas diproses lokal di perangkat.
          </p>
        </div>
      </main>
    </div>
  );
};
