import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowUpRight,
  BookOpen,
  FileCheck2,
  FileSearch,
  GraduationCap,
  Headphones,
  Pause,
  Play,
  ShieldCheck,
  SkipForward,
  Table2,
  Volume2,
  Wand2,
  X,
} from 'lucide-react';
import { AbstractTableStudioView } from './components/AbstractTableStudioView';
import { AutoCheckerView } from './components/AutoCheckerView';
import { AutoFormatterView } from './components/AutoFormatterView';
import { PptaGuideView } from './components/PptaGuideView';
import { TemplateBuilderView } from './components/TemplateBuilderView';
import { TutorialAudioController, TutorialView } from './components/TutorialView';
import { TUTORIAL_CHAPTERS, TutorialTargetTab } from './data/tutorialChapters';

type ActiveTab = 'checker' | 'formatter' | 'template' | 'studio' | 'guide' | 'tutorial';

export interface SharedDocxFile {
  buffer: ArrayBuffer;
  fileName: string;
}

const TEMPLATE_STORAGE_KEY = 'ipb_auto_ppta_2026_state_v1';

interface NavItem {
  id: ActiveTab;
  label: string;
  shortLabel: string;
  group: 'Dokumen' | 'Penyusunan' | 'Referensi';
  title: string;
  subtitle: string;
  badge?: string;
  icon: React.ReactNode;
}

export const App: React.FC = () => {
  const [activeTab, setActiveTab] = useState<ActiveTab>('checker');
  const [sharedDocx, setSharedDocx] = useState<SharedDocxFile | null>(null);
  const [showQuickStart, setShowQuickStart] = useState<boolean>(true);

  // Persistent Global Tutorial Audio Player State (continues playing across tabs!)
  const audioRef = useRef<HTMLAudioElement>(null);
  const [chapterIndex, setChapterIndex] = useState<number>(0);
  const [isPlaying, setIsPlaying] = useState<boolean>(false);
  const [hasStartedAudio, setHasStartedAudio] = useState<boolean>(false);
  const [currentTime, setCurrentTime] = useState<number>(0);
  const [duration, setDuration] = useState<number>(0);
  const [playbackRate, setPlaybackRate] = useState<number>(1);
  const [autoNext, setAutoNext] = useState<boolean>(true);
  const [audioError, setAudioError] = useState<string | null>(null);

  const activeChapter = TUTORIAL_CHAPTERS[chapterIndex] || TUTORIAL_CHAPTERS[0];

  useEffect(() => {
    if (audioRef.current) {
      audioRef.current.playbackRate = playbackRate;
    }
  }, [playbackRate, chapterIndex]);

  const selectChapter = (idx: number, autoPlay = true) => {
    const safeIdx = Math.max(0, Math.min(TUTORIAL_CHAPTERS.length - 1, idx));
    setChapterIndex(safeIdx);
    setCurrentTime(0);
    setAudioError(null);
    setHasStartedAudio(true);
    setTimeout(() => {
      const el = audioRef.current;
      if (!el) return;
      el.currentTime = 0;
      el.playbackRate = playbackRate;
      if (autoPlay) {
        el.play()
          .then(() => setIsPlaying(true))
          .catch(() => {
            setIsPlaying(false);
            setAudioError('Klik Putar Narasi untuk memulai audio di browser.');
          });
      }
    }, 30);
  };

  const togglePlay = () => {
    const el = audioRef.current;
    if (!el) return;
    setAudioError(null);
    setHasStartedAudio(true);
    if (isPlaying) {
      el.pause();
      setIsPlaying(false);
    } else {
      el.playbackRate = playbackRate;
      el.play()
        .then(() => setIsPlaying(true))
        .catch(() => {
          setIsPlaying(false);
          setAudioError('Audio tidak dapat diputar otomatis. Pastikan file audio tersedia.');
        });
    }
  };

  const seekTo = (t: number) => {
    const el = audioRef.current;
    if (el) el.currentTime = t;
    setCurrentTime(t);
  };

  const nextChapter = () => {
    if (chapterIndex < TUTORIAL_CHAPTERS.length - 1) {
      selectChapter(chapterIndex + 1, true);
    }
  };

  const prevChapter = () => {
    if (chapterIndex > 0) {
      selectChapter(chapterIndex - 1, true);
    }
  };

  const closeMiniPlayer = () => {
    if (audioRef.current) audioRef.current.pause();
    setIsPlaying(false);
    setHasStartedAudio(false);
  };

  const audioController: TutorialAudioController = {
    chapterIndex,
    isPlaying,
    currentTime,
    duration,
    playbackRate,
    autoNext,
    audioError,
    selectChapter,
    togglePlay,
    seekTo,
    setPlaybackRate,
    setAutoNext,
    nextChapter,
    prevChapter,
  };

  const handleApplyAbstractToTemplate = (payload: {
    titleId?: string;
    titleEn?: string;
    abstractId?: string;
    keywordsId?: string;
    highlightsId?: string[];
    abstractEn?: string;
    keywordsEn?: string;
    highlightsEn?: string[];
  }) => {
    try {
      const existing = localStorage.getItem(TEMPLATE_STORAGE_KEY);
      const parsed = existing ? JSON.parse(existing) : {};
      localStorage.setItem(TEMPLATE_STORAGE_KEY, JSON.stringify({ ...parsed, ...payload }));
    } catch {
      // ignore storage errors
    }
  };

  const navItems: NavItem[] = [
    {
      id: 'checker',
      label: 'Auto-Checker',
      shortLabel: 'Checker',
      group: 'Dokumen',
      title: 'Audit Kepatuhan PPTA 2026',
      subtitle: 'Validasi 18 parameter margin, tipografi, EYD V, satuan SI & resolusi gambar.',
      badge: '18',
      icon: <FileSearch className="h-[17px] w-[17px]" />,
    },
    {
      id: 'formatter',
      label: 'Auto-Formatter',
      shortLabel: 'Formatter',
      group: 'Dokumen',
      title: 'Auto-Formatter Naskah',
      subtitle: 'Rapikan draft .docx atau teks mentah ke standar PPTA tanpa merusak tabel & gambar.',
      icon: <Wand2 className="h-[17px] w-[17px]" />,
    },
    {
      id: 'template',
      label: 'Template Builder',
      shortLabel: 'Template',
      group: 'Penyusunan',
      title: 'Template Generator PPTA 2026',
      subtitle: '16 templat resmi (Word .docx & LaTeX Overleaf) dengan Live TOC & Crossref DOI.',
      badge: '16',
      icon: <GraduationCap className="h-[17px] w-[17px]" />,
    },
    {
      id: 'studio',
      label: 'Abstrak & Tabel',
      shortLabel: 'Abstrak',
      group: 'Penyusunan',
      title: 'Studio Abstrak & Tabel',
      subtitle: 'Susun abstrak ≤200 kata (auto-translate ID↔EN) & tabel terbuka Suplemen 5.',
      icon: <Table2 className="h-[17px] w-[17px]" />,
    },
    {
      id: 'guide',
      label: 'Panduan & TKT',
      shortLabel: 'Panduan',
      group: 'Referensi',
      title: 'Suplemen 1–9 & Kalkulator TKT',
      subtitle: 'Referensi resmi PPTA 2026, uji satuan SI, cek 300 DPI & sitasi CSE.',
      icon: <BookOpen className="h-[17px] w-[17px]" />,
    },
    {
      id: 'tutorial',
      label: 'Tutorial Video',
      shortLabel: 'Tutorial',
      group: 'Referensi',
      title: 'Tutorial Video 1080p & Audio',
      subtitle: 'Panduan lengkap 6 bab (Video Full HD MP4 + Audio interaktif) untuk seluruh fitur IPB Auto PPTA.',
      badge: 'MP4',
      icon: <Headphones className="h-[17px] w-[17px]" />,
    },
  ];

  const currentNav = navItems.find((n) => n.id === activeTab) || navItems[0];
  const groups: NavItem['group'][] = ['Dokumen', 'Penyusunan', 'Referensi'];

  const handleJumpToFeature = (tab: TutorialTargetTab) => {
    setActiveTab(tab);
  };

  const displayDuration = duration > 0 ? duration : activeChapter.durationSec;
  const miniProgressPct =
    displayDuration > 0 ? Math.min(100, (currentTime / displayDuration) * 100) : 0;

  return (
    <div className="min-h-screen bg-[#F7F8FA] text-slate-900 lg:flex">
      {/* Persistent Hidden Audio Element */}
      <audio
        ref={audioRef}
        src={activeChapter.audioSrc}
        preload="metadata"
        onTimeUpdate={(e) => setCurrentTime(e.currentTarget.currentTime)}
        onLoadedMetadata={(e) => setDuration(e.currentTarget.duration)}
        onPlay={() => setIsPlaying(true)}
        onPause={() => setIsPlaying(false)}
        onEnded={() => {
          if (autoNext && chapterIndex < TUTORIAL_CHAPTERS.length - 1) {
            selectChapter(chapterIndex + 1, true);
          } else {
            setIsPlaying(false);
          }
        }}
        onError={() => {
          setIsPlaying(false);
          setAudioError('Gagal memuat file audio tutorial.');
        }}
      />

      {/* Desktop Left Sidebar */}
      <aside className="hidden lg:fixed lg:inset-y-0 lg:left-0 lg:z-30 lg:flex lg:w-[252px] lg:flex-col lg:border-r lg:border-slate-200/80 lg:bg-white">
        {/* Brand */}
        <div className="flex h-16 items-center gap-3 border-b border-slate-100 px-5">
          <img
            src="/ipb-logo.png"
            alt="Logo IPB"
            className="h-8 w-8 rounded-full object-contain ring-1 ring-slate-200"
          />
          <div className="min-w-0">
            <div className="flex items-center gap-1.5">
              <span className="text-[14px] font-extrabold tracking-tight text-[#0B2545]">
                IPB Auto PPTA
              </span>
              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-bold text-slate-600">
                2026
              </span>
            </div>
            <p className="truncate text-[11px] text-slate-400">Word &amp; Overleaf Studio</p>
          </div>
        </div>

        {/* Navigation Groups */}
        <nav className="flex-1 space-y-5 overflow-y-auto px-3 py-5">
          {groups.map((grp) => (
            <div key={grp}>
              <div className="px-3 pb-1.5 text-[10.5px] font-semibold uppercase tracking-wider text-slate-400">
                {grp}
              </div>
              <div className="space-y-0.5">
                {navItems
                  .filter((item) => item.group === grp)
                  .map((item) => {
                    const isActive = activeTab === item.id;
                    const showSyncDot = item.id === 'formatter' && Boolean(sharedDocx);
                    const showPlayingIcon = item.id === 'tutorial' && isPlaying;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => setActiveTab(item.id)}
                        className={`group flex w-full items-center justify-between rounded-xl px-3 py-2.5 text-[13px] font-medium transition-all ${
                          isActive
                            ? 'bg-[#0B2545] text-white shadow-xs'
                            : 'text-slate-600 hover:bg-slate-100/80 hover:text-slate-900'
                        }`}
                      >
                        <span className="flex items-center gap-2.5">
                          <span
                            className={
                              isActive
                                ? 'text-white'
                                : 'text-slate-400 transition-colors group-hover:text-slate-700'
                            }
                          >
                            {item.icon}
                          </span>
                          <span>{item.label}</span>
                        </span>
                        {showPlayingIcon ? (
                          <Volume2
                            className={`h-3.5 w-3.5 animate-pulse ${
                              isActive ? 'text-emerald-300' : 'text-teal-600'
                            }`}
                          />
                        ) : showSyncDot ? (
                          <span
                            className={`h-2 w-2 rounded-full ${
                              isActive ? 'bg-emerald-300' : 'bg-teal-500'
                            }`}
                            title="File .docx tersinkron"
                          />
                        ) : item.badge ? (
                          <span
                            className={`rounded-md px-1.5 py-0.5 text-[10.5px] font-semibold tabular-nums ${
                              isActive
                                ? 'bg-white/15 text-white'
                                : 'bg-slate-100 text-slate-500'
                            }`}
                          >
                            {item.badge}
                          </span>
                        ) : null}
                      </button>
                    );
                  })}
              </div>
            </div>
          ))}
        </nav>

        {/* Bottom Workspace Status */}
        <div className="space-y-2.5 border-t border-slate-100 p-3.5">
          {sharedDocx && (
            <div className="flex items-center justify-between gap-2 rounded-xl border border-teal-200/70 bg-teal-50/50 px-3 py-2">
              <div className="flex min-w-0 items-center gap-2">
                <FileCheck2 className="h-3.5 w-3.5 shrink-0 text-teal-700" />
                <div className="min-w-0">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-teal-700">
                    Draft Aktif
                  </div>
                  <div className="truncate text-[11.5px] font-semibold text-slate-800">
                    {sharedDocx.fileName}
                  </div>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setSharedDocx(null)}
                className="rounded-md p-1 text-slate-400 hover:bg-white hover:text-slate-700"
                title="Lepas file aktif"
              >
                <X className="h-3 w-3" />
              </button>
            </div>
          )}

          <div className="flex items-center justify-between px-2 py-1 text-[11px] text-slate-500">
            <span className="inline-flex items-center gap-1.5 font-medium">
              <ShieldCheck className="h-3.5 w-3.5 text-teal-600" />
              100% Lokal di Browser
            </span>
          </div>
        </div>
      </aside>

      {/* Main Column */}
      <div className="flex min-h-screen flex-1 flex-col lg:pl-[252px]">
        {/* Mobile Header & Single-Row Scrollable Tab Bar */}
        <header className="sticky top-0 z-30 border-b border-slate-200/80 bg-white/95 backdrop-blur-md lg:hidden">
          <div className="flex h-13 items-center justify-between px-4">
            <div className="flex items-center gap-2.5">
              <img
                src="/ipb-logo.png"
                alt="Logo IPB"
                className="h-7 w-7 rounded-full object-contain ring-1 ring-slate-200"
              />
              <span className="text-sm font-extrabold tracking-tight text-[#0B2545]">
                IPB Auto PPTA
              </span>
              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-bold text-slate-600">
                2026
              </span>
            </div>
            <button
              type="button"
              onClick={() => setActiveTab('tutorial')}
              className="inline-flex items-center gap-1 rounded-lg bg-slate-100 px-2.5 py-1 text-[11px] font-semibold text-slate-700"
            >
              <Headphones className="h-3.5 w-3.5 text-[#0F766E]" />
              Audio Guide
            </button>
          </div>
          <nav className="no-scrollbar flex gap-1 overflow-x-auto border-t border-slate-100 px-3 py-2">
            {navItems.map((item) => {
              const isActive = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveTab(item.id)}
                  className={`inline-flex shrink-0 items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                    isActive
                      ? 'bg-[#0B2545] text-white'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  {item.icon}
                  <span>{item.shortLabel}</span>
                </button>
              );
            })}
          </nav>
        </header>

        {/* Desktop Minimal Topbar */}
        <div className="sticky top-0 z-20 hidden h-16 items-center justify-between border-b border-slate-200/70 bg-white/85 px-8 backdrop-blur-md lg:flex">
          <div>
            <h1 className="text-[16px] font-bold tracking-tight text-slate-900">
              {currentNav.title}
            </h1>
            <p className="text-[12px] text-slate-500">{currentNav.subtitle}</p>
          </div>
          <div className="flex items-center gap-2.5">
            {sharedDocx && (
              <span className="inline-flex items-center gap-1.5 rounded-full border border-teal-200 bg-teal-50/70 px-3 py-1 text-[11.5px] font-semibold text-teal-800">
                <FileCheck2 className="h-3.5 w-3.5" />
                <span className="max-w-[200px] truncate">{sharedDocx.fileName}</span>
              </span>
            )}
            {activeTab !== 'tutorial' && (
              <button
                type="button"
                onClick={() => setActiveTab('tutorial')}
                className="inline-flex items-center gap-1.5 rounded-full border border-slate-200 bg-white px-3 py-1 text-[11.5px] font-semibold text-slate-700 transition hover:border-slate-300 hover:bg-slate-50"
              >
                <Headphones className="h-3.5 w-3.5 text-[#0F766E]" />
                Tutorial Video &amp; Audio
              </button>
            )}
          </div>
        </div>

        {/* Workspace Content */}
        <main className="mx-auto w-full max-w-[1280px] flex-1 px-4 py-5 sm:px-6 lg:px-8 lg:py-7">
          {showQuickStart && activeTab === 'checker' && !sharedDocx && (
            <div className="mb-6 rounded-2xl border border-slate-200/80 bg-white p-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
              <div className="flex items-center justify-between gap-2 pb-3">
                <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                  Pilih Jalur Kerja Cepat
                </span>
                <button
                  type="button"
                  onClick={() => setShowQuickStart(false)}
                  className="rounded-lg p-1 text-slate-400 transition hover:bg-slate-100 hover:text-slate-600"
                  title="Tutup panduan cepat"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
              <div className="grid grid-cols-1 gap-2.5 md:grid-cols-3">
                <button
                  type="button"
                  onClick={() => setActiveTab('template')}
                  className="group flex items-center justify-between rounded-xl border border-slate-200/75 bg-slate-50/50 px-4 py-3 text-left transition hover:border-[#0B2545]/30 hover:bg-white hover:shadow-xs"
                >
                  <div>
                    <div className="text-[13px] font-semibold text-slate-900">
                      Mulai dari Nol (16 Templat)
                    </div>
                    <div className="mt-0.5 text-[11.5px] text-slate-500">
                      Skripsi, Kolo, Semhas &amp; Prototipe → Word/LaTeX
                    </div>
                  </div>
                  <ArrowUpRight className="h-4 w-4 shrink-0 text-slate-400 transition group-hover:translate-x-0.5 group-hover:-translate-y-0.5 group-hover:text-[#0B2545]" />
                </button>

                <button
                  type="button"
                  onClick={() => setShowQuickStart(false)}
                  className="group flex items-center justify-between rounded-xl border border-[#0B2545]/20 bg-[#0B2545]/[0.03] px-4 py-3 text-left transition hover:border-[#0B2545]/40 hover:bg-white hover:shadow-xs"
                >
                  <div>
                    <div className="text-[13px] font-semibold text-[#0B2545]">
                      Cek Draft .docx (18 Parameter)
                    </div>
                    <div className="mt-0.5 text-[11.5px] text-slate-500">
                      Audit EYD V, satuan SI, 300 DPI + 1-klik Auto-Fix
                    </div>
                  </div>
                  <ArrowUpRight className="h-4 w-4 shrink-0 text-[#0B2545] transition group-hover:translate-x-0.5 group-hover:-translate-y-0.5" />
                </button>

                <button
                  type="button"
                  onClick={() => setActiveTab('tutorial')}
                  className="group flex items-center justify-between rounded-xl border border-slate-200/75 bg-slate-50/50 px-4 py-3 text-left transition hover:border-[#0B2545]/30 hover:bg-white hover:shadow-xs"
                >
                  <div>
                    <div className="text-[13px] font-semibold text-slate-900">
                      Tonton Tutorial Video &amp; Audio
                    </div>
                    <div className="mt-0.5 text-[11.5px] text-slate-500">
                      Video 1080p + panduan suara 6 bab seluruh fitur
                    </div>
                  </div>
                  <Headphones className="h-4 w-4 shrink-0 text-[#0F766E] transition group-hover:scale-105" />
                </button>
              </div>
            </div>
          )}

          <div key={activeTab} className="animate-view-in">
            {activeTab === 'checker' && (
              <AutoCheckerView
                sharedDocx={sharedDocx}
                onSharedDocxChange={setSharedDocx}
                onGoToFormatter={() => setActiveTab('formatter')}
              />
            )}
            {activeTab === 'formatter' && (
              <AutoFormatterView sharedDocx={sharedDocx} onSharedDocxChange={setSharedDocx} />
            )}
            {activeTab === 'template' && <TemplateBuilderView />}
            {activeTab === 'studio' && (
              <AbstractTableStudioView onApplyAbstractToTemplate={handleApplyAbstractToTemplate} />
            )}
            {activeTab === 'guide' && <PptaGuideView />}
            {activeTab === 'tutorial' && (
              <TutorialView audio={audioController} onJumpToFeature={handleJumpToFeature} />
            )}
          </div>
        </main>

        {/* Minimal Footer */}
        <footer className="border-t border-slate-200/70 bg-white/70 px-6 py-4 lg:px-8">
          <div className="mx-auto flex max-w-[1280px] flex-col items-center justify-between gap-1.5 text-[11.5px] text-slate-400 sm:flex-row">
            <span>IPB Auto PPTA — Standar Suplemen 1–9 PPTA IPB University 2026</span>
            <span>Watermark digital resmi: ipb.link/pengesahan-tugasakhir</span>
          </div>
        </footer>
      </div>

      {/* Mini Floating Audio Player when practicing on another tab */}
      {hasStartedAudio && activeTab !== 'tutorial' && (
        <div className="fixed bottom-4 right-4 z-40 w-[330px] overflow-hidden rounded-2xl border border-slate-200 bg-white/95 shadow-lg backdrop-blur-md">
          <div className="h-1 w-full bg-slate-100">
            <div
              className="h-full bg-[#0F766E] transition-all duration-150"
              style={{ width: `${miniProgressPct}%` }}
            />
          </div>
          <div className="flex items-center gap-3 p-3">
            <button
              type="button"
              onClick={togglePlay}
              className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-[#0B2545] text-white transition hover:bg-[#133866]"
              title={isPlaying ? 'Jeda' : 'Putar'}
            >
              {isPlaying ? <Pause className="h-4 w-4" /> : <Play className="h-4 w-4" />}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('tutorial')}
              className="min-w-0 flex-1 text-left"
              title="Kembali ke halaman Tutorial Audio"
            >
              <div className="text-[10.5px] font-semibold uppercase tracking-wider text-teal-700">
                Audio Bab {activeChapter.number}
              </div>
              <div className="truncate text-[12.5px] font-semibold text-slate-900">
                {activeChapter.title}
              </div>
            </button>
            <button
              type="button"
              onClick={nextChapter}
              disabled={chapterIndex === TUTORIAL_CHAPTERS.length - 1}
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 disabled:opacity-30"
              title="Bab selanjutnya"
            >
              <SkipForward className="h-4 w-4" />
            </button>
            <button
              type="button"
              onClick={closeMiniPlayer}
              className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              title="Tutup player"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
