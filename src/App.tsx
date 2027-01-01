import type React from 'react';
import { Suspense, lazy, useEffect, useRef, useState } from 'react';
import {
  BookOpen,
  FileCheck2,
  FileSearch,
  GraduationCap,
  Loader2,
  PanelLeftClose,
  PanelLeftOpen,
  Pause,
  Play,
  ShieldCheck,
  SkipForward,
  Volume2,
  Wrench,
  X,
} from 'lucide-react';
import type { GuideTopicId } from './components/PptaGuideView';
import type { ToolHubId } from './components/ToolsHubView';
import type { TutorialAudioController } from './components/TutorialView';
import { ErrorBoundary } from './components/ErrorBoundary';
import { type WelcomeTargetTab, WelcomeView } from './components/WelcomeView';
import { TUTORIAL_CHAPTERS, type TutorialTargetTab } from './data/tutorialChapters';

const DocumentWorkbenchView = lazy(() =>
  import('./components/DocumentWorkbenchView').then((m) => ({
    default: m.DocumentWorkbenchView,
  })),
);
const TemplateBuilderView = lazy(() =>
  import('./components/TemplateBuilderView').then((m) => ({
    default: m.TemplateBuilderView,
  })),
);
const ToolsHubView = lazy(() =>
  import('./components/ToolsHubView').then((m) => ({
    default: m.ToolsHubView,
  })),
);
const GuideHubView = lazy(() =>
  import('./components/GuideHubView').then((m) => ({
    default: m.GuideHubView,
  })),
);

type ActiveTab = 'workbench' | 'template' | 'studio' | 'guide';

export interface SharedDocxFile {
  buffer: ArrayBuffer;
  fileName: string;
}

const TEMPLATE_STORAGE_KEY = 'ipb_auto_ppta_2026_clean_draft_v2';

interface NavItem {
  id: ActiveTab;
  label: string;
  shortLabel: string;
  title: string;
  icon: React.ReactNode;
}

const TAB_TO_HASH: Record<ActiveTab, string> = {
  workbench: '#/periksa',
  template: '#/buat-baru',
  studio: '#/alat-bantu',
  guide: '#/panduan',
};

function parseRouteFromHash(hash: string): { showWelcome: boolean; activeTab: ActiveTab } {
  const clean = hash.trim().toLowerCase();
  if (clean === '#/periksa' || clean === '#/workbench') {
    return { showWelcome: false, activeTab: 'workbench' };
  }
  if (clean === '#/buat-baru' || clean === '#/template') {
    return { showWelcome: false, activeTab: 'template' };
  }
  if (clean === '#/alat-bantu' || clean === '#/studio') {
    return { showWelcome: false, activeTab: 'studio' };
  }
  if (clean === '#/panduan' || clean === '#/guide') {
    return { showWelcome: false, activeTab: 'guide' };
  }
  return { showWelcome: true, activeTab: 'workbench' };
}

export const App: React.FC = () => {
  const initialRoute =
    typeof window !== 'undefined'
      ? parseRouteFromHash(window.location.hash)
      : { showWelcome: true, activeTab: 'workbench' as ActiveTab };
  const [showWelcome, setShowWelcome] = useState<boolean>(initialRoute.showWelcome);
  const [activeTab, setActiveTab] = useState<ActiveTab>(initialRoute.activeTab);
  const [guideDefaultSubView, setGuideDefaultSubView] = useState<'guide' | 'tutorial'>('guide');
  const [guideDefaultTopic, setGuideDefaultTopic] = useState<GuideTopicId>('format');
  const [defaultTool, setDefaultTool] = useState<ToolHubId>('abstract');
  const [sharedDocx, setSharedDocx] = useState<SharedDocxFile | null>(null);
  const [sidebarOpen, setSidebarOpen] = useState<boolean>(true);
  const [workbenchMounted, setWorkbenchMounted] = useState<boolean>(
    !initialRoute.showWelcome && initialRoute.activeTab === 'workbench',
  );
  const [privacyOpen, setPrivacyOpen] = useState<boolean>(false);

  useEffect(() => {
    if (!privacyOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setPrivacyOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [privacyOpen]);

  useEffect(() => {
    if (!showWelcome && activeTab === 'workbench' && !workbenchMounted) {
      setWorkbenchMounted(true);
    }
  }, [showWelcome, activeTab, workbenchMounted]);

  // Sync URL hash routing + browser Back/Forward and strip any leftover #_bookmark... hash from docx-preview
  useEffect(() => {
    const baseUrl = `${window.location.pathname}${window.location.search}`;
    const isDocxBookmarkHash = /^#_?(bookmark|toc|ole_link|hlk)/i.test(window.location.hash);
    const parsed = isDocxBookmarkHash
      ? { showWelcome: true, activeTab: 'workbench' as ActiveTab }
      : parseRouteFromHash(window.location.hash);
    const targetUrl = parsed.showWelcome ? baseUrl : `${baseUrl}${TAB_TO_HASH[parsed.activeTab]}`;

    if (isDocxBookmarkHash || !window.history.state || typeof window.history.state.showWelcome !== 'boolean') {
      window.history.replaceState(parsed, '', targetUrl);
    }

    const syncFromBrowser = (evt?: PopStateEvent) => {
      if (window.location.hash && /^#_?(bookmark|toc|ole_link|hlk)/i.test(window.location.hash)) {
        return;
      }
      const st = evt?.state as { showWelcome?: boolean; activeTab?: ActiveTab } | null | undefined;
      if (st && typeof st.showWelcome === 'boolean') {
        setShowWelcome(st.showWelcome);
        if (st.activeTab) setActiveTab(st.activeTab);
      } else {
        const next = parseRouteFromHash(window.location.hash);
        setShowWelcome(next.showWelcome);
        setActiveTab(next.activeTab);
      }
    };

    const onHashChange = () => syncFromBrowser();
    window.addEventListener('popstate', syncFromBrowser);
    window.addEventListener('hashchange', onHashChange);
    return () => {
      window.removeEventListener('popstate', syncFromBrowser);
      window.removeEventListener('hashchange', onHashChange);
    };
  }, []);

  const navigateApp = (nextShowWelcome: boolean, nextTab?: ActiveTab) => {
    const resolvedTab = nextTab ?? activeTab;
    const isSame = showWelcome === nextShowWelcome && activeTab === resolvedTab;
    setShowWelcome(nextShowWelcome);
    if (nextTab) setActiveTab(nextTab);
    if (!isSame) {
      const baseUrl = `${window.location.pathname}${window.location.search}`;
      const nextUrl = nextShowWelcome ? baseUrl : `${baseUrl}${TAB_TO_HASH[resolvedTab]}`;
      window.history.pushState(
        { showWelcome: nextShowWelcome, activeTab: resolvedTab },
        '',
        nextUrl,
      );
    }
  };

  // Persistent Global Tutorial Audio Player State (continues playing across tabs)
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
  }, [playbackRate]);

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
            setAudioError('Klik Putar untuk memulai audio.');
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
          setAudioError('Audio tidak dapat diputar otomatis.');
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
      id: 'workbench',
      label: 'Periksa & Rapikan',
      shortLabel: 'Periksa',
      title: 'Periksa & Rapikan Naskah',
      icon: <FileSearch className="h-[17px] w-[17px]" />,
    },
    {
      id: 'template',
      label: 'Buat Baru',
      shortLabel: 'Buat Baru',
      title: 'Buat Naskah Baru PPTA 2026',
      icon: <GraduationCap className="h-[17px] w-[17px]" />,
    },
    {
      id: 'studio',
      label: 'Alat Bantu',
      shortLabel: 'Alat Bantu',
      title: 'Alat Bantu PPTA 2026',
      icon: <Wrench className="h-[17px] w-[17px]" />,
    },
    {
      id: 'guide',
      label: 'Panduan & Tutorial',
      shortLabel: 'Panduan',
      title: 'Panduan & Tutorial PPTA 2026',
      icon: <BookOpen className="h-[17px] w-[17px]" />,
    },
  ];

  const currentNav = navItems.find((n) => n.id === activeTab) || navItems[0];

  const handleJumpToFeature = (tab: TutorialTargetTab) => {
    if (tab === 'checker' || tab === 'formatter') {
      navigateApp(false, 'workbench');
    } else if (tab === 'template') {
      navigateApp(false, 'template');
    } else if (tab === 'studio') {
      navigateApp(false, 'studio');
    } else {
      setGuideDefaultSubView('guide');
      navigateApp(false, 'guide');
    }
  };

  const displayDuration = duration > 0 ? duration : activeChapter.durationSec;
  const miniProgressPct =
    displayDuration > 0 ? Math.min(100, (currentTime / displayDuration) * 100) : 0;

  const handleEnterFromWelcome = (tab: WelcomeTargetTab) => {
    navigateApp(false, tab);
    window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
  };

  if (showWelcome) {
    return <WelcomeView onEnterApp={handleEnterFromWelcome} />;
  }

  return (
    <div className="min-h-screen bg-[#f7faff] text-[#1b1e23] lg:flex">
      {/* Persistent Hidden Audio Element (preload="none" prevents premature net::ERR_ABORTED while keeping src ready on first click) */}
      <audio
        ref={audioRef}
        src={activeChapter.audioSrc}
        preload="none"
        onTimeUpdate={(e) => setCurrentTime(e.currentTarget.currentTime)}
        onLoadedMetadata={(e) => {
          setDuration(e.currentTarget.duration);
          e.currentTarget.playbackRate = playbackRate;
        }}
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
          setAudioError('Gagal memuat file audio.');
        }}
      />

      {/* Desktop Left Sidebar (Harmonized with Welcoming Page) */}
      <aside
        className={`hidden lg:fixed lg:inset-y-0 lg:left-0 lg:z-30 lg:flex lg:w-[236px] lg:flex-col lg:border-r lg:border-[#1b1e23]/[0.09] lg:bg-white lg:text-[#1b1e23] lg:transition-transform lg:duration-200 ${
          sidebarOpen ? 'lg:translate-x-0' : 'lg:-translate-x-full'
        }`}
      >
        {/* Brand */}
        <div className="flex h-14 items-center justify-between gap-2 border-b border-[#1b1e23]/[0.08] px-4">
          <button
            type="button"
            onClick={() => navigateApp(true)}
            className="flex min-w-0 items-center gap-2.5 text-left transition hover:opacity-80"
            title="Kembali ke halaman awal"
          >
            <img
              src="/ipb-logo.png"
              alt="Logo IPB"
              className="h-7 w-7 shrink-0 object-contain"
            />
            <span className="truncate text-[14.5px] font-semibold tracking-[-0.015em] text-[#1b1e23]">
              PPTA Pilot
            </span>
          </button>
          <button
            type="button"
            onClick={() => setSidebarOpen(false)}
            className="rounded-lg p-1.5 text-[#4c5056] transition hover:bg-[#ebf0f7] hover:text-[#1b1e23]"
            aria-label="Sembunyikan menu samping"
            title="Sembunyikan menu"
          >
            <PanelLeftClose className="h-4 w-4" />
          </button>
        </div>

        {/* Clean 4-Item Navigation */}
        <nav className="flex-1 space-y-1 px-3 py-4">
          {navItems.map((item) => {
            const isActive = activeTab === item.id;
            const showPlayingIcon = item.id === 'guide' && isPlaying;
            return (
              <button
                key={item.id}
                type="button"
                aria-current={isActive ? 'page' : undefined}
                onClick={() => navigateApp(false, item.id)}
                className={`group relative flex w-full items-center justify-between rounded-xl px-3 py-2.5 text-[13.5px] transition ${
                  isActive
                    ? 'bg-[#0b2545]/[0.08] font-semibold text-[#0b2545]'
                    : 'font-medium text-[#4c5056] hover:bg-[#ebf0f7]/70 hover:text-[#1b1e23]'
                }`}
              >
                {isActive && (
                  <span
                    aria-hidden="true"
                    className="absolute left-0 top-2 bottom-2 w-[3px] rounded-r-full bg-[#0f766e]"
                  />
                )}
                <span className="flex items-center gap-2.5">
                  <span
                    className={
                      isActive
                        ? 'text-[#0b2545]'
                        : 'text-[#4c5056]/70 transition-colors group-hover:text-[#1b1e23]'
                    }
                  >
                    {item.icon}
                  </span>
                  <span>{item.label}</span>
                </span>
                {showPlayingIcon && (
                  <Volume2 className="h-3.5 w-3.5 text-[#0f766e]" />
                )}
              </button>
            );
          })}
        </nav>

        {/* Bottom Workspace Status */}
        <div className="space-y-2.5 border-t border-[#1b1e23]/[0.08] px-3.5 py-3.5">
          {sharedDocx && (
            <div className="flex items-center justify-between gap-2 rounded-xl border border-[#1b1e23]/10 bg-[#f7faff] px-2.5 py-2">
              <button
                type="button"
                onClick={() => navigateApp(false, 'workbench')}
                className="flex min-w-0 flex-1 items-center gap-2 text-left"
                title={`Buka ${sharedDocx.fileName}`}
              >
                <FileCheck2 className="h-3.5 w-3.5 shrink-0 text-[#0f766e]" />
                <div className="truncate text-[12px] font-medium text-[#1b1e23]">
                  {sharedDocx.fileName}
                </div>
              </button>
              <button
                type="button"
                onClick={() => setSharedDocx(null)}
                className="rounded p-0.5 text-[#4c5056] hover:bg-white hover:text-[#1b1e23]"
                title="Lepas file"
                aria-label="Lepas file"
              >
                <X className="h-3 w-3" />
              </button>
            </div>
          )}

          <div className="flex items-center gap-2 px-1.5 text-[11.5px] text-[#4c5056]/80">
            <ShieldCheck className="h-3.5 w-3.5 shrink-0 text-[#0f766e]" />
            <span>Aman · diproses di perangkat</span>
          </div>
        </div>
      </aside>

      {/* Main Column */}
      <div
        className={`flex min-h-screen flex-1 flex-col transition-[padding] duration-200 ${
          sidebarOpen ? 'lg:pl-[236px]' : 'lg:pl-0'
        }`}
      >
        {/* Mobile Header */}
        <header className="sticky top-0 z-30 border-b border-[#1b1e23]/[0.08] bg-white/95 text-[#1b1e23] backdrop-blur-md lg:hidden">
          <div className="flex h-12 items-center gap-2.5 px-4">
            <button
              type="button"
              onClick={() => navigateApp(true)}
              className="flex items-center gap-2.5"
              title="Kembali ke halaman awal"
            >
              <img
                src="/ipb-logo.png"
                alt="Logo IPB"
                className="h-6 w-6 object-contain"
              />
              <span className="text-[14px] font-semibold tracking-tight text-[#1b1e23]">
                PPTA Pilot
              </span>
            </button>
          </div>
          <nav
            aria-label="Navigasi utama mobile"
            className="grid grid-cols-4 gap-1 border-t border-[#1b1e23]/[0.06] px-2 py-1.5"
          >
            {navItems.map((item) => {
              const isActive = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  aria-current={isActive ? 'page' : undefined}
                  onClick={() => navigateApp(false, item.id)}
                  className={`flex min-w-0 flex-col items-center justify-center gap-0.5 rounded-lg px-1 py-1.5 text-[11px] leading-tight font-medium transition ${
                    isActive
                      ? 'bg-[#0b2545]/[0.09] font-semibold text-[#0b2545]'
                      : 'text-[#4c5056] hover:bg-[#ebf0f7]/70 hover:text-[#1b1e23]'
                  }`}
                >
                  {item.icon}
                  <span className="truncate">{item.shortLabel}</span>
                </button>
              );
            })}
          </nav>
        </header>

        {/* Desktop Compact Topbar */}
        <div className="sticky top-0 z-20 hidden h-14 items-center justify-between gap-3 border-b border-[#1b1e23]/10 bg-white/95 px-6 lg:flex">
          <div className="flex items-center gap-2.5">
            {!sidebarOpen && (
              <button
                type="button"
                onClick={() => setSidebarOpen(true)}
                className="-ml-1.5 rounded-lg p-1.5 text-[#4c5056] transition hover:bg-[#ebf0f7] hover:text-[#1b1e23]"
                aria-label="Tampilkan menu samping"
                title="Tampilkan menu"
              >
                <PanelLeftOpen className="h-4 w-4" />
              </button>
            )}
            <h1 className="text-[15.5px] font-semibold tracking-[-0.015em] text-[#1b1e23]">
              {currentNav.title}
            </h1>
          </div>

          {sharedDocx && activeTab !== 'workbench' && (
            <button
              type="button"
              onClick={() => navigateApp(false, 'workbench')}
              className="inline-flex max-w-[260px] items-center gap-1.5 rounded-lg border border-[#1b1e23]/12 bg-[#f7faff] px-2.5 py-1 text-[12px] font-medium text-[#4c5056] transition hover:border-[#1b1e23]/25 hover:bg-white hover:text-[#1b1e23]"
              title="Kembali ke naskah aktif"
            >
              <FileCheck2 className="h-3.5 w-3.5 shrink-0 text-[#0f766e]" />
              <span className="truncate">{sharedDocx.fileName}</span>
            </button>
          )}
        </div>

        {/* Workspace Content */}
        <main
          className={`mx-auto w-full flex-1 px-4 py-4 sm:px-6 lg:px-5 lg:py-4 ${
            hasStartedAudio && activeTab !== 'guide' ? 'pb-24 sm:pb-4' : ''
          } ${sidebarOpen ? 'max-w-[1400px]' : 'max-w-[1640px]'}`}
        >
          {/* Keep DocumentWorkbenchView mounted once opened so DiffReviewPanel & original snapshot survive tab switches */}
          {workbenchMounted && (
            <div className={activeTab === 'workbench' ? 'animate-view-in' : 'hidden'}>
              <ErrorBoundary sectionName="Periksa & Rapikan Naskah">
                <Suspense
                  fallback={
                    <div className="flex min-h-[420px] flex-col items-center justify-center gap-2.5 rounded-2xl border border-[#1b1e23]/[0.08] bg-white text-[#4c5056]">
                      <Loader2 className="h-5 w-5 animate-spin text-[#0b2545]" />
                      <span className="text-[13px] font-medium">Memuat modul...</span>
                    </div>
                  }
                >
                  <DocumentWorkbenchView
                    sharedDocx={sharedDocx}
                    onSharedDocxChange={setSharedDocx}
                  />
                </Suspense>
              </ErrorBoundary>
            </div>
          )}

          {activeTab !== 'workbench' && (
            <div key={activeTab} className="animate-view-in">
              <ErrorBoundary sectionName={currentNav.title}>
                <Suspense
                  fallback={
                    <div className="flex min-h-[420px] flex-col items-center justify-center gap-2.5 rounded-2xl border border-[#1b1e23]/[0.08] bg-white text-[#4c5056]">
                      <Loader2 className="h-5 w-5 animate-spin text-[#0b2545]" />
                      <span className="text-[13px] font-medium">Memuat modul...</span>
                    </div>
                  }
                >
                  {activeTab === 'template' && <TemplateBuilderView />}
                  {activeTab === 'studio' && (
                    <ToolsHubView
                      defaultTool={defaultTool}
                      onApplyAbstractToTemplate={handleApplyAbstractToTemplate}
                      onOpenGuideTopic={(t) => {
                        setGuideDefaultSubView('guide');
                        setGuideDefaultTopic(t);
                        navigateApp(false, 'guide');
                      }}
                    />
                  )}
                  {activeTab === 'guide' && (
                    <GuideHubView
                      audio={audioController}
                      onJumpToFeature={handleJumpToFeature}
                      defaultSubView={guideDefaultSubView}
                      defaultTopic={guideDefaultTopic}
                      onOpenTool={(tool) => {
                        setDefaultTool(tool);
                        navigateApp(false, 'studio');
                      }}
                    />
                  )}
                </Suspense>
              </ErrorBoundary>
            </div>
          )}
        </main>

        {/* Minimal Footer */}
        <footer className="border-t border-slate-200/60 bg-white/60 px-6 py-3">
          <div className="mx-auto flex max-w-[1400px] flex-col items-center justify-between gap-1.5 text-center text-[11.5px] text-slate-500 sm:flex-row sm:text-left">
            <span>
              PPTA Pilot · Alat bantu independen (bukan produk resmi IPB University) · .docx diproses lokal di perangkat
            </span>
            <div className="flex shrink-0 items-center gap-3">
              <button
                type="button"
                onClick={() => setPrivacyOpen(true)}
                className="transition hover:text-slate-700 hover:underline"
              >
                Privasi &amp; Ketentuan
              </button>
              <span aria-hidden="true" className="text-slate-300">
                ·
              </span>
              <a
                href="https://ipb.link/pengesahan-tugasakhir"
                target="_blank"
                rel="noreferrer"
                className="transition hover:text-slate-700 hover:underline"
              >
                Watermark Resmi IPB
              </a>
            </div>
          </div>
        </footer>
      </div>

      {/* Privacy & Unofficial Disclaimer Modal */}
      {privacyOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4 backdrop-blur-[2px]"
          onClick={() => setPrivacyOpen(false)}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-labelledby="privacy-modal-title"
            className="w-full max-w-lg rounded-2xl border border-slate-200 bg-white p-6 shadow-xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-3">
              <h2 id="privacy-modal-title" className="text-[16px] font-bold text-slate-900">
                Privasi &amp; Ketentuan Penggunaan
              </h2>
              <button
                type="button"
                onClick={() => setPrivacyOpen(false)}
                className="rounded-lg p-1 text-slate-400 transition hover:bg-slate-100 hover:text-slate-700"
                aria-label="Tutup"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <ul className="mt-4 space-y-2.5 text-[13px] leading-relaxed text-slate-600">
              <li>
                <strong className="text-slate-800">Pemrosesan Lokal:</strong> Seluruh berkas Word
                (<code>.docx</code>), teks mentah, gambar DPI, dan pemeriksaan kamus KBBI VI
                diproses lokal di peramban Anda dan tidak pernah diunggah ke server kami.
              </li>
              <li>
                <strong className="text-slate-800">Penyimpanan Draf:</strong> Draf menu{' '}
                <em>Buat Baru</em> disimpan lokal di <code>localStorage</code> peramban. Kosongkan
                draf jika menggunakan komputer bersama/kampus.
              </li>
              <li>
                <strong className="text-slate-800">Layanan Eksternal Opsional:</strong> Permintaan
                keluar hanya terjadi bila Anda secara sadar memakai pencarian DOI/judul{' '}
                (Crossref API), terjemahan otomatis ID/EN (Google Translate / MyMemory), atau
                pratinjau <em>PDF 1:1</em> (unduhan runtime WASM dari CDN ZetaOffice ±51 MB yang
                disimpan di cache lokal).
              </li>
              <li>
                <strong className="text-slate-800">Status Independen:</strong> PPTA Pilot adalah
                alat bantu independen berlisensi MIT dan <strong>bukan produk resmi IPB University</strong>.
                Tetap lakukan pemeriksaan akhir bersama dosen pembimbing dan pedoman terbaru program
                studi masing-masing.
              </li>
            </ul>
            <div className="mt-5 flex justify-end">
              <button
                type="button"
                onClick={() => setPrivacyOpen(false)}
                className="rounded-xl bg-[#0B2545] px-4 py-2 text-[13px] font-semibold text-white transition hover:bg-[#133866]"
              >
                Mengerti
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Mini Floating Audio Player when listening on another tab */}
      {hasStartedAudio && activeTab !== 'guide' && (
        <div className="fixed right-3 bottom-3 left-3 z-40 overflow-hidden rounded-2xl border border-slate-200 bg-white/95 shadow-lg backdrop-blur-md sm:right-4 sm:bottom-4 sm:left-auto sm:w-[310px]">
          <div className="h-1 w-full bg-slate-100">
            <div
              className="h-full bg-[#0F766E] transition-all duration-150"
              style={{ width: `${miniProgressPct}%` }}
            />
          </div>
          <div className="flex items-center gap-2.5 p-2.5">
            <button
              type="button"
              onClick={togglePlay}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#0B2545] text-white transition hover:bg-[#133866]"
              title={isPlaying ? 'Jeda' : 'Putar'}
            >
              {isPlaying ? <Pause className="h-3.5 w-3.5" /> : <Play className="h-3.5 w-3.5" />}
            </button>
            <button
              type="button"
              onClick={() => {
                setGuideDefaultSubView('tutorial');
                navigateApp(false, 'guide');
              }}
              className="min-w-0 flex-1 text-left"
              title="Buka halaman tutorial"
            >
              <div className="text-[10px] font-semibold uppercase tracking-wider text-teal-700">
                Bab {activeChapter.number}
              </div>
              <div className="truncate text-[12px] font-semibold text-slate-900">
                {activeChapter.title}
              </div>
            </button>
            <button
              type="button"
              onClick={nextChapter}
              disabled={chapterIndex === TUTORIAL_CHAPTERS.length - 1}
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 disabled:opacity-30"
              title="Bab berikutnya"
            >
              <SkipForward className="h-4 w-4" />
            </button>
            <button
              type="button"
              onClick={closeMiniPlayer}
              className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              title="Tutup"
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
