import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpRight,
  CheckCircle2,
  Download,
  FileText,
  Film,
  Headphones,
  Lightbulb,
  Maximize,
  Minimize,
  Pause,
  Play,
  RotateCcw,
  RotateCw,
  SkipBack,
  SkipForward,
  Volume2,
  VolumeX,
} from 'lucide-react';
import {
  FULL_TUTORIAL_AUDIO_URL,
  FULL_TUTORIAL_VIDEO_URL,
  TUTORIAL_CHAPTERS,
  TutorialTargetTab,
} from '../data/tutorialChapters';

export interface TutorialAudioController {
  chapterIndex: number;
  isPlaying: boolean;
  currentTime: number;
  duration: number;
  playbackRate: number;
  autoNext: boolean;
  audioError: string | null;
  selectChapter: (index: number, autoPlay?: boolean) => void;
  togglePlay: () => void;
  seekTo: (time: number) => void;
  setPlaybackRate: (rate: number) => void;
  setAutoNext: (val: boolean) => void;
  nextChapter: () => void;
  prevChapter: () => void;
}

interface TutorialViewProps {
  audio: TutorialAudioController;
  onJumpToFeature: (tab: TutorialTargetTab) => void;
}

function formatTime(sec: number): string {
  if (!Number.isFinite(sec) || sec < 0) return '0:00';
  const m = Math.floor(sec / 60);
  const s = Math.floor(sec % 60);
  return `${m}:${s.toString().padStart(2, '0')}`;
}

export const TutorialView: React.FC<TutorialViewProps> = ({ audio, onJumpToFeature }) => {
  const [viewMode, setViewMode] = useState<'video' | 'audio'>('video');
  const videoContainerRef = useRef<HTMLDivElement>(null);
  const videoRef = useRef<HTMLVideoElement>(null);
  const hudTimerRef = useRef<number | null>(null);
  const [activeVideoChapter, setActiveVideoChapter] = useState<number>(0);
  const [videoPlaying, setVideoPlaying] = useState<boolean>(false);
  const [videoTime, setVideoTime] = useState<number>(0);
  const [videoDuration, setVideoDuration] = useState<number>(528);
  const [videoRate, setVideoRate] = useState<number>(1);
  const [videoMuted, setVideoMuted] = useState<boolean>(false);
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);
  const [hudBadge, setHudBadge] = useState<string | null>(null);

  const SPEED_STEPS = [0.75, 1, 1.25, 1.5, 2];

  const showHud = (msg: string) => {
    setHudBadge(msg);
    if (hudTimerRef.current) window.clearTimeout(hudTimerRef.current);
    hudTimerRef.current = window.setTimeout(() => setHudBadge(null), 950);
  };

  const chapter = TUTORIAL_CHAPTERS[audio.chapterIndex] || TUTORIAL_CHAPTERS[0];
  const displayDuration = audio.duration > 0 ? audio.duration : chapter.durationSec;
  const progressPct =
    displayDuration > 0 ? Math.min(100, (audio.currentTime / displayDuration) * 100) : 0;
  const videoProgressPct =
    videoDuration > 0 ? Math.min(100, (videoTime / videoDuration) * 100) : 0;

  // Compute exact cumulative chapter start offsets inside the full MP4 video
  const videoTimestamps = useMemo(() => {
    let acc = 0;
    return TUTORIAL_CHAPTERS.map((ch) => {
      const start = acc;
      acc += ch.durationSec;
      return { ...ch, startSec: start };
    });
  }, []);

  useEffect(() => {
    if (videoRef.current) {
      videoRef.current.playbackRate = videoRate;
    }
  }, [videoRate, viewMode]);

  useEffect(() => {
    const onFsChange = () => {
      setIsFullscreen(Boolean(document.fullscreenElement));
    };
    document.addEventListener('fullscreenchange', onFsChange);
    return () => document.removeEventListener('fullscreenchange', onFsChange);
  }, []);

  const handleVideoRateChange = (rate: number) => {
    setVideoRate(rate);
    if (videoRef.current) {
      videoRef.current.playbackRate = rate;
    }
    showHud(`Kecepatan ${rate}x`);
  };

  const handleVideoSkip = (deltaSec: number) => {
    const v = videoRef.current;
    if (!v) return;
    const maxDur = Number.isFinite(v.duration) && v.duration > 0 ? v.duration : videoDuration;
    const next = Math.max(0, Math.min(maxDur, v.currentTime + deltaSec));
    v.currentTime = next;
    setVideoTime(next);
    showHud(deltaSec > 0 ? `+${deltaSec} dtk` : `${deltaSec} dtk`);
  };

  const handleVideoSeek = (timeSec: number) => {
    const v = videoRef.current;
    if (v) v.currentTime = timeSec;
    setVideoTime(timeSec);
  };

  const handleVideoTogglePlay = () => {
    const v = videoRef.current;
    if (!v) return;
    v.playbackRate = videoRate;
    if (v.paused) {
      v.play().catch(() => {});
      showHud('Putar');
    } else {
      v.pause();
      showHud('Jeda');
    }
  };

  const handleVideoToggleMute = () => {
    const v = videoRef.current;
    if (!v) return;
    v.muted = !v.muted;
    setVideoMuted(v.muted);
    showHud(v.muted ? 'Bisukan' : 'Suara Aktif');
  };

  const handleToggleFullscreen = async () => {
    const container = videoContainerRef.current;
    if (!container) return;
    try {
      if (!document.fullscreenElement) {
        await container.requestFullscreen();
      } else {
        await document.exitFullscreen();
      }
    } catch {
      // ignore fullscreen errors
    }
  };

  // Global keyboard shortcuts when Video mode is active (works in BOTH normal & fullscreen!)
  useEffect(() => {
    if (viewMode !== 'video') return;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      ) {
        // Allow arrow keys even if the range scrubber has focus only if not text input
        if (target.tagName === 'INPUT' && (target as HTMLInputElement).type === 'range') {
          if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
            e.preventDefault();
            handleVideoSkip(e.key === 'ArrowRight' ? 10 : -10);
          }
        }
        return;
      }

      if (e.key === 'ArrowRight' || e.key === 'l' || e.key === 'L') {
        e.preventDefault();
        handleVideoSkip(10);
      } else if (e.key === 'ArrowLeft' || e.key === 'j' || e.key === 'J') {
        e.preventDefault();
        handleVideoSkip(-10);
      } else if (e.key === ' ' || e.key === 'k' || e.key === 'K') {
        e.preventDefault();
        handleVideoTogglePlay();
      } else if (e.key === 'f' || e.key === 'F') {
        e.preventDefault();
        handleToggleFullscreen();
      } else if (e.key === 'm' || e.key === 'M') {
        e.preventDefault();
        handleVideoToggleMute();
      } else if (e.key === '>' || (e.shiftKey && e.key === '.')) {
        e.preventDefault();
        const idx = SPEED_STEPS.indexOf(videoRate);
        if (idx < SPEED_STEPS.length - 1) handleVideoRateChange(SPEED_STEPS[idx + 1]);
      } else if (e.key === '<' || (e.shiftKey && e.key === ',')) {
        e.preventDefault();
        const idx = SPEED_STEPS.indexOf(videoRate);
        if (idx > 0) handleVideoRateChange(SPEED_STEPS[idx - 1]);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [viewMode, videoRate, videoDuration]);

  const handleJumpVideoToChapter = (idx: number, startSec: number) => {
    setActiveVideoChapter(idx);
    const v = videoRef.current;
    if (!v) return;
    v.currentTime = startSec;
    v.playbackRate = videoRate;
    setVideoTime(startSec);
    v.play().catch(() => {});
  };

  const handleVideoTimeUpdate = () => {
    const t = videoRef.current?.currentTime ?? 0;
    setVideoTime(t);
    for (let i = videoTimestamps.length - 1; i >= 0; i--) {
      if (t >= videoTimestamps[i].startSec - 0.5) {
        if (activeVideoChapter !== i) setActiveVideoChapter(i);
        break;
      }
    }
  };

  return (
    <div className="space-y-5">
      {/* Top Mode & Download Bar */}
      <div className="flex flex-col gap-3 rounded-2xl border border-slate-200/80 bg-white px-5 py-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:flex-row lg:items-center lg:justify-between">
        <div className="inline-flex rounded-xl bg-slate-100/90 p-1">
          <button
            type="button"
            onClick={() => setViewMode('video')}
            className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-[12.5px] font-semibold transition ${
              viewMode === 'video'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-500 hover:text-slate-800'
            }`}
          >
            <Film className="h-3.5 w-3.5 text-[#0F766E]" />
            Video Tutorial (1080p + Audio)
          </button>
          <button
            type="button"
            onClick={() => setViewMode('audio')}
            className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-[12.5px] font-semibold transition ${
              viewMode === 'audio'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-500 hover:text-slate-800'
            }`}
          >
            <Headphones className="h-3.5 w-3.5 text-[#0B2545]" />
            Audio Interaktif (6 Bab)
          </button>
        </div>

        <div className="flex flex-wrap gap-2">
          <a
            href={FULL_TUTORIAL_VIDEO_URL}
            download="Tutorial_Lengkap_IPB_Auto_PPTA_2026.mp4"
            className="inline-flex items-center justify-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white shadow-xs transition hover:bg-[#133866]"
          >
            <Download className="h-3.5 w-3.5" />
            Download Video MP4
          </a>
          <a
            href={FULL_TUTORIAL_AUDIO_URL}
            download="Tutorial_Lengkap_IPB_Auto_PPTA_2026.mp3"
            className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-[12.5px] font-semibold text-slate-700 transition hover:border-slate-300 hover:bg-slate-50"
          >
            <Download className="h-3.5 w-3.5 text-[#0F766E]" />
            Download MP3
          </a>
        </div>
      </div>

      {/* ================= MODE 1: FULL HD 1080P TUTORIAL VIDEO ================= */}
      {viewMode === 'video' && (
        <div className="grid grid-cols-1 gap-5 xl:grid-cols-12">
          {/* Video Player Stage */}
          <div className="space-y-4 xl:col-span-8">
            <div
              ref={videoContainerRef}
              className={`group relative flex flex-col overflow-hidden bg-[#071426] ${
                isFullscreen
                  ? 'h-screen w-screen rounded-none border-0'
                  : 'rounded-2xl border border-slate-200/80 shadow-sm'
              }`}
            >
              {/* Video Viewport (Click = Play/Pause, Double-click = Fullscreen with custom controls!) */}
              <div className="relative flex flex-1 items-center justify-center bg-[#071426]">
                <video
                  ref={videoRef}
                  src={FULL_TUTORIAL_VIDEO_URL}
                  playsInline
                  preload="metadata"
                  onClick={handleVideoTogglePlay}
                  onDoubleClick={handleToggleFullscreen}
                  onTimeUpdate={handleVideoTimeUpdate}
                  onLoadedMetadata={(e) => {
                    const d = e.currentTarget.duration;
                    if (Number.isFinite(d) && d > 0) setVideoDuration(d);
                    e.currentTarget.playbackRate = videoRate;
                  }}
                  onPlay={() => setVideoPlaying(true)}
                  onPause={() => setVideoPlaying(false)}
                  className={`cursor-pointer bg-[#071426] ${
                    isFullscreen ? 'max-h-[calc(100vh-84px)] w-full object-contain' : 'aspect-video w-full'
                  }`}
                />

                {/* Center Play Overlay when paused */}
                {!videoPlaying && (
                  <button
                    type="button"
                    onClick={handleVideoTogglePlay}
                    className="absolute flex h-16 w-16 items-center justify-center rounded-full bg-[#0B2545]/85 text-white shadow-xl ring-2 ring-white/25 backdrop-blur-xs transition hover:scale-105 hover:bg-[#0F766E]"
                    aria-label="Putar video"
                  >
                    <Play className="ml-1 h-7 w-7 fill-current" />
                  </button>
                )}

                {/* On-Screen Feedback HUD (+10 dtk, -10 dtk, Kecepatan 1.5x, etc.) */}
                {hudBadge && (
                  <div className="pointer-events-none absolute top-5 left-1/2 -translate-x-1/2 rounded-full bg-black/75 px-4 py-1.5 text-[13px] font-bold text-white shadow-lg ring-1 ring-white/15 backdrop-blur-xs">
                    {hudBadge}
                  </div>
                )}
              </div>

              {/* Unified Custom Control Bar — Stays Visible & Functional in BOTH Normal & Fullscreen Mode! */}
              <div className="border-t border-white/10 bg-[#0B1D36] px-4 pt-2 pb-3 text-white">
                {/* Interactive Progress Scrubber */}
                <div className="mb-2 flex items-center gap-3">
                  <input
                    type="range"
                    min={0}
                    max={videoDuration || 1}
                    step={0.1}
                    value={Math.min(videoTime, videoDuration || 1)}
                    onChange={(e) => handleVideoSeek(Number(e.target.value))}
                    aria-label="Timeline video tutorial"
                    className="h-1.5 w-full cursor-pointer appearance-none rounded-full bg-white/20 accent-[#14B8A6]"
                    style={{
                      background: `linear-gradient(to right, #14B8A6 ${videoProgressPct}%, rgba(255,255,255,0.2) ${videoProgressPct}%)`,
                    }}
                  />
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => handleVideoSkip(-10)}
                      className="inline-flex items-center gap-1 rounded-lg bg-white/10 px-2.5 py-1.5 text-[12px] font-semibold text-white transition hover:bg-white/20"
                      title="Mundur 10 detik (← / J)"
                    >
                      <RotateCcw className="h-3.5 w-3.5" />
                      -10 dtk
                    </button>
                    <button
                      type="button"
                      onClick={handleVideoTogglePlay}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-[#0D9488]"
                      title="Putar / Jeda (Space / K)"
                    >
                      {videoPlaying ? <Pause className="h-3.5 w-3.5" /> : <Play className="h-3.5 w-3.5" />}
                      {videoPlaying ? 'Jeda' : 'Putar'}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleVideoSkip(10)}
                      className="inline-flex items-center gap-1 rounded-lg bg-white/10 px-2.5 py-1.5 text-[12px] font-semibold text-white transition hover:bg-white/20"
                      title="Maju 10 detik (→ / L)"
                    >
                      +10 dtk
                      <RotateCw className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={handleVideoToggleMute}
                      className="rounded-lg bg-white/10 p-1.5 text-slate-200 transition hover:bg-white/20 hover:text-white"
                      title="Bisukan / Aktifkan suara (M)"
                    >
                      {videoMuted ? <VolumeX className="h-4 w-4" /> : <Volume2 className="h-4 w-4" />}
                    </button>
                    <span className="ml-1 font-mono text-[11.5px] tabular-nums text-slate-300">
                      {formatTime(videoTime)} / {formatTime(videoDuration)}
                    </span>
                  </div>

                  <div className="flex items-center gap-2">
                    <div className="inline-flex rounded-lg bg-white/10 p-0.5">
                      {SPEED_STEPS.map((spd) => (
                        <button
                          key={spd}
                          type="button"
                          onClick={() => handleVideoRateChange(spd)}
                          className={`rounded-md px-2 py-1 text-[11.5px] font-semibold tabular-nums transition ${
                            videoRate === spd
                              ? 'bg-white text-[#0B2545] shadow-xs'
                              : 'text-slate-300 hover:text-white'
                          }`}
                        >
                          {spd}x
                        </button>
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={handleToggleFullscreen}
                      className="inline-flex items-center gap-1 rounded-lg bg-white/10 px-2.5 py-1.5 text-[12px] font-semibold text-white transition hover:bg-white/20"
                      title={isFullscreen ? 'Keluar Fullscreen (F / Esc)' : 'Layar Penuh dengan Kontrol Lengkap (F)'}
                    >
                      {isFullscreen ? <Minimize className="h-3.5 w-3.5" /> : <Maximize className="h-3.5 w-3.5" />}
                      <span className="hidden sm:inline">{isFullscreen ? 'Keluar' : 'Fullscreen'}</span>
                    </button>
                  </div>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-[11.5px] text-slate-500">
              <span>
                Pintasan keyboard: <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">←</kbd> / <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">→</kbd> skip 10 dtk • <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">Space</kbd> play/jeda • <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">F</kbd> fullscreen • <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">&lt;</kbd> / <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10.5px]">&gt;</kbd> kecepatan
              </span>
            </div>

            <div className="flex flex-col gap-3 rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)] sm:flex-row sm:items-center sm:justify-between">
              <div>
                <div className="text-[11px] font-semibold uppercase tracking-wider text-teal-700">
                  Sedang Ditampilkan — Bab {videoTimestamps[activeVideoChapter]?.number}
                </div>
                <h3 className="mt-0.5 text-[16px] font-bold text-slate-900">
                  {videoTimestamps[activeVideoChapter]?.title}
                </h3>
                <p className="mt-0.5 text-[12px] text-slate-500">
                  {videoTimestamps[activeVideoChapter]?.subtitle}
                </p>
              </div>
              <button
                type="button"
                onClick={() =>
                  onJumpToFeature(videoTimestamps[activeVideoChapter]?.targetTab || 'checker')
                }
                className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-xl bg-[#0F766E] px-4 py-2.5 text-[12.5px] font-semibold text-white shadow-xs transition hover:bg-[#0B5D56]"
              >
                {videoTimestamps[activeVideoChapter]?.targetTabLabel}
                <ArrowUpRight className="h-4 w-4" />
              </button>
            </div>
          </div>

          {/* Right: Clickable Video Chapters */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)] xl:col-span-4">
            <div className="border-b border-slate-100 px-2 pb-3">
              <div className="text-[12px] font-semibold uppercase tracking-wider text-slate-400">
                Lompat ke Bab Video
              </div>
              <p className="mt-0.5 text-[11.5px] text-slate-500">
                Klik bab mana saja untuk langsung melompat ke menit tersebut.
              </p>
            </div>

            <div className="mt-2.5 space-y-1">
              {videoTimestamps.map((ch, idx) => {
                const isCurr = idx === activeVideoChapter;
                return (
                  <button
                    key={ch.id}
                    type="button"
                    onClick={() => handleJumpVideoToChapter(idx, ch.startSec)}
                    className={`group flex w-full items-start gap-3 rounded-xl px-3 py-3 text-left transition ${
                      isCurr
                        ? 'bg-[#0B2545] text-white shadow-xs'
                        : 'text-slate-700 hover:bg-slate-100/80'
                    }`}
                  >
                    <span
                      className={`mt-0.5 rounded-lg px-2 py-1 font-mono text-[11px] font-bold tabular-nums ${
                        isCurr
                          ? 'bg-white/15 text-emerald-300'
                          : 'bg-slate-100 text-slate-600 group-hover:bg-white'
                      }`}
                    >
                      {formatTime(ch.startSec)}
                    </span>
                    <div className="min-w-0 flex-1">
                      <div className="truncate text-[13px] font-semibold">{ch.title}</div>
                      <div
                        className={`mt-0.5 text-[11px] ${
                          isCurr ? 'text-white/70' : 'text-slate-400'
                        }`}
                      >
                        Bab {ch.number} • Durasi {formatTime(ch.durationSec)}
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {/* ================= MODE 2: INTERACTIVE CHAPTER AUDIO + FLOATING GUIDE ================= */}
      {viewMode === 'audio' && (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
          {/* Left: 6 Chapters Playlist */}
          <div className="rounded-2xl border border-slate-200/80 bg-white p-4 shadow-[0_1px_2px_rgba(15,23,42,0.03)] lg:col-span-4">
            <div className="flex items-center justify-between border-b border-slate-100 px-2 pb-3">
              <span className="text-[12px] font-semibold uppercase tracking-wider text-slate-400">
                Daftar Bab ({TUTORIAL_CHAPTERS.length})
              </span>
              <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11.5px] font-medium text-slate-500">
                <input
                  type="checkbox"
                  checked={audio.autoNext}
                  onChange={(e) => audio.setAutoNext(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 text-[#0B2545]"
                />
                Auto-Next
              </label>
            </div>

            <div className="mt-2.5 space-y-1">
              {TUTORIAL_CHAPTERS.map((ch, idx) => {
                const isCurrent = idx === audio.chapterIndex;
                const isActivePlaying = isCurrent && audio.isPlaying;
                return (
                  <button
                    key={ch.id}
                    type="button"
                    onClick={() => audio.selectChapter(idx, true)}
                    className={`group flex w-full items-start gap-3 rounded-xl px-3 py-3 text-left transition ${
                      isCurrent
                        ? 'bg-[#0B2545] text-white shadow-xs'
                        : 'text-slate-700 hover:bg-slate-100/80'
                    }`}
                  >
                    <div
                      className={`mt-0.5 flex h-7 w-7 shrink-0 items-center justify-center rounded-lg text-[11.5px] font-bold ${
                        isCurrent
                          ? 'bg-white/15 text-white'
                          : 'bg-slate-100 text-slate-500 group-hover:bg-white'
                      }`}
                    >
                      {isActivePlaying ? (
                        <Volume2 className="h-3.5 w-3.5 animate-pulse text-emerald-300" />
                      ) : (
                        ch.number
                      )}
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="truncate text-[13px] font-semibold">{ch.title}</div>
                      <div
                        className={`mt-0.5 flex items-center gap-2 text-[11px] ${
                          isCurrent ? 'text-white/70' : 'text-slate-400'
                        }`}
                      >
                        <span>{formatTime(ch.durationSec)}</span>
                        <span>•</span>
                        <span className="truncate">{ch.targetTabLabel.replace('Praktik di ', '')}</span>
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Right: Active Player + Visual Walkthrough + Transcript */}
          <div className="space-y-5 lg:col-span-8">
            <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <span className="inline-flex items-center gap-1.5 rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-semibold text-slate-600">
                    Bab {chapter.number} dari 0{TUTORIAL_CHAPTERS.length}
                  </span>
                  <h3 className="mt-2 text-[19px] font-bold tracking-tight text-slate-900">
                    {chapter.title}
                  </h3>
                  <p className="mt-0.5 text-[13px] text-slate-500">{chapter.subtitle}</p>
                </div>
                <button
                  type="button"
                  onClick={() => onJumpToFeature(chapter.targetTab)}
                  className="inline-flex shrink-0 items-center gap-1.5 rounded-xl bg-[#0F766E] px-4 py-2 text-[12.5px] font-semibold text-white shadow-xs transition hover:bg-[#0B5D56]"
                >
                  {chapter.targetTabLabel}
                  <ArrowUpRight className="h-4 w-4" />
                </button>
              </div>

              <div className="mt-6">
                <div className="relative flex items-center">
                  <input
                    type="range"
                    min={0}
                    max={displayDuration || 1}
                    step={0.1}
                    value={Math.min(audio.currentTime, displayDuration || 1)}
                    onChange={(e) => audio.seekTo(Number(e.target.value))}
                    aria-label="Durasi audio tutorial"
                    className="h-2 w-full cursor-pointer appearance-none rounded-full bg-slate-200 accent-[#0B2545]"
                    style={{
                      background: `linear-gradient(to right, #0B2545 ${progressPct}%, #E2E8F0 ${progressPct}%)`,
                    }}
                  />
                </div>
                <div className="mt-1.5 flex items-center justify-between text-[11.5px] font-medium tabular-nums text-slate-400">
                  <span>{formatTime(audio.currentTime)}</span>
                  <span>{formatTime(displayDuration)}</span>
                </div>
              </div>

              <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={audio.prevChapter}
                    disabled={audio.chapterIndex === 0}
                    className="rounded-xl border border-slate-200 p-2.5 text-slate-600 transition hover:bg-slate-50 disabled:opacity-35"
                    title="Bab sebelumnya"
                  >
                    <SkipBack className="h-4 w-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => audio.seekTo(Math.max(0, audio.currentTime - 10))}
                    className="inline-flex items-center gap-1 rounded-xl border border-slate-200 px-2.5 py-2 text-[11.5px] font-semibold text-slate-600 transition hover:bg-slate-50"
                    title="Mundur 10 detik"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                    10s
                  </button>
                  <button
                    type="button"
                    onClick={audio.togglePlay}
                    className="inline-flex items-center gap-2 rounded-xl bg-[#0B2545] px-5 py-2.5 text-[13px] font-semibold text-white shadow-xs transition hover:bg-[#133866]"
                  >
                    {audio.isPlaying ? (
                      <>
                        <Pause className="h-4 w-4" /> Jeda Audio
                      </>
                    ) : (
                      <>
                        <Play className="h-4 w-4" /> Putar Narasi
                      </>
                    )}
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      audio.seekTo(Math.min(displayDuration || 1, audio.currentTime + 10))
                    }
                    className="inline-flex items-center gap-1 rounded-xl border border-slate-200 px-2.5 py-2 text-[11.5px] font-semibold text-slate-600 transition hover:bg-slate-50"
                    title="Maju 10 detik"
                  >
                    10s
                    <RotateCw className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={audio.nextChapter}
                    disabled={audio.chapterIndex === TUTORIAL_CHAPTERS.length - 1}
                    className="rounded-xl border border-slate-200 p-2.5 text-slate-600 transition hover:bg-slate-50 disabled:opacity-35"
                    title="Bab selanjutnya"
                  >
                    <SkipForward className="h-4 w-4" />
                  </button>
                </div>

                <div className="flex items-center gap-2">
                  <div className="inline-flex rounded-xl bg-slate-100 p-0.5">
                    {[0.75, 1, 1.25, 1.5, 2].map((spd) => (
                      <button
                        key={spd}
                        type="button"
                        onClick={() => audio.setPlaybackRate(spd)}
                        className={`rounded-lg px-2.5 py-1 text-[11.5px] font-semibold tabular-nums transition ${
                          audio.playbackRate === spd
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-500 hover:text-slate-800'
                        }`}
                      >
                        {spd}x
                      </button>
                    ))}
                  </div>
                  <a
                    href={chapter.audioSrc}
                    download={`${chapter.id}.mp3`}
                    className="inline-flex items-center gap-1 rounded-xl border border-slate-200 px-3 py-1.5 text-[11.5px] font-semibold text-slate-600 hover:bg-slate-50"
                    title="Download audio bab ini"
                  >
                    <Download className="h-3.5 w-3.5" /> MP3
                  </a>
                </div>
              </div>

              {audio.audioError && (
                <p className="mt-3 text-[12px] font-medium text-rose-600">{audio.audioError}</p>
              )}
            </div>

            <div className="rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
              <h4 className="text-[13px] font-semibold uppercase tracking-wider text-slate-400">
                Langkah Praktis — Bab {chapter.number}
              </h4>
              <div className="mt-4 space-y-3">
                {chapter.steps.map((st, i) => (
                  <div
                    key={i}
                    className="flex items-start gap-3 rounded-xl border border-slate-200/70 bg-slate-50/50 p-3.5"
                  >
                    <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-[#0F766E]" />
                    <div>
                      <div className="text-[13px] font-semibold text-slate-900">{st.title}</div>
                      <p className="mt-0.5 text-[12px] leading-relaxed text-slate-600">{st.detail}</p>
                    </div>
                  </div>
                ))}
              </div>

              <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-teal-200/70 bg-teal-50/40 p-3.5 text-[12px] text-teal-950">
                <Lightbulb className="mt-0.5 h-4 w-4 shrink-0 text-[#0F766E]" />
                <div>
                  <strong>Tips:</strong> {chapter.proTip}
                </div>
              </div>
            </div>

            <div className="rounded-2xl border border-slate-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
              <div className="flex items-center gap-2 text-[12px] font-semibold uppercase tracking-wider text-slate-400">
                <FileText className="h-3.5 w-3.5" />
                Ringkasan Transkrip Narasi
              </div>
              <p className="mt-2.5 text-[13px] leading-relaxed text-slate-600">
                {chapter.transcript}
              </p>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
