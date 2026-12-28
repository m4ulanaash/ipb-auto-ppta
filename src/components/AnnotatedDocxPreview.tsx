import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { renderAsync } from 'docx-preview';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Loader2,
  Maximize2,
  Minimize2,
  Ruler,
  Wand2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { CheckItem, ComplianceReport, IssueLocation } from '../engine/pptaChecker';
import { ScoreRing } from './ScoreRing';

interface AnnotatedDocxPreviewProps {
  buffer: ArrayBuffer;
  report: ComplianceReport;
  fixing: boolean;
  onRunAutoFix: () => void;
}

type ZoomMode = 'fit' | number;
type FilterMode = 'issues' | 'fail' | 'warning' | 'pass' | 'all';

interface MappedTarget {
  el: HTMLElement;
  finding: IssueLocation;
  severity: 'fail' | 'warning';
}

interface HoverNoteState {
  labels: string[];
  severity: 'fail' | 'warning';
  x: number;
  y: number;
  placeBelow: boolean;
}

const STANDARD_A4_WIDTH_PX = 826;

function normalizeText(s: string): string {
  return s.replace(/\s+/g, ' ').trim().toLowerCase();
}

function highlightTermInElement(el: HTMLElement, term: string, severity: 'fail' | 'warning'): void {
  const cleanTerm = term.trim();
  if (cleanTerm.length < 2) return;
  const termLower = cleanTerm.toLowerCase();
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];
  let node = walker.nextNode();
  while (node) {
    if (node.parentElement?.tagName !== 'MARK') {
      textNodes.push(node as Text);
    }
    node = walker.nextNode();
  }

  for (const tNode of textNodes) {
    const val = tNode.nodeValue || '';
    const idx = val.toLowerCase().indexOf(termLower);
    if (idx === -1) continue;
    const before = val.slice(0, idx);
    const matched = val.slice(idx, idx + cleanTerm.length);
    const after = val.slice(idx + cleanTerm.length);
    const frag = document.createDocumentFragment();
    if (before) frag.appendChild(document.createTextNode(before));
    const mark = document.createElement('mark');
    mark.className = severity === 'fail' ? 'ppta-hl-term-fail' : 'ppta-hl-term-warning';
    mark.textContent = matched;
    frag.appendChild(mark);
    if (after) frag.appendChild(document.createTextNode(after));
    tNode.parentNode?.replaceChild(frag, tNode);
    break;
  }
}

export const AnnotatedDocxPreview: React.FC<AnnotatedDocxPreviewProps> = ({
  buffer,
  report,
  fixing,
  onRunAutoFix,
}) => {
  const scrollRef = useRef<HTMLDivElement>(null);
  const hostRef = useRef<HTMLDivElement>(null);
  const styleHostRef = useRef<HTMLDivElement>(null);
  const targetsByCheckRef = useRef<Map<string, MappedTarget[]>>(new Map());
  const activeElementRef = useRef<HTMLElement | null>(null);

  const [rendering, setRendering] = useState(true);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [naturalSize, setNaturalSize] = useState({ w: STANDARD_A4_WIDTH_PX, h: 1123 });
  const [containerWidth, setContainerWidth] = useState(640);
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit');
  const [showMarginGuides, setShowMarginGuides] = useState(true);
  const [isFullscreen, setIsFullscreen] = useState(false);

  const [pageCount, setPageCount] = useState(0);
  const [currentPage, setCurrentPage] = useState(1);

  const [filterMode, setFilterMode] = useState<FilterMode>(() =>
    report.failedCount + report.warningCount > 0 ? 'issues' : 'all',
  );
  const [selectedCheckId, setSelectedCheckId] = useState<string | null>(null);

  useEffect(() => {
    setFilterMode(report.failedCount + report.warningCount > 0 ? 'issues' : 'all');
  }, [report]);
  const [occurrenceIdx, setOccurrenceIdx] = useState(0);
  const [mappedCounts, setMappedCounts] = useState<Record<string, number>>({});
  const [activeCallout, setActiveCallout] = useState<string | null>(null);
  const [hoverNote, setHoverNote] = useState<HoverNoteState | null>(null);

  // Measure left preview pane width for crisp Fit zoom
  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    const update = () => setContainerWidth(Math.max(300, el.clientWidth - 28));
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, [isFullscreen]);

  // Close fullscreen on Escape
  useEffect(() => {
    if (!isFullscreen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsFullscreen(false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isFullscreen]);

  // Render uploaded .docx & annotate offending paragraphs directly on the paper
  useEffect(() => {
    let cancelled = false;
    const host = hostRef.current;
    const styleHost = styleHostRef.current;
    if (!host || !styleHost) return;

    const run = async () => {
      setRendering(true);
      setRenderError(null);
      host.innerHTML = '';
      styleHost.innerHTML = '';
      targetsByCheckRef.current = new Map();
      activeElementRef.current = null;
      setActiveCallout(null);

      try {
        await renderAsync(buffer.slice(0), host, styleHost, {
          className: 'docx-audit',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          breakPages: true,
          useBase64URL: true,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
        });
        if (cancelled) return;

        const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
        setPageCount(sections.length);
        setCurrentPage(1);

        // Index rendered paragraphs for fast matching
        const renderedParas = Array.from(host.querySelectorAll('p')) as HTMLElement[];
        const paraEntries = renderedParas
          .map((el) => ({ el, norm: normalizeText(el.textContent || '') }))
          .filter((entry) => entry.norm.length >= 4);

        const targetsMap = new Map<string, MappedTarget[]>();
        const counts: Record<string, number> = {};

        for (const check of report.checks) {
          if (check.status === 'pass') continue;
          const severity: 'fail' | 'warning' = check.status === 'fail' ? 'fail' : 'warning';
          const findings = check.findings || [];
          const matchedList: MappedTarget[] = [];
          const usedElsForCheck = new Set<HTMLElement>();

          for (const f of findings) {
            let targetEl: HTMLElement | null = null;

            if (f.sectionIndex !== undefined && sections[f.sectionIndex]) {
              targetEl = sections[f.sectionIndex];
            } else if (f.textSnippet) {
              const needle = normalizeText(f.textSnippet);
              const shortNeedle = needle.slice(0, 42);
              const hit =
                paraEntries.find(
                  (pe) => !usedElsForCheck.has(pe.el) && pe.norm.startsWith(shortNeedle),
                ) ||
                paraEntries.find(
                  (pe) => !usedElsForCheck.has(pe.el) && pe.norm.includes(shortNeedle),
                ) ||
                (f.matchTerm
                  ? paraEntries.find(
                      (pe) =>
                        !usedElsForCheck.has(pe.el) &&
                        pe.norm.includes(normalizeText(f.matchTerm!)),
                    )
                  : undefined);
              if (hit) targetEl = hit.el;
            }

            if (targetEl && !usedElsForCheck.has(targetEl)) {
              usedElsForCheck.add(targetEl);
              matchedList.push({ el: targetEl, finding: f, severity });

              if (targetEl.tagName === 'P') {
                // Upgrade warning -> fail if paragraph has both
                if (severity === 'fail') {
                  targetEl.classList.remove('ppta-hl-warning');
                  targetEl.classList.add('ppta-hl-fail');
                } else if (!targetEl.classList.contains('ppta-hl-fail')) {
                  targetEl.classList.add('ppta-hl-warning');
                }
                if (parseFloat(window.getComputedStyle(targetEl).textIndent || '0') < -2) {
                  targetEl.classList.add('ppta-hl-inline');
                }
                const prevIds = (targetEl.dataset.pptaChecks || '').split(',').filter(Boolean);
                if (!prevIds.includes(check.id)) {
                  prevIds.push(check.id);
                  targetEl.dataset.pptaChecks = prevIds.join(',');
                }
                const prevLabels = (targetEl.dataset.pptaLabels || '').split('||').filter(Boolean);
                if (!prevLabels.includes(f.label)) {
                  prevLabels.push(f.label);
                  targetEl.dataset.pptaLabels = prevLabels.join('||');
                }
                if (f.matchTerm) {
                  highlightTermInElement(targetEl, f.matchTerm, severity);
                }
              }
            }
          }

          if (matchedList.length > 0) {
            targetsMap.set(check.id, matchedList);
            counts[check.id] = matchedList.length;
          }
        }

        targetsByCheckRef.current = targetsMap;
        setMappedCounts(counts);

        // Two-way interaction: hover shows instant explanation tooltip; click selects check on the right
        host.onclick = (evt) => {
          const anchor = (evt.target as HTMLElement | null)?.closest?.('a');
          if (anchor) {
            evt.preventDefault();
          }
          const target = (evt.target as HTMLElement | null)?.closest?.('[data-ppta-checks]') as
            | HTMLElement
            | null;
          if (!target) return;
          evt.preventDefault();
          const ids = (target.dataset.pptaChecks || '').split(',').filter(Boolean);
          if (ids.length === 0) return;
          const checkId = ids[0];
          const list = targetsByCheckRef.current.get(checkId) || [];
          const idx = Math.max(0, list.findIndex((m) => m.el === target));
          setHoverNote(null);
          setSelectedCheckId(checkId);
          setOccurrenceIdx(idx);
          focusTargetElement(list[idx]);
        };

        host.onmousemove = (evt) => {
          const target = (evt.target as HTMLElement | null)?.closest?.('[data-ppta-labels]') as
            | HTMLElement
            | null;
          if (!target) {
            setHoverNote(null);
            return;
          }
          const labels = (target.dataset.pptaLabels || '').split('||').filter(Boolean);
          if (labels.length === 0) {
            setHoverNote(null);
            return;
          }
          const tooltipHalfW = 155;
          const x = Math.max(
            tooltipHalfW + 12,
            Math.min(window.innerWidth - tooltipHalfW - 12, evt.clientX),
          );
          const placeBelow = evt.clientY < 160;
          setHoverNote({
            labels: labels.slice(0, 4),
            severity: target.classList.contains('ppta-hl-fail') ? 'fail' : 'warning',
            x,
            y: placeBelow ? evt.clientY + 18 : evt.clientY - 14,
            placeBelow,
          });
        };

        host.onmouseleave = () => {
          setHoverNote(null);
        };

        requestAnimationFrame(() => {
          if (cancelled || !hostRef.current) return;
          const measuredW = Math.max(
            STANDARD_A4_WIDTH_PX,
            ...sections.map((s) => Math.ceil(s.offsetWidth || 0)),
          );
          const measuredH = Math.max(400, hostRef.current.scrollHeight);
          setNaturalSize({ w: measuredW, h: measuredH });
        });
      } catch (err) {
        if (!cancelled) {
          setRenderError(err instanceof Error ? err.message : 'Gagal menampilkan pratinjau dokumen.');
        }
      } finally {
        if (!cancelled) setRendering(false);
      }
    };

    run();
    return () => {
      cancelled = true;
    };
  }, [buffer, report]);

  const focusTargetElement = (target: MappedTarget | undefined) => {
    if (activeElementRef.current) {
      activeElementRef.current.classList.remove('ppta-hl-active', 'ppta-sec-active');
      activeElementRef.current = null;
    }
    if (!target) {
      setActiveCallout(null);
      return;
    }
    const { el, finding } = target;
    if (el.tagName === 'SECTION') {
      el.classList.add('ppta-sec-active');
    } else {
      el.classList.add('ppta-hl-active');
    }
    activeElementRef.current = el;
    setActiveCallout(finding.label);
    const pane = scrollRef.current;
    if (pane) {
      const paneRect = pane.getBoundingClientRect();
      const targetRect = el.getBoundingClientRect();
      const nextTop =
        pane.scrollTop + (targetRect.top - paneRect.top) - Math.max(48, pane.clientHeight * 0.35);
      pane.scrollTop = Math.max(0, nextTop);
    } else {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  };

  const handleSelectCheck = (check: CheckItem, nextIdx = 0) => {
    setSelectedCheckId(check.id);
    const list = targetsByCheckRef.current.get(check.id) || [];
    if (list.length === 0) {
      focusTargetElement(undefined);
      setOccurrenceIdx(0);
      return;
    }
    const safeIdx = ((nextIdx % list.length) + list.length) % list.length;
    setOccurrenceIdx(safeIdx);
    focusTargetElement(list[safeIdx]);
  };

  const jumpToPage = (targetPage1Based: number) => {
    const scrollEl = scrollRef.current;
    const host = hostRef.current;
    if (!scrollEl || !host) return;
    const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
    if (sections.length === 0) return;
    const clamped = Math.max(1, Math.min(sections.length, targetPage1Based));
    setCurrentPage(clamped);
    const sec = sections[clamped - 1];
    const scrollTop = scrollEl.scrollTop;
    const top = sec.getBoundingClientRect().top - scrollEl.getBoundingClientRect().top + scrollTop;
    scrollEl.scrollTop = Math.max(0, top - 10);
  };

  const handleScroll = () => {
    setHoverNote(null);
    const scrollEl = scrollRef.current;
    const host = hostRef.current;
    if (!scrollEl || !host) return;
    const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
    if (sections.length === 0) return;
    const containerTop = scrollEl.getBoundingClientRect().top;
    let activeIdx = 0;
    for (let i = 0; i < sections.length; i++) {
      if (sections[i].getBoundingClientRect().top - containerTop <= 40) {
        activeIdx = i;
      } else {
        break;
      }
    }
    setCurrentPage(activeIdx + 1);
  };

  const fitScale = Math.min(1, Math.max(0.35, containerWidth / STANDARD_A4_WIDTH_PX));
  const effectiveScale = zoomMode === 'fit' ? fitScale : zoomMode;

  const stepZoom = (delta: number) => {
    const base = zoomMode === 'fit' ? fitScale : zoomMode;
    setZoomMode(Number(Math.min(1.5, Math.max(0.4, base + delta)).toFixed(2)));
  };

  const issuesCount = report.failedCount + report.warningCount;
  const filteredChecks = useMemo(() => {
    const sorted = [...report.checks].sort((a, b) => {
      const rank = { fail: 0, warning: 1, pass: 2 };
      return rank[a.status] - rank[b.status];
    });
    if (filterMode === 'issues') return sorted.filter((c) => c.status !== 'pass');
    if (filterMode === 'all') return sorted;
    return sorted.filter((c) => c.status === filterMode);
  }, [report.checks, filterMode]);

  const viewportHeight = isFullscreen ? 'min-h-0 flex-1' : 'h-[640px]';

  return (
    <div
      className={
        isFullscreen
          ? 'fixed inset-0 z-50 flex flex-col bg-slate-900/70 p-3 backdrop-blur-xs sm:p-4'
          : ''
      }
    >
      <div
        className={`grid grid-cols-1 gap-4 lg:grid-cols-12 ${
          isFullscreen
            ? 'min-h-0 flex-1 rounded-2xl border border-slate-200 bg-[#F7F8FA] p-4 shadow-2xl'
            : ''
        }`}
      >
        {/* ================= LEFT: ANNOTATED LIVE .DOCX PREVIEW ================= */}
        <div className="flex min-h-0 flex-col overflow-hidden rounded-2xl border border-slate-200/90 bg-white lg:col-span-7">
          {/* Compact Preview Toolbar */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 bg-slate-50/70 px-3 py-2">
            <div className="flex items-center gap-2 text-[11.5px]">
              {pageCount > 0 && (
                <div className="inline-flex items-center gap-0.5 rounded-lg border border-slate-200 bg-white px-1 py-0.5 font-semibold text-slate-700">
                  <button
                    type="button"
                    onClick={() => jumpToPage(currentPage - 1)}
                    disabled={currentPage <= 1}
                    className="rounded p-0.5 hover:bg-slate-100 disabled:opacity-30"
                    title="Halaman sebelumnya"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" />
                  </button>
                  <span className="px-1.5 tabular-nums">
                    Hal {currentPage} / {pageCount}
                  </span>
                  <button
                    type="button"
                    onClick={() => jumpToPage(currentPage + 1)}
                    disabled={currentPage >= pageCount}
                    className="rounded p-0.5 hover:bg-slate-100 disabled:opacity-30"
                    title="Halaman berikutnya"
                  >
                    <ChevronRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              )}

              <span className="hidden items-center gap-2 text-[11px] text-slate-500 sm:inline-flex">
                <span className="inline-flex items-center gap-1">
                  <span className="h-2.5 w-2.5 rounded-xs bg-rose-400" />
                  Perlu diperbaiki
                </span>
                <span className="inline-flex items-center gap-1">
                  <span className="h-2.5 w-2.5 rounded-xs bg-amber-400" />
                  Peringatan
                </span>
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => setShowMarginGuides((v) => !v)}
                className={`inline-flex items-center gap-1 rounded-lg border px-2 py-1 text-[11.5px] font-semibold transition ${
                  showMarginGuides
                    ? 'border-[#0B2545]/30 bg-[#0B2545]/8 text-[#0B2545]'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-100'
                }`}
              >
                <Ruler className="h-3.5 w-3.5" />
                Margin
              </button>

              <div className="inline-flex items-center gap-0.5 rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold">
                <button
                  type="button"
                  onClick={() => stepZoom(-0.15)}
                  className="rounded p-1 text-slate-600 hover:bg-slate-100"
                  title="Perkecil"
                >
                  <ZoomOut className="h-3.5 w-3.5" />
                </button>
                {(
                  [
                    ['fit', 'Fit'],
                    [0.75, '75%'],
                    [1, '100%'],
                  ] as const
                ).map(([val, label]) => (
                  <button
                    key={String(val)}
                    type="button"
                    onClick={() => setZoomMode(val)}
                    className={`rounded px-1.5 py-0.5 transition ${
                      zoomMode === val
                        ? 'bg-[#0B2545] text-white'
                        : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    {label}
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => stepZoom(0.15)}
                  className="rounded p-1 text-slate-600 hover:bg-slate-100"
                  title="Perbesar"
                >
                  <ZoomIn className="h-3.5 w-3.5" />
                </button>
              </div>

              <button
                type="button"
                onClick={() => setIsFullscreen((v) => !v)}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2 py-1 text-[11.5px] font-semibold text-slate-700 hover:bg-slate-100"
                title={isFullscreen ? 'Tutup layar penuh (Esc)' : 'Layar penuh'}
              >
                {isFullscreen ? (
                  <Minimize2 className="h-3.5 w-3.5" />
                ) : (
                  <Maximize2 className="h-3.5 w-3.5" />
                )}
              </button>
            </div>
          </div>

          {/* Active Highlight Callout Strip */}
          {activeCallout && (
            <div className="flex items-center justify-between gap-2 border-b border-amber-200/70 bg-amber-50/80 px-3.5 py-1.5 text-[12px] font-medium text-amber-950">
              <span className="truncate">{activeCallout}</span>
              <button
                type="button"
                onClick={() => focusTargetElement(undefined)}
                className="shrink-0 text-[11px] font-semibold text-amber-800 hover:underline"
              >
                Tutup sorotan
              </button>
            </div>
          )}

          {/* Paper Canvas */}
          <div
            ref={scrollRef}
            onScroll={handleScroll}
            onMouseLeave={() => setHoverNote(null)}
            className={`docx-compare-pane studio-canvas relative overflow-auto p-3 ${viewportHeight} ${
              showMarginGuides ? 'show-margin-guides' : ''
            }`}
          >
            <div ref={styleHostRef} className="hidden" />

            {rendering && (
              <div className="absolute inset-0 z-10 flex flex-col items-center justify-center gap-2 bg-white/80">
                <Loader2 className="h-6 w-6 animate-spin text-[#0B2545]" />
                <span className="text-[12px] font-semibold text-slate-700">
                  Menyiapkan pratinjau dokumen...
                </span>
              </div>
            )}

            {renderError && (
              <div className="mx-auto my-6 flex max-w-md items-start gap-2 rounded-xl border border-rose-200 bg-rose-50 p-3.5 text-[12px] text-rose-800">
                <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
                <span>{renderError}</span>
              </div>
            )}

            <div
              className="mx-auto"
              style={{
                width: `${Math.round(naturalSize.w * effectiveScale)}px`,
                height: `${Math.round(naturalSize.h * effectiveScale)}px`,
              }}
            >
              <div
                ref={hostRef}
                style={{
                  width: `${naturalSize.w}px`,
                  transform: `scale(${effectiveScale})`,
                  transformOrigin: 'top left',
                }}
              />
            </div>
          </div>
        </div>

        {/* ================= RIGHT: INTERACTIVE ISSUE INSPECTOR ================= */}
        <div className="flex min-h-0 flex-col overflow-hidden rounded-2xl border border-slate-200/90 bg-white lg:col-span-5">
          {/* Score + Primary CTA Header */}
          <div className="border-b border-slate-100 p-4">
            <div className="flex items-center gap-3.5">
              <ScoreRing score={report.overallScore} size={72} strokeWidth={7} />
              <div className="min-w-0 flex-1">
                <div className="text-[14.5px] font-bold text-slate-900">{report.grade}</div>
                <div className="mt-1 flex flex-wrap items-center gap-1.5 text-[11.5px] font-semibold">
                  <span className="rounded bg-rose-50 px-1.5 py-0.5 text-rose-700">
                    {report.failedCount} perlu diperbaiki
                  </span>
                  <span className="rounded bg-amber-50 px-1.5 py-0.5 text-amber-800">
                    {report.warningCount} peringatan
                  </span>
                  <span className="rounded bg-teal-50 px-1.5 py-0.5 text-teal-800">
                    {report.passedCount} lulus
                  </span>
                </div>
                <div className="mt-1.5 truncate text-[11.5px] text-slate-500">
                  {report.stats.detectedPaper} · {report.stats.detectedFonts[0] || '-'} ·{' '}
                  {report.stats.wordCount.toLocaleString('id-ID')} kata
                </div>
              </div>
            </div>

            {report.autoFixableCount > 0 && (
              <button
                type="button"
                onClick={onRunAutoFix}
                disabled={fixing}
                className="mt-3.5 inline-flex w-full items-center justify-center gap-1.5 rounded-xl bg-[#0F766E] px-4 py-2.5 text-[13px] font-semibold text-white transition hover:bg-[#0B5D56] disabled:opacity-50"
              >
                {fixing ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Wand2 className="h-4 w-4" />
                )}
                {fixing
                  ? 'Sedang merapikan...'
                  : `Rapikan ${report.autoFixableCount} Hal Otomatis`}
              </button>
            )}

            {/* Filter Pills */}
            <div className="mt-3 flex flex-wrap gap-1 rounded-lg bg-slate-100 p-1">
              {(
                [
                  ['issues', `Temuan (${issuesCount})`],
                  ['fail', `Perlu Diperbaiki (${report.failedCount})`],
                  ['warning', `Peringatan (${report.warningCount})`],
                  ['pass', `Lulus (${report.passedCount})`],
                  ['all', `Semua`],
                ] as const
              ).map(([val, label]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => setFilterMode(val)}
                  className={`rounded-md px-2.5 py-1 text-[11.5px] font-semibold transition ${
                    filterMode === val
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-500 hover:text-slate-800'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          {/* Scrollable Click-to-Jump Issue List */}
          <div
            className={`divide-y divide-slate-100 overflow-y-auto ${
              isFullscreen ? 'min-h-0 flex-1' : 'h-[500px]'
            }`}
          >
            {filteredChecks.length === 0 ? (
              <div className="p-6 text-center text-[12.5px] text-slate-500">
                Tidak ada temuan pada filter ini.
              </div>
            ) : (
              filteredChecks.map((item) => {
                const isSelected = selectedCheckId === item.id;
                const spotCount = mappedCounts[item.id] || 0;
                return (
                  <div
                    key={item.id}
                    onClick={() => handleSelectCheck(item, 0)}
                    className={`cursor-pointer px-4 py-3 transition ${
                      isSelected
                        ? 'bg-[#0B2545]/[0.05] ring-1 ring-inset ring-[#0B2545]/20'
                        : 'hover:bg-slate-50/90'
                    }`}
                  >
                    <div className="flex items-start gap-2.5">
                      <div className="mt-0.5 shrink-0">
                        {item.status === 'pass' && (
                          <CheckCircle2 className="h-4 w-4 text-teal-600" />
                        )}
                        {item.status === 'warning' && (
                          <AlertTriangle className="h-4 w-4 text-amber-500" />
                        )}
                        {item.status === 'fail' && (
                          <AlertCircle className="h-4 w-4 text-rose-600" />
                        )}
                      </div>

                      <div className="min-w-0 flex-1">
                        <div className="flex items-start justify-between gap-2">
                          <h3 className="text-[12.5px] font-semibold leading-snug text-slate-900">
                            {item.title}
                          </h3>
                          {spotCount > 0 && (
                            <div
                              className="inline-flex shrink-0 items-center gap-0.5 rounded-md border border-slate-200 bg-white px-1 py-0.5 text-[10.5px] font-bold text-slate-700"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {spotCount > 1 && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    handleSelectCheck(item, isSelected ? occurrenceIdx - 1 : 0)
                                  }
                                  className="rounded p-0.5 hover:bg-slate-100"
                                  title="Temuan sebelumnya"
                                >
                                  <ChevronLeft className="h-3 w-3" />
                                </button>
                              )}
                              <span className="px-1 tabular-nums">
                                {isSelected ? `${occurrenceIdx + 1}/${spotCount}` : `${spotCount} titik`}
                              </span>
                              {spotCount > 1 && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    handleSelectCheck(item, isSelected ? occurrenceIdx + 1 : 0)
                                  }
                                  className="rounded p-0.5 hover:bg-slate-100"
                                  title="Temuan berikutnya"
                                >
                                  <ChevronRight className="h-3 w-3" />
                                </button>
                              )}
                            </div>
                          )}
                        </div>

                        <p className="mt-1 text-[11.5px] text-slate-500">{item.actual}</p>

                        {item.autoFixable && item.status !== 'pass' && (
                          <span className="mt-1.5 inline-block rounded bg-[#0B2545]/8 px-1.5 py-0.5 text-[10.5px] font-semibold text-[#0B2545]">
                            Bisa dirapikan otomatis
                          </span>
                        )}

                        {isSelected && item.status !== 'pass' && (
                          <div className="mt-2 space-y-1.5 border-t border-slate-200/70 pt-2 text-[11.5px]">
                            <div className="text-slate-600">
                              <span className="font-semibold text-slate-800">Standar: </span>
                              {item.expected}
                            </div>
                            <div className="text-slate-600">
                              <span className="font-semibold text-slate-800">Saran: </span>
                              {item.recommendation}
                            </div>
                            {item.samples && item.samples.length > 0 && (
                              <ul className="space-y-0.5 rounded-lg bg-slate-50 px-2.5 py-1.5 text-[11px] text-slate-600">
                                {item.samples.slice(0, 4).map((s, idx) => (
                                  <li key={idx}>• {s}</li>
                                ))}
                              </ul>
                            )}
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </div>
      </div>

      {/* Instant Floating Hover Tooltip on Highlighted Issues (rendered via portal to body) */}
      {hoverNote &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="pointer-events-none fixed z-[9999] w-[300px] rounded-xl border border-slate-700/80 bg-[#0B2545] px-3.5 py-2.5 text-white shadow-xl"
            style={{
              left: `${hoverNote.x}px`,
              top: `${hoverNote.y}px`,
              transform: hoverNote.placeBelow ? 'translate(-50%, 0)' : 'translate(-50%, -100%)',
            }}
          >
            <div className="flex items-center gap-1.5 text-[10.5px] font-bold uppercase tracking-wider">
              <span
                className={`h-2 w-2 rounded-full ${
                  hoverNote.severity === 'fail' ? 'bg-rose-400' : 'bg-amber-400'
                }`}
              />
              <span className={hoverNote.severity === 'fail' ? 'text-rose-200' : 'text-amber-200'}>
                {hoverNote.severity === 'fail' ? 'Perlu diperbaiki' : 'Peringatan'}
              </span>
            </div>
            <ul className="mt-1.5 space-y-0.5 text-[11.5px] leading-snug text-white/95">
              {hoverNote.labels.map((lbl, idx) => (
                <li key={idx}>• {lbl}</li>
              ))}
            </ul>
            <div className="mt-1.5 text-[10px] text-white/60">Klik untuk buka detail di kanan</div>
          </div>,
          document.body,
        )}
    </div>
  );
};
