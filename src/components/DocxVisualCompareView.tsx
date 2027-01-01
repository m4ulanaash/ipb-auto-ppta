import React, { useCallback, useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { renderAsync } from 'docx-preview';
import {
  AlertCircle,
  ChevronLeft,
  ChevronRight,
  FileText,
  Highlighter,
  Link2,
  Link2Off,
  Loader2,
  Maximize2,
  Minimize2,
  Ruler,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { computeWordDiff } from '../engine/diffUtils';
import { prepareDocxBufferForWebPreview } from '../engine/docxPreviewHelper';
import type { DiffTag, ParagraphTextDiff } from '../engine/pptaFormatter';
import { WasmPdfPreviewPane } from './WasmPdfPreviewPane';

const DIFF_TAG_LABELS: Record<DiffTag, string> = {
  chapter: 'Judul Bab',
  citation: 'Sitasi CSE',
  supplement4: 'Angka & Satuan',
  eyd: 'EYD V',
  caption: 'Judul Tabel/Gambar',
  spacing: 'Spasi Ganda',
  format: 'Font & Tata Letak',
};

const EMPTY_TEXT_DIFFS: ParagraphTextDiff[] = [];

interface HoverDiffState {
  diffIdx: number;
  x: number;
  y: number;
  placeBelow: boolean;
}

interface DocxVisualCompareViewProps {
  beforeBuffer?: ArrayBuffer | null;
  beforeRawText?: string;
  afterBlob: Blob;
  beforeLabel?: string;
  afterLabel?: string;
  beforeMeta?: string;
  afterMeta?: string;
  textDiffs?: ParagraphTextDiff[];
}

type ZoomMode = 'fit' | number;

function normalizeForMatch(s: string): string {
  return s.replace(/\s+/g, ' ').trim().toLowerCase();
}

function highlightPhraseInParagraph(
  el: HTMLElement,
  phrase: string,
  markClass: 'ppta-hl-term-fail' | 'ppta-hl-term-add',
): void {
  const clean = phrase.replace(/\s+/g, ' ').trim();
  if (clean.length < 2) return;
  const targetLower = clean.toLowerCase();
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
    const idx = val.toLowerCase().indexOf(targetLower);
    if (idx === -1) continue;
    const before = val.slice(0, idx);
    const matched = val.slice(idx, idx + clean.length);
    const after = val.slice(idx + clean.length);
    const frag = document.createDocumentFragment();
    if (before) frag.appendChild(document.createTextNode(before));
    const mark = document.createElement('mark');
    mark.className = markClass;
    mark.textContent = matched;
    frag.appendChild(mark);
    if (after) frag.appendChild(document.createTextNode(after));
    tNode.parentNode?.replaceChild(frag, tNode);
    break;
  }
}

interface SingleDocxPaneProps {
  data: ArrayBuffer | Blob | null;
  rawTextFallback?: string;
  classNamePrefix: 'docx-before' | 'docx-after';
  variant: 'before' | 'after';
  title: string;
  fileName?: string;
  metaText?: string;
  zoomMode: ZoomMode;
  showMarginGuides: boolean;
  showDiffHighlights: boolean;
  textDiffs?: ParagraphTextDiff[];
  scrollRef: React.RefObject<HTMLDivElement | null>;
  onScroll: () => void;
  onPageCountChange?: (count: number) => void;
  onDiffNodesMapped?: (nodes: (HTMLElement | null)[]) => void;
  onSelectDiffIndex?: (diffIndex: number) => void;
  onHoverDiff?: (state: HoverDiffState | null) => void;
  viewportHeightClass: string;
}

const SingleDocxPane: React.FC<SingleDocxPaneProps> = ({
  data,
  rawTextFallback,
  classNamePrefix,
  variant,
  title,
  fileName,
  metaText,
  zoomMode,
  showMarginGuides,
  showDiffHighlights,
  textDiffs,
  scrollRef,
  onScroll,
  onPageCountChange,
  onDiffNodesMapped,
  onSelectDiffIndex,
  onHoverDiff,
  viewportHeightClass,
}) => {
  const hostRef = useRef<HTMLDivElement>(null);
  const styleHostRef = useRef<HTMLDivElement>(null);
  const [rendering, setRendering] = useState(false);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [pageCount, setPageCount] = useState<number>(0);
  const [paneWidth, setPaneWidth] = useState<number>(560);
  const [naturalSize, setNaturalSize] = useState<{ w: number; h: number }>({ w: 800, h: 1123 });

  const measureRendered = useCallback(() => {
    const host = hostRef.current;
    if (!host) return;
    const sections = host.querySelectorAll('section');
    setPageCount(sections.length);
    onPageCountChange?.(sections.length);
    let maxSectionW = 794;
    sections.forEach((sec) => {
      const w = (sec as HTMLElement).offsetWidth;
      if (w > maxSectionW) maxSectionW = w;
    });
    const wrapper = host.firstElementChild as HTMLElement | null;
    const h = wrapper ? wrapper.scrollHeight : host.scrollHeight;
    if (h > 0) {
      setNaturalSize({ w: maxSectionW + 32, h: h + 16 });
    }
  }, [onPageCountChange]);

  // Track viewport width for crisp Auto-Fit scaling
  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const updateWidth = () => {
      if (el.clientWidth > 0) setPaneWidth(el.clientWidth);
    };
    updateWidth();
    const ro = new ResizeObserver(updateWidth);
    ro.observe(el);
    return () => ro.disconnect();
  }, [scrollRef]);

  // Render actual OOXML .docx via docx-preview with isolated classNamePrefix
  useEffect(() => {
    if (!data) {
      setPageCount(0);
      setRenderError(null);
      return;
    }
    const host = hostRef.current;
    const styleHost = styleHostRef.current;
    if (!host || !styleHost) return;

    let cancelled = false;
    setRendering(true);
    setRenderError(null);
    host.innerHTML = '';
    styleHost.innerHTML = '';

    // Clone buffer safely so JSZip inside docx-preview never mutates caller's ArrayBuffer
    const prepareInput = async () => {
      if (data instanceof Blob) {
        return data.arrayBuffer();
      }
      return data.slice(0);
    };

    prepareInput()
      .then(async (buf) => {
        if (cancelled) return;
        const previewBuf = await prepareDocxBufferForWebPreview(buf);
        if (cancelled) return;
        return renderAsync(previewBuf, host, styleHost, {
          className: classNamePrefix,
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          breakPages: true,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
          renderEndnotes: true,
          useBase64URL: true,
          experimental: false,
        });
      })
      .then(() => {
        if (cancelled) return;

        // Annotate changed paragraphs & exact modified words directly on the rendered A4 paper
        if (textDiffs && textDiffs.length > 0) {
          const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
          const paras = Array.from(host.querySelectorAll('p')) as HTMLElement[];
          const indexed = paras
            .map((el, domIdx) => {
              const sec = el.closest('section') as HTMLElement | null;
              const pageNum = sec ? sections.indexOf(sec) + 1 : 0;
              return { el, domIdx, pageNum, norm: normalizeForMatch(el.textContent || '') };
            })
            .filter((p) => p.norm.length >= 2);
          const used = new Set<HTMLElement>();
          const mappedNodes: (HTMLElement | null)[] = new Array(textDiffs.length).fill(null);

          textDiffs.forEach((td, diffIdx) => {
            const rawStr = variant === 'before' ? td.before : td.after;
            const needle = normalizeForMatch(rawStr);
            if (!needle) return;
            const prefix = needle.slice(0, Math.min(48, needle.length));

            // Prefer closest DOM paragraph index if multiple paragraphs share identical normalized text
            const pickClosest = (candidates: typeof indexed) => {
              if (candidates.length === 0) return undefined;
              if (candidates.length === 1) return candidates[0];
              const targetIdx = td.paragraphIndex - 1;
              return candidates.reduce((best, cur) =>
                Math.abs(cur.domIdx - targetIdx) < Math.abs(best.domIdx - targetIdx) ? cur : best,
              );
            };

            const hit =
              pickClosest(indexed.filter((p) => !used.has(p.el) && p.norm === needle)) ||
              pickClosest(indexed.filter((p) => !used.has(p.el) && p.norm.startsWith(prefix))) ||
              pickClosest(indexed.filter((p) => !used.has(p.el) && p.norm.includes(prefix)));
            if (!hit) return;

            used.add(hit.el);
            mappedNodes[diffIdx] = hit.el;
            hit.el.classList.add(variant === 'before' ? 'ppta-diff-before' : 'ppta-diff-after');
            if (parseFloat(window.getComputedStyle(hit.el).textIndent || '0') < -2) {
              hit.el.classList.add('ppta-hl-inline');
            }
            hit.el.dataset.pptaDiffIdx = String(diffIdx);
            if (hit.pageNum > 0) {
              hit.el.dataset.pptaPage = String(hit.pageNum);
            }

            if (td.before !== td.after) {
              const chunks = computeWordDiff(td.before, td.after);
              const targetType = variant === 'before' ? 'remove' : 'add';
              const markCls = variant === 'before' ? 'ppta-hl-term-fail' : 'ppta-hl-term-add';
              const marked = new Set<string>();
              for (const ch of chunks) {
                if (ch.type !== targetType) continue;
                const token = ch.text.trim();
                if (token.length < 2 || marked.has(token.toLowerCase())) continue;
                marked.add(token.toLowerCase());
                highlightPhraseInParagraph(hit.el, token, markCls);
              }
            }
          });

          onDiffNodesMapped?.(mappedNodes);

          host.onclick = (evt) => {
            const anchor = (evt.target as HTMLElement | null)?.closest?.('a');
            if (anchor) {
              evt.preventDefault();
            }
            const target = (evt.target as HTMLElement | null)?.closest?.('[data-ppta-diff-idx]') as
              | HTMLElement
              | null;
            if (!target) return;
            evt.preventDefault();
            const idx = Number(target.dataset.pptaDiffIdx);
            if (!Number.isNaN(idx)) {
              onHoverDiff?.(null);
              onSelectDiffIndex?.(idx);
            }
          };

          host.onmousemove = (evt) => {
            const target = (evt.target as HTMLElement | null)?.closest?.('[data-ppta-diff-idx]') as
              | HTMLElement
              | null;
            if (!target) {
              onHoverDiff?.(null);
              return;
            }
            const idx = Number(target.dataset.pptaDiffIdx);
            if (Number.isNaN(idx)) {
              onHoverDiff?.(null);
              return;
            }
            const tooltipHalfW = 160;
            const x = Math.max(
              tooltipHalfW + 12,
              Math.min(window.innerWidth - tooltipHalfW - 12, evt.clientX),
            );
            const placeBelow = evt.clientY < 160;
            onHoverDiff?.({
              diffIdx: idx,
              x,
              y: placeBelow ? evt.clientY + 18 : evt.clientY - 14,
              placeBelow,
            });
          };

          host.onmouseleave = () => {
            onHoverDiff?.(null);
          };
        } else {
          onDiffNodesMapped?.([]);
          host.onclick = (evt) => {
            const anchor = (evt.target as HTMLElement | null)?.closest?.('a');
            if (anchor) {
              evt.preventDefault();
            }
          };
        }

        // Wait one paint frame so browser computes exact section dimensions
        requestAnimationFrame(() => {
          if (!cancelled) {
            measureRendered();
            setRendering(false);
          }
        });
      })
      .catch((err) => {
        if (cancelled) return;
        setRenderError(
          err instanceof Error ? err.message : 'Gagal menampilkan pratinjau cetak dokumen.',
        );
        setRendering(false);
      });

    return () => {
      cancelled = true;
    };
  }, [
    data,
    classNamePrefix,
    variant,
    textDiffs,
    measureRendered,
    onDiffNodesMapped,
    onSelectDiffIndex,
    onHoverDiff,
  ]);

  // Re-measure if images finish loading inside the rendered docx
  useEffect(() => {
    const host = hostRef.current;
    if (!host || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => measureRendered());
    ro.observe(host);
    return () => ro.disconnect();
  }, [measureRendered]);

  const effectiveScale =
    zoomMode === 'fit'
      ? Math.max(0.32, Math.min(1, (paneWidth - 28) / 826))
      : zoomMode;

  const isBefore = variant === 'before';

  return (
    <div
      className={`flex min-w-0 flex-col overflow-hidden rounded-xl border ${
        isBefore ? 'border-rose-200/80 bg-white' : 'border-teal-200/80 bg-white'
      }`}
    >
      {/* Pane Header */}
      <div
        className={`flex flex-wrap items-center justify-between gap-2 border-b px-3.5 py-2.5 ${
          isBefore
            ? 'border-rose-100 bg-rose-50/55'
            : 'border-teal-100 bg-teal-50/55'
        }`}
      >
        <div className="min-w-0">
          <div className="flex items-center gap-2">
            <span
              className={`h-2 w-2 shrink-0 rounded-full ${
                isBefore ? 'bg-rose-500' : 'bg-teal-600'
              }`}
            />
            <span
              className={`text-[12px] font-bold uppercase tracking-wider ${
                isBefore ? 'text-rose-800' : 'text-teal-900'
              }`}
            >
              {title}
            </span>
            {pageCount > 0 && (
              <span className="rounded bg-white/90 px-1.5 py-0.5 text-[10.5px] font-semibold text-slate-600 ring-1 ring-slate-200/80">
                {pageCount} hal
              </span>
            )}
          </div>
          {(fileName || metaText) && (
            <p className="mt-0.5 truncate text-[11px] text-slate-500">
              {fileName && <span className="font-semibold text-slate-700">{fileName}</span>}
              {fileName && metaText && ' • '}
              {metaText}
            </p>
          )}
        </div>
        <span className="rounded-md bg-white/80 px-2 py-0.5 font-mono text-[10.5px] font-semibold text-slate-500 ring-1 ring-slate-200/70">
          {Math.round(effectiveScale * 100)}%
        </span>
      </div>

      {/* Scrollable Print Canvas */}
      <div
        ref={scrollRef}
        onScroll={onScroll}
        onMouseLeave={() => onHoverDiff?.(null)}
        className={`docx-compare-pane studio-canvas relative overflow-auto p-3 ${viewportHeightClass} ${
          isBefore ? 'is-before' : 'is-after'
        } ${showMarginGuides ? 'show-margin-guides' : ''} ${
          showDiffHighlights ? 'show-diff-highlights' : ''
        }`}
      >
        <div ref={styleHostRef} className="hidden" />

        {!data && rawTextFallback !== undefined ? (
          <div className="mx-auto max-w-xl rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
              Teks / Markdown Asli (Belum Berformat .docx)
            </div>
            <pre className="whitespace-pre-wrap break-words [overflow-wrap:anywhere] font-mono text-[12px] leading-relaxed text-slate-700">
              {rawTextFallback}
            </pre>
          </div>
        ) : (
          <>
            {rendering && (
              <div className="absolute inset-0 z-10 flex flex-col items-center justify-center gap-2 bg-white/75 backdrop-blur-[1px]">
                <Loader2 className="h-6 w-6 animate-spin text-[#0B2545]" />
                <span className="text-[12px] font-semibold text-slate-700">
                  Merender halaman cetak .docx...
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
          </>
        )}
      </div>
    </div>
  );
};

export const DocxVisualCompareView: React.FC<DocxVisualCompareViewProps> = ({
  beforeBuffer,
  beforeRawText,
  afterBlob,
  beforeLabel,
  afterLabel,
  beforeMeta,
  afterMeta,
  textDiffs = EMPTY_TEXT_DIFFS,
}) => {
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit');
  const [syncScroll, setSyncScroll] = useState<boolean>(true);
  const [showMarginGuides, setShowMarginGuides] = useState<boolean>(true);
  const [showDiffHighlights, setShowDiffHighlights] = useState<boolean>(true);
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);
  const [leftPages, setLeftPages] = useState<number>(0);
  const [rightPages, setRightPages] = useState<number>(0);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [activeDiffIdx, setActiveDiffIdx] = useState<number | null>(null);
  const [matchedDiffIndices, setMatchedDiffIndices] = useState<number[]>([]);
  const [diffPagesMap, setDiffPagesMap] = useState<Record<number, number>>({});
  const [listFilter, setListFilter] = useState<'all' | 'text' | 'format'>('all');
  const [hoverDiff, setHoverDiff] = useState<HoverDiffState | null>(null);
  const [previewEngine, setPreviewEngine] = useState<'fast' | 'pdf'>('fast');
  const [afterBuffer, setAfterBuffer] = useState<ArrayBuffer | null>(null);
  const [pdfLeftPageInfo, setPdfLeftPageInfo] = useState({ currentPage: 1, totalPages: 0 });
  const [pdfRightPageInfo, setPdfRightPageInfo] = useState({ currentPage: 1, totalPages: 0 });
  const [pdfJumpReq, setPdfJumpReq] = useState<{ page: number; seq: number } | null>(null);
  const pdfLeftScrollRef = useRef<HTMLDivElement>(null);
  const pdfRightScrollRef = useRef<HTMLDivElement>(null);
  const pdfSyncLockRef = useRef<'left' | 'right' | null>(null);

  useEffect(() => {
    let alive = true;
    afterBlob.arrayBuffer().then((ab) => {
      if (alive) setAfterBuffer(ab);
    });
    return () => {
      alive = false;
    };
  }, [afterBlob]);

  const handlePdfScrollSync = (source: 'left' | 'right') => {
    if (!syncScroll) return;
    if (pdfSyncLockRef.current && pdfSyncLockRef.current !== source) return;
    const src = source === 'left' ? pdfLeftScrollRef.current : pdfRightScrollRef.current;
    const dst = source === 'left' ? pdfRightScrollRef.current : pdfLeftScrollRef.current;
    if (!src || !dst) return;
    pdfSyncLockRef.current = source;
    const srcMax = Math.max(1, src.scrollHeight - src.clientHeight);
    const dstMax = Math.max(1, dst.scrollHeight - dst.clientHeight);
    dst.scrollTop = (src.scrollTop / srcMax) * dstMax;
    requestAnimationFrame(() => {
      pdfSyncLockRef.current = null;
    });
  };

  const leftScrollRef = useRef<HTMLDivElement>(null);
  const rightScrollRef = useRef<HTMLDivElement>(null);
  const leftDiffNodesRef = useRef<(HTMLElement | null)[]>([]);
  const rightDiffNodesRef = useRef<(HTMLElement | null)[]>([]);
  const syncingSourceRef = useRef<'left' | 'right' | 'programmatic' | null>(null);
  const programmaticTimerRef = useRef<number | null>(null);
  const recenterTimerRef = useRef<number | null>(null);

  const recomputeMatchedIndices = useCallback(() => {
    const len = Math.max(leftDiffNodesRef.current.length, rightDiffNodesRef.current.length);
    const idxs: number[] = [];
    const pages: Record<number, number> = {};
    for (let i = 0; i < len; i++) {
      const lEl = leftDiffNodesRef.current[i];
      const rEl = rightDiffNodesRef.current[i];
      if (lEl || rEl) {
        idxs.push(i);
        const pNum = Number(rEl?.dataset.pptaPage || lEl?.dataset.pptaPage || 0);
        if (pNum > 0) pages[i] = pNum;
      }
    }
    setMatchedDiffIndices(idxs);
    setDiffPagesMap(pages);
  }, []);

  const handleLeftDiffNodesMapped = useCallback(
    (nodes: (HTMLElement | null)[]) => {
      leftDiffNodesRef.current = nodes;
      recomputeMatchedIndices();
    },
    [recomputeMatchedIndices],
  );

  const handleRightDiffNodesMapped = useCallback(
    (nodes: (HTMLElement | null)[]) => {
      rightDiffNodesRef.current = nodes;
      recomputeMatchedIndices();
    },
    [recomputeMatchedIndices],
  );

  const scrollBothToDiff = useCallback((diffIdx: number) => {
    const leftEl = leftDiffNodesRef.current[diffIdx];
    const rightEl = rightDiffNodesRef.current[diffIdx];
    const leftPane = leftScrollRef.current;
    const rightPane = rightScrollRef.current;

    // Lock scroll-sync completely so left/right panes never fight each other during jump
    syncingSourceRef.current = 'programmatic';
    if (programmaticTimerRef.current !== null) {
      window.clearTimeout(programmaticTimerRef.current);
    }

    const centerInPane = (pane: HTMLDivElement | null, target: HTMLElement | null) => {
      if (!pane || !target) return;
      const focusNode = (target.querySelector('mark') as HTMLElement | null) || target;
      const paneRect = pane.getBoundingClientRect();
      const targetRect = focusNode.getBoundingClientRect();
      const nextTop =
        pane.scrollTop + (targetRect.top - paneRect.top) - Math.max(48, pane.clientHeight * 0.35);
      pane.scrollTop = Math.max(0, nextTop);
    };

    centerInPane(leftPane, leftEl);
    centerInPane(rightPane, rightEl);

    const mappedPage = Number(rightEl?.dataset.pptaPage || leftEl?.dataset.pptaPage || 0);
    if (mappedPage > 0) {
      setCurrentPage(mappedPage);
    }

    programmaticTimerRef.current = window.setTimeout(() => {
      syncingSourceRef.current = null;
      programmaticTimerRef.current = null;
    }, 180);
  }, []);

  const focusDiffPair = useCallback(
    (diffIdx: number | null) => {
      for (const el of leftDiffNodesRef.current) el?.classList.remove('ppta-hl-active');
      for (const el of rightDiffNodesRef.current) el?.classList.remove('ppta-hl-active');
      if (recenterTimerRef.current !== null) {
        window.clearTimeout(recenterTimerRef.current);
        recenterTimerRef.current = null;
      }

      setActiveDiffIdx(diffIdx);
      if (diffIdx === null) return;

      setShowDiffHighlights(true);
      const leftEl = leftDiffNodesRef.current[diffIdx];
      const rightEl = rightDiffNodesRef.current[diffIdx];
      if (leftEl) leftEl.classList.add('ppta-hl-active');
      if (rightEl) rightEl.classList.add('ppta-hl-active');

      // Jump immediately, then re-center once after layout/ResizeObserver settles (e.g. when right panel opens)
      requestAnimationFrame(() => scrollBothToDiff(diffIdx));
      recenterTimerRef.current = window.setTimeout(() => {
        scrollBothToDiff(diffIdx);
        recenterTimerRef.current = null;
      }, 140);
    },
    [scrollBothToDiff],
  );

  const stepActiveDiff = (delta: number) => {
    if (matchedDiffIndices.length === 0) return;
    if (activeDiffIdx === null) {
      focusDiffPair(matchedDiffIndices[0]);
      return;
    }
    const curPos = matchedDiffIndices.indexOf(activeDiffIdx);
    const nextPos =
      curPos === -1
        ? 0
        : (curPos + delta + matchedDiffIndices.length) % matchedDiffIndices.length;
    focusDiffPair(matchedDiffIndices[nextPos]);
  };

  const totalNavPages = Math.max(leftPages, rightPages);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (activeDiffIdx !== null) {
          focusDiffPair(null);
        } else if (isFullscreen) {
          setIsFullscreen(false);
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isFullscreen, activeDiffIdx, focusDiffPair]);

  const getSectionMetrics = (scrollEl: HTMLElement) => {
    const sections = Array.from(scrollEl.querySelectorAll('section')) as HTMLElement[];
    if (sections.length === 0) return [];
    const scrollRectTop = scrollEl.getBoundingClientRect().top;
    const scrollTop = scrollEl.scrollTop;
    return sections.map((sec) => {
      const r = sec.getBoundingClientRect();
      return {
        top: r.top - scrollRectTop + scrollTop,
        height: Math.max(1, r.height),
      };
    });
  };

  const jumpBothToPage = (targetPage1Based: number) => {
    const maxP = Math.max(1, totalNavPages);
    const clamped = Math.max(1, Math.min(maxP, targetPage1Based));
    setCurrentPage(clamped);
    syncingSourceRef.current = 'programmatic';
    if (programmaticTimerRef.current !== null) {
      window.clearTimeout(programmaticTimerRef.current);
    }

    const scrollPaneToIdx = (el: HTMLDivElement | null, idx: number) => {
      if (!el) return;
      const metrics = getSectionMetrics(el);
      if (metrics.length === 0) return;
      const safeIdx = Math.min(idx, metrics.length - 1);
      el.scrollTop = Math.max(0, metrics[safeIdx].top - 10);
    };

    scrollPaneToIdx(leftScrollRef.current, clamped - 1);
    scrollPaneToIdx(rightScrollRef.current, clamped - 1);
    programmaticTimerRef.current = window.setTimeout(() => {
      syncingSourceRef.current = null;
      programmaticTimerRef.current = null;
    }, 120);
  };

  const handleScrollSync = (source: 'left' | 'right') => {
    setHoverDiff(null);
    if (syncingSourceRef.current === 'programmatic') return;
    if (syncingSourceRef.current && syncingSourceRef.current !== source) return;

    const srcEl = source === 'left' ? leftScrollRef.current : rightScrollRef.current;
    const dstEl = source === 'left' ? rightScrollRef.current : leftScrollRef.current;
    if (!srcEl) return;

    const srcMetrics = getSectionMetrics(srcEl);
    if (srcMetrics.length > 0) {
      // Find active page index whose top edge is at or just above the scroll top (+16px tolerance)
      const probeY = srcEl.scrollTop + 16;
      let activeIdx = 0;
      for (let i = 0; i < srcMetrics.length; i++) {
        if (srcMetrics[i].top <= probeY) activeIdx = i;
        else break;
      }
      if (activeIdx + 1 !== currentPage) setCurrentPage(activeIdx + 1);

      if (syncScroll && dstEl) {
        const dstMetrics = getSectionMetrics(dstEl);
        if (dstMetrics.length > 0) {
          syncingSourceRef.current = source;

          const srcStart = srcMetrics[activeIdx].top - 10;
          const srcSpan =
            activeIdx + 1 < srcMetrics.length
              ? Math.max(1, srcMetrics[activeIdx + 1].top - srcMetrics[activeIdx].top)
              : srcMetrics[activeIdx].height;
          const withinPageFrac = Math.max(0, Math.min(1, (srcEl.scrollTop - srcStart) / srcSpan));

          const dstIdx = Math.min(activeIdx, dstMetrics.length - 1);
          const dstStart = dstMetrics[dstIdx].top - 10;
          const dstSpan =
            dstIdx + 1 < dstMetrics.length
              ? Math.max(1, dstMetrics[dstIdx + 1].top - dstMetrics[dstIdx].top)
              : dstMetrics[dstIdx].height;

          dstEl.scrollTop = Math.max(0, dstStart + withinPageFrac * dstSpan);

          const srcMaxX = srcEl.scrollWidth - srcEl.clientWidth;
          const dstMaxX = dstEl.scrollWidth - dstEl.clientWidth;
          if (srcMaxX > 0 && dstMaxX > 0) {
            dstEl.scrollLeft = (srcEl.scrollLeft / srcMaxX) * dstMaxX;
          }

          requestAnimationFrame(() => {
            syncingSourceRef.current = null;
          });
          return;
        }
      }
    }

    // Fallback proportional sync when one pane is plain text (no <section> pages)
    if (!syncScroll || !dstEl) return;
    syncingSourceRef.current = source;
    const srcMaxY = Math.max(1, srcEl.scrollHeight - srcEl.clientHeight);
    const dstMaxY = Math.max(0, dstEl.scrollHeight - dstEl.clientHeight);
    dstEl.scrollTop = (srcEl.scrollTop / srcMaxY) * dstMaxY;
    requestAnimationFrame(() => {
      syncingSourceRef.current = null;
    });
  };

  const stepZoom = (delta: number) => {
    const base = zoomMode === 'fit' ? 0.75 : zoomMode;
    const next = Math.max(0.4, Math.min(1.5, Number((base + delta).toFixed(2))));
    setZoomMode(next);
  };

  const activeDiffObj = activeDiffIdx !== null ? textDiffs[activeDiffIdx] : null;
  const activeDiffPos =
    activeDiffIdx !== null ? matchedDiffIndices.indexOf(activeDiffIdx) + 1 : 0;

  const toolbar = (
    <div className="space-y-2">
      <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200/80 bg-slate-50/80 px-3 py-2">
        <div className="flex flex-wrap items-center gap-2.5 text-[11.5px] text-slate-600">
          {/* Preview Engine Switcher */}
          <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold">
            <button
              type="button"
              onClick={() => setPreviewEngine('fast')}
              className={`rounded px-2 py-0.5 transition ${
                previewEngine === 'fast'
                  ? 'bg-[#0B2545] text-white'
                  : 'text-slate-600 hover:bg-slate-100'
              }`}
              title="Pratinjau cepat dengan sorotan perubahan teks"
            >
              Sorotan Diff
            </button>
            <button
              type="button"
              onClick={() => setPreviewEngine('pdf')}
              className={`inline-flex items-center gap-1 rounded px-2 py-0.5 transition ${
                previewEngine === 'pdf'
                  ? 'bg-[#0F766E] text-white'
                  : 'text-slate-600 hover:bg-slate-100'
              }`}
              title="Bandingkan tampilan cetak PDF 1:1 seperti Microsoft Word (LibreOffice WASM lokal)"
            >
              <FileText className="h-3 w-3" />
              PDF 1:1
            </button>
          </div>

          {previewEngine === 'fast' && matchedDiffIndices.length > 0 && (
            <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold text-slate-700">
              <button
                type="button"
                onClick={() => stepActiveDiff(-1)}
                className="rounded p-1 text-slate-600 hover:bg-slate-100"
                title="Perubahan sebelumnya"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => stepActiveDiff(1)}
                className="px-2 tabular-nums hover:text-[#0B2545]"
                title="Lompat ke perubahan teks di kertas"
              >
                {activeDiffPos > 0
                  ? `Ubah ${activeDiffPos} / ${matchedDiffIndices.length}`
                  : `${matchedDiffIndices.length} perubahan`}
              </button>
              <button
                type="button"
                onClick={() => stepActiveDiff(1)}
                className="rounded p-1 text-slate-600 hover:bg-slate-100"
                title="Perubahan berikutnya"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {previewEngine === 'fast' && matchedDiffIndices.length > 0 && showDiffHighlights && (
            <span className="hidden items-center gap-2.5 text-[11px] text-slate-500 sm:inline-flex">
              <span className="inline-flex items-center gap-1">
                <span className="h-2.5 w-2.5 rounded-xs bg-rose-400" />
                Teks lama
              </span>
              <span className="inline-flex items-center gap-1">
                <span className="h-2.5 w-2.5 rounded-xs bg-emerald-500" />
                Hasil perbaikan
              </span>
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          {/* Synchronized Page Stepper */}
          {(previewEngine === 'pdf'
            ? Math.max(pdfLeftPageInfo.totalPages, pdfRightPageInfo.totalPages)
            : totalNavPages) > 1 && (
            <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold text-slate-700">
              <button
                type="button"
                onClick={() => {
                  if (previewEngine === 'pdf') {
                    const maxP = Math.max(pdfLeftPageInfo.totalPages, pdfRightPageInfo.totalPages);
                    const cur = Math.max(pdfLeftPageInfo.currentPage, pdfRightPageInfo.currentPage);
                    const target = Math.max(1, Math.min(maxP, cur - 1));
                    setPdfJumpReq((prev) => ({ page: target, seq: (prev?.seq || 0) + 1 }));
                  } else {
                    jumpBothToPage(currentPage - 1);
                  }
                }}
                disabled={
                  (previewEngine === 'pdf'
                    ? Math.max(pdfLeftPageInfo.currentPage, pdfRightPageInfo.currentPage)
                    : currentPage) <= 1
                }
                className="rounded p-1 text-slate-600 hover:bg-slate-100 disabled:opacity-30"
                title="Halaman sebelumnya"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <span className="px-2 tabular-nums">
                Hal{' '}
                <strong className="text-[#0B2545]">
                  {previewEngine === 'pdf' ? pdfRightPageInfo.currentPage : currentPage}
                </strong>{' '}
                /{' '}
                {previewEngine === 'pdf'
                  ? Math.max(pdfLeftPageInfo.totalPages, pdfRightPageInfo.totalPages)
                  : totalNavPages}
              </span>
              <button
                type="button"
                onClick={() => {
                  if (previewEngine === 'pdf') {
                    const maxP = Math.max(pdfLeftPageInfo.totalPages, pdfRightPageInfo.totalPages);
                    const cur = Math.max(pdfLeftPageInfo.currentPage, pdfRightPageInfo.currentPage);
                    const target = Math.max(1, Math.min(maxP, cur + 1));
                    setPdfJumpReq((prev) => ({ page: target, seq: (prev?.seq || 0) + 1 }));
                  } else {
                    jumpBothToPage(currentPage + 1);
                  }
                }}
                disabled={
                  previewEngine === 'pdf'
                    ? Math.max(pdfLeftPageInfo.currentPage, pdfRightPageInfo.currentPage) >=
                      Math.max(pdfLeftPageInfo.totalPages, pdfRightPageInfo.totalPages)
                    : currentPage >= totalNavPages
                }
                className="rounded p-1 text-slate-600 hover:bg-slate-100 disabled:opacity-30"
                title="Halaman berikutnya"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* Diff Highlight Toggle */}
          {previewEngine === 'fast' && matchedDiffIndices.length > 0 && (
            <button
              type="button"
              onClick={() => setShowDiffHighlights((v) => !v)}
              className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1 text-[11.5px] font-semibold transition ${
                showDiffHighlights
                  ? 'border-emerald-300 bg-emerald-50 text-emerald-900'
                  : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
              }`}
              title="Tampilkan atau sembunyikan sorotan perubahan"
            >
              <Highlighter className="h-3.5 w-3.5" />
              Sorotan
            </button>
          )}

          {/* Margin Guide Toggle */}
          <button
            type="button"
            onClick={() => setShowMarginGuides((v) => !v)}
            className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1 text-[11.5px] font-semibold transition ${
              showMarginGuides
                ? 'border-teal-300 bg-teal-50 text-teal-800'
                : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
            }`}
            title="Tampilkan garis batas margin halaman"
          >
            <Ruler className="h-3.5 w-3.5" />
            Margin
          </button>

          {/* Sync Scroll Toggle */}
          <button
            type="button"
            onClick={() => setSyncScroll((v) => !v)}
            className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1 text-[11.5px] font-semibold transition ${
              syncScroll
                ? 'border-[#0B2545]/30 bg-[#0B2545] text-white'
                : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
            }`}
            title="Sinkronkan gulir kiri dan kanan"
          >
            {syncScroll ? <Link2 className="h-3.5 w-3.5" /> : <Link2Off className="h-3.5 w-3.5" />}
            Sync
          </button>

        {/* Zoom Controls */}
        <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold">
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
              className={`rounded px-2 py-0.5 transition ${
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

        {/* Fullscreen Modal Toggle */}
        <button
          type="button"
          onClick={() => setIsFullscreen((v) => !v)}
          className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-[11.5px] font-semibold text-slate-700 transition hover:bg-slate-100"
          title={isFullscreen ? 'Tutup layar penuh (Esc)' : 'Perbesar layar penuh untuk cek detail cetak'}
        >
          {isFullscreen ? (
            <>
              <Minimize2 className="h-3.5 w-3.5" />
              Tutup
            </>
          ) : (
            <>
              <Maximize2 className="h-3.5 w-3.5" />
              Penuh
            </>
          )}
        </button>
      </div>
    </div>
    </div>
  );

  const hoverDiffObj =
    showDiffHighlights && hoverDiff !== null ? textDiffs[hoverDiff.diffIdx] : null;

  const panes = (heightClass: string) =>
    previewEngine === 'pdf' ? (
      <div className="grid min-h-0 flex-1 grid-cols-1 gap-3 lg:grid-cols-2">
        <div className="flex min-h-0 flex-col overflow-hidden rounded-xl border border-slate-200/90 bg-white">
          <div className="flex items-center justify-between border-b border-rose-100 bg-rose-50/40 px-3.5 py-2">
            <div className="flex items-center gap-2">
              <span className="h-2 w-2 rounded-full bg-rose-500" />
              <span className="text-[11.5px] font-bold uppercase tracking-wider text-rose-700">
                File Asli (PDF)
              </span>
              {pdfLeftPageInfo.totalPages > 0 && (
                <span className="rounded bg-white px-1.5 py-0.5 text-[10.5px] font-semibold text-slate-600 ring-1 ring-slate-200">
                  {pdfLeftPageInfo.totalPages} hal
                </span>
              )}
            </div>
            <span className="max-w-[50%] truncate text-[11px] text-slate-500">{beforeLabel}</span>
          </div>
          <div className={`min-h-0 overflow-hidden ${heightClass}`}>
            {beforeBuffer ? (
              <WasmPdfPreviewPane
                docxBuffer={beforeBuffer}
                fileName={beforeLabel}
                zoomMode={zoomMode}
                showMarginGuides={showMarginGuides}
                onPageInfoChange={setPdfLeftPageInfo}
                jumpToPageRequest={pdfJumpReq}
                onSwitchToFast={() => setPreviewEngine('fast')}
                scrollContainerRef={pdfLeftScrollRef}
                onScrollSync={() => handlePdfScrollSync('left')}
              />
            ) : (
              <div className="flex h-full items-center justify-center bg-[#ECEFF4] p-6 text-center text-[13px] text-slate-500">
                Pratinjau PDF kiri hanya tersedia untuk file .docx asli.
              </div>
            )}
          </div>
        </div>

        <div className="flex min-h-0 flex-col overflow-hidden rounded-xl border border-slate-200/90 bg-white">
          <div className="flex items-center justify-between border-b border-teal-100 bg-teal-50/40 px-3.5 py-2">
            <div className="flex items-center gap-2">
              <span className="h-2 w-2 rounded-full bg-teal-600" />
              <span className="text-[11.5px] font-bold uppercase tracking-wider text-teal-800">
                Sesudah Dirapikan (PDF)
              </span>
              {pdfRightPageInfo.totalPages > 0 && (
                <span className="rounded bg-white px-1.5 py-0.5 text-[10.5px] font-semibold text-slate-600 ring-1 ring-slate-200">
                  {pdfRightPageInfo.totalPages} hal
                </span>
              )}
            </div>
            <span className="max-w-[50%] truncate text-[11px] text-slate-500">{afterLabel}</span>
          </div>
          <div className={`min-h-0 overflow-hidden ${heightClass}`}>
            <WasmPdfPreviewPane
              docxBuffer={afterBuffer}
              fileName={afterLabel}
              zoomMode={zoomMode}
              showMarginGuides={showMarginGuides}
              onPageInfoChange={setPdfRightPageInfo}
              jumpToPageRequest={pdfJumpReq}
              onSwitchToFast={() => setPreviewEngine('fast')}
              scrollContainerRef={pdfRightScrollRef}
              onScrollSync={() => handlePdfScrollSync('right')}
            />
          </div>
        </div>
      </div>
    ) : (
    <div className="flex min-h-0 flex-1 flex-col gap-3 lg:flex-row">
      <div className="grid min-h-0 min-w-0 flex-1 grid-cols-1 gap-3 lg:grid-cols-2">
        <SingleDocxPane
          data={beforeBuffer ?? null}
          rawTextFallback={beforeRawText}
          classNamePrefix="docx-before"
          variant="before"
          title="File Asli"
          fileName={beforeLabel}
          metaText={beforeMeta}
          zoomMode={zoomMode}
          showMarginGuides={showMarginGuides}
          showDiffHighlights={showDiffHighlights}
          textDiffs={textDiffs}
          scrollRef={leftScrollRef}
          onScroll={() => handleScrollSync('left')}
          onPageCountChange={setLeftPages}
          onDiffNodesMapped={handleLeftDiffNodesMapped}
          onSelectDiffIndex={focusDiffPair}
          onHoverDiff={setHoverDiff}
          viewportHeightClass={heightClass}
        />
        <SingleDocxPane
          data={afterBlob}
          classNamePrefix="docx-after"
          variant="after"
          title="Sesudah Dirapikan"
          fileName={afterLabel}
          metaText={afterMeta}
          zoomMode={zoomMode}
          showMarginGuides={showMarginGuides}
          showDiffHighlights={showDiffHighlights}
          textDiffs={textDiffs}
          scrollRef={rightScrollRef}
          onScroll={() => handleScrollSync('right')}
          onPageCountChange={setRightPages}
          onDiffNodesMapped={handleRightDiffNodesMapped}
          onSelectDiffIndex={focusDiffPair}
          onHoverDiff={setHoverDiff}
          viewportHeightClass={heightClass}
        />
      </div>

      {/* Right Side Explanation Panel (opens when a highlighted paragraph is clicked) */}
      {activeDiffObj && (
        <aside
          className={`flex w-full shrink-0 flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xs lg:w-[300px] xl:w-[330px] ${
            isFullscreen ? 'min-h-0' : 'lg:h-[698px]'
          }`}
        >
          {/* Inspector Header */}
          <div className="flex items-center justify-between gap-2 border-b border-slate-100 bg-slate-50/70 px-3.5 py-2.5">
            <div className="flex items-center gap-1.5">
              <span className="rounded bg-[#0B2545] px-2 py-0.5 text-[11px] font-bold text-white">
                Perubahan {activeDiffPos}/{matchedDiffIndices.length}
              </span>
              {activeDiffIdx !== null && diffPagesMap[activeDiffIdx] && (
                <span className="rounded bg-white px-1.5 py-0.5 text-[10.5px] font-semibold text-slate-600 ring-1 ring-slate-200">
                  Hal {diffPagesMap[activeDiffIdx]}
                </span>
              )}
            </div>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => stepActiveDiff(-1)}
                className="rounded-md border border-slate-200 bg-white p-1 text-slate-600 hover:bg-slate-50"
                title="Perubahan sebelumnya"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => stepActiveDiff(1)}
                className="rounded-md border border-slate-200 bg-white p-1 text-slate-600 hover:bg-slate-50"
                title="Perubahan berikutnya"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => focusDiffPair(null)}
                className="ml-0.5 rounded-md p-1 text-slate-400 hover:bg-slate-200/60 hover:text-slate-700"
                title="Tutup panel penjelasan (Esc)"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>

          {/* Inspector Scroll Body */}
          <div className="flex-1 space-y-3.5 overflow-y-auto p-3.5">
            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                Bagian Naskah
              </div>
              <div className="mt-0.5 text-[12.5px] font-bold text-slate-800">
                {activeDiffObj.sectionContext}
              </div>
              {activeDiffObj.tags.length > 0 && (
                <div className="mt-1.5 flex flex-wrap gap-1">
                  {activeDiffObj.tags.map((t) => (
                    <span
                      key={t}
                      className="rounded bg-teal-50 px-2 py-0.5 text-[10.5px] font-semibold text-teal-800 ring-1 ring-teal-200/70"
                    >
                      {DIFF_TAG_LABELS[t]}
                    </span>
                  ))}
                </div>
              )}
            </div>

            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                Yang Diperbaiki
              </div>
              <ul className="mt-1 space-y-1 text-[12px] leading-snug text-teal-900">
                {activeDiffObj.fixDetails.length > 0 ? (
                  activeDiffObj.fixDetails.map((d, i) => (
                    <li key={i} className="rounded-lg bg-teal-50/70 px-2.5 py-1.5 font-medium">
                      • {d}
                    </li>
                  ))
                ) : (
                  <li className="rounded-lg bg-teal-50/70 px-2.5 py-1.5 font-medium">
                    • Teks disesuaikan dengan standar PPTA 2026
                  </li>
                )}
              </ul>
            </div>

            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                {activeDiffObj.before !== activeDiffObj.after ? 'Perbandingan Teks' : 'Isi Paragraf'}
              </div>
              {activeDiffObj.before !== activeDiffObj.after ? (
                <p className="mt-1 rounded-lg border border-slate-200/80 bg-slate-50/80 p-2.5 font-ppta text-[13px] leading-relaxed text-slate-800">
                  {computeWordDiff(activeDiffObj.before, activeDiffObj.after).map((ch, idx) => {
                    if (ch.type === 'remove') {
                      return (
                        <del
                          key={idx}
                          className="mx-0.5 rounded bg-rose-100 px-1 py-0.5 text-rose-900 line-through"
                        >
                          {ch.text}
                        </del>
                      );
                    }
                    if (ch.type === 'add') {
                      return (
                        <ins
                          key={idx}
                          className="mx-0.5 rounded bg-emerald-100 px-1 py-0.5 font-semibold text-emerald-950 no-underline"
                        >
                          {ch.text}
                        </ins>
                      );
                    }
                    return <React.Fragment key={idx}>{ch.text}</React.Fragment>;
                  })}
                </p>
              ) : (
                <p className="mt-1 rounded-lg border border-slate-200/80 bg-slate-50/80 p-2.5 font-ppta text-[13px] leading-relaxed text-slate-700">
                  {activeDiffObj.after.length > 220
                    ? `${activeDiffObj.after.slice(0, 220)}...`
                    : activeDiffObj.after}
                </p>
              )}
            </div>

            {matchedDiffIndices.length > 1 && (
              <div className="border-t border-slate-100 pt-3">
                <div className="mb-2 flex items-center justify-between gap-1">
                  <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Daftar ({matchedDiffIndices.length})
                  </span>
                  <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5 text-[10px] font-semibold">
                    {(
                      [
                        ['all', 'Semua'],
                        ['text', 'Teks'],
                        ['format', 'Format'],
                      ] as const
                    ).map(([k, lbl]) => (
                      <button
                        key={k}
                        type="button"
                        onClick={() => setListFilter(k)}
                        className={`rounded px-1.5 py-0.5 transition ${
                          listFilter === k
                            ? 'bg-[#0B2545] text-white'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="space-y-1">
                  {matchedDiffIndices
                    .map((dIdx, pos) => ({ dIdx, pos, item: textDiffs[dIdx] }))
                    .filter(({ item }) => {
                      if (!item) return false;
                      if (listFilter === 'text') return item.before !== item.after;
                      if (listFilter === 'format') return item.tags.includes('format');
                      return true;
                    })
                    .map(({ dIdx, pos, item }) => {
                      const isCurrent = dIdx === activeDiffIdx;
                      return (
                        <button
                          key={item.id}
                          type="button"
                          onClick={() => focusDiffPair(dIdx)}
                          className={`w-full rounded-lg border px-2.5 py-1.5 text-left transition ${
                            isCurrent
                              ? 'border-[#0B2545] bg-[#0B2545]/5'
                              : 'border-slate-200/70 bg-white hover:bg-slate-50'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-1 text-[11px]">
                            <span className="font-bold text-slate-800">
                              #{pos + 1}
                              {diffPagesMap[dIdx] ? (
                                <span className="ml-1 font-medium text-slate-500">
                                  · Hal {diffPagesMap[dIdx]}
                                </span>
                              ) : null}
                            </span>
                            <span className="truncate text-slate-500">{item.sectionContext}</span>
                          </div>
                          <div className="mt-0.5 truncate text-[11px] text-teal-800">
                            {item.fixDetails[0] || 'Teks disesuaikan'}
                          </div>
                        </button>
                      );
                    })}
                </div>
              </div>
            )}
          </div>
        </aside>
      )}
    </div>
  );

  const tooltipPortal =
    hoverDiff && hoverDiffObj && typeof document !== 'undefined'
      ? createPortal(
          <div
            className="pointer-events-none fixed z-[9999] w-[310px] rounded-xl border border-slate-700/80 bg-[#0B2545] px-3.5 py-2.5 text-white shadow-xl"
            style={{
              left: `${hoverDiff.x}px`,
              top: `${hoverDiff.y}px`,
              transform: hoverDiff.placeBelow ? 'translate(-50%, 0)' : 'translate(-50%, -100%)',
            }}
          >
            <div className="flex flex-wrap items-center gap-1.5">
              {hoverDiffObj.tags.map((t) => (
                <span
                  key={t}
                  className="rounded bg-white/15 px-1.5 py-0.5 text-[10px] font-semibold text-teal-200"
                >
                  {DIFF_TAG_LABELS[t]}
                </span>
              ))}
            </div>
            <ul className="mt-1.5 space-y-0.5 text-[11.5px] leading-snug text-white/95">
              {hoverDiffObj.fixDetails.length > 0 ? (
                hoverDiffObj.fixDetails.map((d, i) => <li key={i}>• {d}</li>)
              ) : (
                <li>• Teks disesuaikan dengan standar PPTA 2026</li>
              )}
            </ul>
            <div className="mt-1.5 text-[10px] text-white/60">Klik untuk buka detail di kanan</div>
          </div>,
          document.body,
        )
      : null;

  const content = (
    <div
      className={
        isFullscreen
          ? 'fixed inset-0 z-50 flex flex-col bg-slate-900/70 p-3 backdrop-blur-xs sm:p-5'
          : 'space-y-3'
      }
    >
      <div
        className={
          isFullscreen
            ? 'flex min-h-0 flex-1 flex-col gap-3 rounded-2xl border border-slate-200 bg-white p-4 shadow-2xl'
            : 'space-y-3'
        }
      >
        {toolbar}
        {panes(isFullscreen ? 'min-h-0 flex-1' : 'h-[640px]')}
        {!isFullscreen && (
          <p className="text-[11px] text-slate-400">
            Arahkan kursor atau klik paragraf tersorot untuk melihat penjelasan perbaikan. Periksa hasil akhir di Microsoft Word sebelum dicetak atau diunggah.
          </p>
        )}
      </div>
    </div>
  );

  return (
    <>
      {isFullscreen && typeof document !== 'undefined'
        ? createPortal(content, document.body)
        : content}
      {tooltipPortal}
    </>
  );
};
