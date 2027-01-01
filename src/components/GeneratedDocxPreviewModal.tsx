import type React from 'react';
import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import {
  AlertCircle,
  ChevronLeft,
  ChevronRight,
  Download,
  FileArchive,
  FileText,
  Loader2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { prepareDocxBufferForWebPreview } from '../engine/docxPreviewHelper';
import { type PptaTemplateData, generatePptaTemplateDocx } from '../engine/pptaGenerator';
import { WasmPdfPreviewPane } from './WasmPdfPreviewPane';

interface GeneratedDocxPreviewProps {
  data: PptaTemplateData;
  templateLabel: string;
  onBackToEdit: () => void;
  onDownloadDocx: () => void;
  onDownloadLatex: () => void;
  downloadingDocx: boolean;
  downloadingLatex: boolean;
}

type ZoomMode = 'fit' | number;

const A4_BASE_PX = 826;

export const GeneratedDocxPreview: React.FC<GeneratedDocxPreviewProps> = ({
  data,
  templateLabel,
  onBackToEdit,
  onDownloadDocx,
  onDownloadLatex,
  downloadingDocx,
  downloadingLatex,
}) => {
  const scrollRef = useRef<HTMLDivElement>(null);
  const hostRef = useRef<HTMLDivElement>(null);
  const styleHostRef = useRef<HTMLDivElement>(null);

  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [currentPage, setCurrentPage] = useState(1);
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit');
  const [showMarginGuides, setShowMarginGuides] = useState(true);
  const [paneWidth, setPaneWidth] = useState(900);
  const [naturalSize, setNaturalSize] = useState({ w: A4_BASE_PX, h: 1123 });
  const [rawDocxBuffer, setRawDocxBuffer] = useState<ArrayBuffer | null>(null);
  const [previewEngine, setPreviewEngine] = useState<'fast' | 'pdf'>('fast');
  const [pdfPageInfo, setPdfPageInfo] = useState({ currentPage: 1, totalPages: 0 });
  const [pdfJumpReq, setPdfJumpReq] = useState<{ page: number; seq: number } | null>(null);

  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const update = () => setPaneWidth(Math.max(240, el.clientWidth - 24));
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    const host = hostRef.current;
    const styleHost = styleHostRef.current;
    if (!host || !styleHost) return;

    let cancelled = false;
    setLoading(true);
    setError(null);
    host.innerHTML = '';
    styleHost.innerHTML = '';

    generatePptaTemplateDocx(data)
      .then((blob) => blob.arrayBuffer())
      .then((buf) => {
        if (!cancelled) setRawDocxBuffer(buf);
        return prepareDocxBufferForWebPreview(buf);
      })
      .then((buf) => {
        if (cancelled) return;
        return renderAsync(buf, host, styleHost, {
          className: 'docx-after',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          breakPages: true,
          renderHeaders: true,
          renderFooters: true,
          useBase64URL: true,
        });
      })
      .then(() => {
        if (cancelled) return;
        host.onclick = (evt) => {
          const anchor = (evt.target as HTMLElement | null)?.closest?.('a');
          if (anchor) {
            evt.preventDefault();
          }
        };
        const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
        setPageCount(sections.length);
        setCurrentPage(1);
        requestAnimationFrame(() => {
          if (cancelled || !hostRef.current) return;
          const maxW = Math.max(
            A4_BASE_PX,
            ...sections.map((s) => Math.ceil(s.offsetWidth || 0) + 24),
          );
          const totalH = Math.max(400, hostRef.current.scrollHeight + 24);
          setNaturalSize({ w: maxW, h: totalH });
          setLoading(false);
        });
      })
      .catch((err) => {
        if (cancelled) return;
        setError(err instanceof Error ? err.message : 'Gagal menampilkan pratinjau dokumen.');
        setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [data]);

  const fitScale = Math.min(1, Math.max(0.28, paneWidth / naturalSize.w));
  const effectiveScale = zoomMode === 'fit' ? fitScale : zoomMode;

  const stepZoom = (delta: number) => {
    const base = zoomMode === 'fit' ? fitScale : zoomMode;
    setZoomMode(Number(Math.max(0.45, Math.min(1.5, base + delta)).toFixed(2)));
  };

  const jumpToPage = (target1Based: number) => {
    const scrollEl = scrollRef.current;
    const host = hostRef.current;
    if (!scrollEl || !host) return;
    const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
    if (sections.length === 0) return;
    const clamped = Math.max(1, Math.min(sections.length, target1Based));
    setCurrentPage(clamped);
    const sec = sections[clamped - 1];
    const top =
      sec.getBoundingClientRect().top - scrollEl.getBoundingClientRect().top + scrollEl.scrollTop;
    scrollEl.scrollTop = Math.max(0, top - 16);
  };

  const handleScroll = () => {
    const scrollEl = scrollRef.current;
    const host = hostRef.current;
    if (!scrollEl || !host) return;
    const sections = Array.from(host.querySelectorAll('section')) as HTMLElement[];
    if (sections.length === 0) return;
    const containerTop = scrollEl.getBoundingClientRect().top;
    let activeIdx = 0;
    for (let i = 0; i < sections.length; i++) {
      if (sections[i].getBoundingClientRect().top - containerTop <= 48) {
        activeIdx = i;
      } else {
        break;
      }
    }
    setCurrentPage(activeIdx + 1);
  };

  return (
    <div className="overflow-hidden rounded-2xl border border-slate-200/80 bg-white shadow-[0_1px_2px_rgba(15,23,42,0.03)]">
      {/* Control Bar */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 bg-white px-4 py-3">
        <div className="flex items-center gap-3">
          <button
            type="button"
            onClick={onBackToEdit}
            className="rounded-xl border border-slate-200 bg-white px-3 py-1.5 text-[12.5px] font-semibold text-slate-700 transition hover:bg-slate-50"
          >
            ← Kembali edit
          </button>
          <span className="text-[13px] font-semibold text-slate-900">{templateLabel}</span>
          {pageCount > 0 && (
            <span className="rounded-lg bg-slate-100 px-2 py-0.5 text-[11.5px] font-medium text-slate-600">
              {pageCount} halaman
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex items-center rounded-xl border border-slate-200 bg-white p-0.5 text-[12px] font-semibold">
            <button
              type="button"
              onClick={() => setPreviewEngine('fast')}
              className={`rounded-lg px-2.5 py-1 transition ${
                previewEngine === 'fast'
                  ? 'bg-[#0B2545] text-white'
                  : 'text-slate-600 hover:bg-slate-100'
              }`}
            >
              Cepat
            </button>
            <button
              type="button"
              onClick={() => setPreviewEngine('pdf')}
              className={`inline-flex items-center gap-1 rounded-lg px-2.5 py-1 transition ${
                previewEngine === 'pdf'
                  ? 'bg-[#0F766E] text-white'
                  : 'text-slate-600 hover:bg-slate-100'
              }`}
            >
              <FileText className="h-3.5 w-3.5" />
              PDF 1:1
            </button>
          </div>

          {(previewEngine === 'pdf' ? pdfPageInfo.totalPages : pageCount) > 1 && (
            <div className="inline-flex items-center rounded-xl border border-slate-200 bg-white p-0.5 text-[12px] font-semibold text-slate-700">
              <button
                type="button"
                onClick={() => {
                  if (previewEngine === 'pdf') {
                    const target = Math.max(1, pdfPageInfo.currentPage - 1);
                    setPdfPageInfo((prev) => ({ ...prev, currentPage: target }));
                    setPdfJumpReq((prev) => ({ page: target, seq: (prev?.seq || 0) + 1 }));
                  } else {
                    jumpToPage(currentPage - 1);
                  }
                }}
                disabled={(previewEngine === 'pdf' ? pdfPageInfo.currentPage : currentPage) <= 1}
                className="rounded-lg p-1.5 hover:bg-slate-100 disabled:opacity-30"
                title="Halaman sebelumnya"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <span className="px-2.5 tabular-nums">
                Hal {previewEngine === 'pdf' ? pdfPageInfo.currentPage : currentPage} /{' '}
                {previewEngine === 'pdf' ? pdfPageInfo.totalPages : pageCount}
              </span>
              <button
                type="button"
                onClick={() => {
                  if (previewEngine === 'pdf') {
                    const target = Math.min(pdfPageInfo.totalPages, pdfPageInfo.currentPage + 1);
                    setPdfPageInfo((prev) => ({ ...prev, currentPage: target }));
                    setPdfJumpReq((prev) => ({ page: target, seq: (prev?.seq || 0) + 1 }));
                  } else {
                    jumpToPage(currentPage + 1);
                  }
                }}
                disabled={
                  previewEngine === 'pdf'
                    ? pdfPageInfo.currentPage >= pdfPageInfo.totalPages
                    : currentPage >= pageCount
                }
                className="rounded-lg p-1.5 hover:bg-slate-100 disabled:opacity-30"
                title="Halaman berikutnya"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          <div className="inline-flex items-center rounded-xl border border-slate-200 bg-white p-0.5 text-[12px] font-semibold text-slate-700">
            <button
              type="button"
              onClick={() => stepZoom(-0.15)}
              className="rounded-lg p-1.5 hover:bg-slate-100"
              title="Perkecil"
            >
              <ZoomOut className="h-3.5 w-3.5" />
            </button>
            {(
              [
                ['fit', 'Pas'],
                [0.85, '85%'],
                [1, '100%'],
              ] as const
            ).map(([val, lbl]) => (
              <button
                key={String(val)}
                type="button"
                onClick={() => setZoomMode(val)}
                className={`rounded-lg px-2.5 py-1 transition ${
                  zoomMode === val ? 'bg-[#0B2545] text-white' : 'hover:bg-slate-100'
                }`}
              >
                {lbl}
              </button>
            ))}
            <button
              type="button"
              onClick={() => stepZoom(0.15)}
              className="rounded-lg p-1.5 hover:bg-slate-100"
              title="Perbesar"
            >
              <ZoomIn className="h-3.5 w-3.5" />
            </button>
          </div>

          <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-1.5 text-[12px] font-semibold text-slate-700 hover:bg-slate-50">
            <input
              type="checkbox"
              checked={showMarginGuides}
              onChange={(e) => setShowMarginGuides(e.target.checked)}
              className="rounded border-slate-300 text-[#0B2545]"
            />
            Margin
          </label>

          <button
            type="button"
            onClick={onDownloadLatex}
            disabled={downloadingLatex}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-1.5 text-[12.5px] font-semibold text-slate-700 transition hover:bg-slate-50 disabled:opacity-50"
          >
            {downloadingLatex ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <FileArchive className="h-3.5 w-3.5" />
            )}
            LaTeX (.zip)
          </button>

          <button
            type="button"
            onClick={onDownloadDocx}
            disabled={downloadingDocx}
            className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-1.5 text-[12.5px] font-semibold text-white transition hover:bg-[#133866] disabled:opacity-50"
          >
            {downloadingDocx ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <Download className="h-3.5 w-3.5" />
            )}
            Unduh Word (.docx)
          </button>
        </div>
      </div>

      {/* LibreOffice WASM 1:1 PDF Preview */}
      {previewEngine === 'pdf' && (
        <div className="h-[calc(100vh-225px)] min-h-[560px] overflow-hidden">
          <WasmPdfPreviewPane
            docxBuffer={rawDocxBuffer}
            fileName={`${templateLabel}.docx`}
            zoomMode={zoomMode}
            showMarginGuides={showMarginGuides}
            onPageInfoChange={setPdfPageInfo}
            jumpToPageRequest={pdfJumpReq}
            onSwitchToFast={() => setPreviewEngine('fast')}
          />
        </div>
      )}

      {/* Rendered Real Word Document Pages (calm solid neutral desk, no dot grid) */}
      <div
        ref={scrollRef}
        onScroll={handleScroll}
        className={`docx-compare-pane is-after relative h-[calc(100vh-225px)] min-h-[560px] overflow-auto bg-[#ECEFF4] p-6 ${
          showMarginGuides ? 'show-margin-guides' : ''
        } ${previewEngine === 'pdf' ? 'hidden' : ''}`}
      >
        <div ref={styleHostRef} className="hidden" />

        {loading && (
          <div className="absolute inset-0 z-10 flex flex-col items-center justify-center gap-2 bg-white/85">
            <Loader2 className="h-6 w-6 animate-spin text-[#0B2545]" />
            <span className="text-[13px] font-medium text-slate-700">
              Menyusun pratinjau dokumen Word...
            </span>
          </div>
        )}

        {error && (
          <div className="mx-auto my-8 flex max-w-md items-start gap-2 rounded-md border border-rose-200 bg-rose-50 p-4 text-[13px] text-rose-800">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
            <span>{error}</span>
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
  );
};
