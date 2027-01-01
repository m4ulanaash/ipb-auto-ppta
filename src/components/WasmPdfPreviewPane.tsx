import type React from 'react';
import { useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  AlertCircle,
  Download,
  FileText,
  HardDriveDownload,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Trash2,
} from 'lucide-react';
import {
  ZETA_APPROX_MB,
  type WasmEngineProgress,
  clearWasmEngineCache,
  convertDocxToPdfWasm,
  isCrossOriginIsolatedSupported,
  isWasmEngineCached,
  isWasmEngineLoaded,
} from '../engine/wasmPdfConverter';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface PdfPageCanvasProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  targetCssWidth: number;
  showMarginGuides: boolean;
  isMirrorMargins?: boolean;
}

const PdfPageCanvas: React.FC<PdfPageCanvasProps> = ({
  pdfDoc,
  pageNumber,
  targetCssWidth,
  showMarginGuides,
  isMirrorMargins = true,
}) => {
  const wrapRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [visible, setVisible] = useState(pageNumber <= 3);
  const [rendered, setRendered] = useState(false);
  const [aspectRatio, setAspectRatio] = useState(297 / 210);

  useEffect(() => {
    const el = wrapRef.current;
    if (!el || visible) return;
    if (typeof IntersectionObserver === 'undefined') {
      setVisible(true);
      return;
    }
    const io = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          setVisible(true);
          io.disconnect();
        }
      },
      { rootMargin: '600px 0px' },
    );
    io.observe(el);
    return () => io.disconnect();
  }, [visible]);

  useEffect(() => {
    if (!visible) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    pdfDoc
      .getPage(pageNumber)
      .then((page) => {
        if (cancelled) return;
        const baseViewport = page.getViewport({ scale: 1 });
        const ratio = baseViewport.height / Math.max(1, baseViewport.width);
        setAspectRatio(ratio);

        const cssScale = targetCssWidth / Math.max(1, baseViewport.width);
        const dpr = Math.min(2.5, Math.max(1, window.devicePixelRatio || 1));
        const renderViewport = page.getViewport({ scale: cssScale * dpr });

        const canvas = canvasRef.current;
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;

        canvas.width = Math.floor(renderViewport.width);
        canvas.height = Math.floor(renderViewport.height);
        canvas.style.width = `${Math.round(targetCssWidth)}px`;
        canvas.style.height = `${Math.round(targetCssWidth * ratio)}px`;

        renderTask = page.render({
          canvas,
          canvasContext: ctx,
          viewport: renderViewport,
        });
        return renderTask.promise;
      })
      .then(() => {
        if (!cancelled) setRendered(true);
      })
      .catch((err) => {
        if (cancelled || err?.name === 'RenderingCancelledException') return;
      });

    return () => {
      cancelled = true;
      if (renderTask) {
        try {
          renderTask.cancel();
        } catch {
          // ignore
        }
      }
    };
  }, [pdfDoc, pageNumber, targetCssWidth, visible]);

  // Official A4 PPTA 2026 margins (4-3-3-3 cm on 21.0 x 29.7 cm)
  const isOdd = pageNumber % 2 === 1;
  const leftPct = (isMirrorMargins ? (isOdd ? 4 : 3) : 4) / 21 * 100;
  const rightPct = (isMirrorMargins ? (isOdd ? 3 : 4) : 3) / 21 * 100;
  const topPct = (3 / 29.7) * 100;
  const bottomPct = (3 / 29.7) * 100;

  return (
    <div
      ref={wrapRef}
      data-pdf-page={pageNumber}
      className="relative mx-auto mb-5 bg-white shadow-[0_3px_14px_rgba(15,23,42,0.12)] ring-1 ring-slate-900/5"
      style={{
        width: `${Math.round(targetCssWidth)}px`,
        minHeight: `${Math.round(targetCssWidth * aspectRatio)}px`,
      }}
    >
      <canvas ref={canvasRef} className="block" />
      {!rendered && (
        <div className="absolute inset-0 flex items-center justify-center bg-white/70 text-[12px] text-slate-400">
          Memuat halaman {pageNumber}...
        </div>
      )}
      {showMarginGuides && rendered && (
        <div
          aria-hidden="true"
          className="pointer-events-none absolute border border-dashed border-teal-700/45"
          style={{
            top: `${topPct}%`,
            bottom: `${bottomPct}%`,
            left: `${leftPct}%`,
            right: `${rightPct}%`,
          }}
        />
      )}
      <div className="pointer-events-none absolute bottom-2 right-2.5 rounded bg-slate-900/60 px-1.5 py-0.5 text-[10px] font-medium tabular-nums text-white opacity-0 transition-opacity hover:opacity-100">
        Hal {pageNumber}
      </div>
    </div>
  );
};

export interface WasmPdfPreviewPaneProps {
  docxBuffer: ArrayBuffer | null;
  fileName?: string;
  zoomMode: 'fit' | number;
  showMarginGuides?: boolean;
  onPageInfoChange?: (info: { currentPage: number; totalPages: number }) => void;
  jumpToPageRequest?: { page: number; seq: number } | null;
  onSwitchToFast?: () => void;
  scrollContainerRef?: React.RefObject<HTMLDivElement | null>;
  onScrollSync?: () => void;
  compact?: boolean;
}

function formatMb(bytes: number): string {
  return (bytes / (1024 * 1024)).toFixed(1).replace('.', ',');
}

export const WasmPdfPreviewPane: React.FC<WasmPdfPreviewPaneProps> = ({
  docxBuffer,
  fileName = 'dokumen.docx',
  zoomMode,
  showMarginGuides = false,
  onPageInfoChange,
  jumpToPageRequest,
  onSwitchToFast,
  scrollContainerRef,
  onScrollSync,
  compact = false,
}) => {
  const internalScrollRef = useRef<HTMLDivElement>(null);
  const scrollRef = scrollContainerRef ?? internalScrollRef;
  const onPageInfoChangeRef = useRef(onPageInfoChange);
  onPageInfoChangeRef.current = onPageInfoChange;

  const [paneWidth, setPaneWidth] = useState(760);
  const [consentGranted, setConsentGranted] = useState<boolean>(() => isWasmEngineLoaded());
  const [cachedOnDisk, setCachedOnDisk] = useState<boolean>(false);
  const [checkingCache, setCheckingCache] = useState<boolean>(!isWasmEngineLoaded());
  const [progress, setProgress] = useState<WasmEngineProgress | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [totalPages, setTotalPages] = useState<number>(0);

  const crossOriginOk = isCrossOriginIsolatedSupported();

  // Auto-grant consent if the WASM runtime is already cached in Cache Storage
  useEffect(() => {
    if (isWasmEngineLoaded()) {
      setConsentGranted(true);
      setCachedOnDisk(true);
      setCheckingCache(false);
      return;
    }
    let alive = true;
    isWasmEngineCached().then((hit) => {
      if (!alive) return;
      setCachedOnDisk(hit);
      if (hit) setConsentGranted(true);
      setCheckingCache(false);
    });
    return () => {
      alive = false;
    };
  }, []);

  // Track container width for Fit zoom
  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const update = () => setPaneWidth(Math.max(300, el.clientWidth - 48));
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, [scrollRef]);

  // Convert DOCX -> PDF via LibreOffice WASM whenever consented + buffer changes
  useEffect(() => {
    if (!consentGranted || !docxBuffer || !crossOriginOk) return;
    let cancelled = false;
    let loadingTask: pdfjsLib.PDFDocumentLoadingTask | null = null;

    setError(null);
    setPdfDoc(null);
    setPdfBytes(null);
    setTotalPages(0);

    convertDocxToPdfWasm(docxBuffer, (p) => {
      if (!cancelled) setProgress(p);
    })
      .then(async (bytes) => {
        if (cancelled) return;
        setPdfBytes(bytes);
        setCachedOnDisk(true);
        loadingTask = pdfjsLib.getDocument({ data: bytes.slice() });
        const loadedDoc = await loadingTask.promise;
        if (cancelled) {
          loadingTask.destroy();
          return;
        }
        setPdfDoc(loadedDoc);
        setTotalPages(loadedDoc.numPages);
        setProgress(null);
        onPageInfoChangeRef.current?.({ currentPage: 1, totalPages: loadedDoc.numPages });
      })
      .catch((err) => {
        if (cancelled) return;
        setProgress(null);
        setError(err instanceof Error ? err.message : 'Gagal merender pratinjau PDF lokal.');
      });

    return () => {
      cancelled = true;
      if (loadingTask) {
        try {
          loadingTask.destroy();
        } catch {
          // ignore
        }
      }
    };
  }, [consentGranted, docxBuffer, crossOriginOk]);

  // External jump-to-page support
  useEffect(() => {
    if (!jumpToPageRequest || !scrollRef.current) return;
    const pageEl = scrollRef.current.querySelector(
      `[data-pdf-page="${jumpToPageRequest.page}"]`,
    ) as HTMLElement | null;
    if (!pageEl) return;
    const top =
      pageEl.getBoundingClientRect().top -
      scrollRef.current.getBoundingClientRect().top +
      scrollRef.current.scrollTop;
    scrollRef.current.scrollTop = Math.max(0, top - 16);
  }, [jumpToPageRequest, scrollRef]);

  const handleScroll = () => {
    onScrollSync?.();
    const sc = scrollRef.current;
    if (!sc || totalPages === 0) return;
    const pageEls = Array.from(sc.querySelectorAll('[data-pdf-page]')) as HTMLElement[];
    const containerTop = sc.getBoundingClientRect().top;
    let active = 1;
    for (let i = 0; i < pageEls.length; i++) {
      if (pageEls[i].getBoundingClientRect().top - containerTop <= 64) {
        active = i + 1;
      } else {
        break;
      }
    }
    onPageInfoChange?.({ currentPage: active, totalPages });
  };

  const handleDownloadPdf = () => {
    if (!pdfBytes) return;
    const pdfBlob = new Blob([pdfBytes.slice()], { type: 'application/pdf' });
    const url = URL.createObjectURL(pdfBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName.replace(/\.docx$/i, '') + '.pdf';
    a.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 5000);
  };

  const handleClearCache = async () => {
    await clearWasmEngineCache();
    setCachedOnDisk(false);
  };

  const baseA4Px = 794;
  const targetCssWidth =
    zoomMode === 'fit'
      ? Math.max(300, Math.min(baseA4Px, paneWidth))
      : Math.round(baseA4Px * zoomMode);

  if (!crossOriginOk) {
    return (
      <div className="flex h-full min-h-[420px] flex-col items-center justify-center bg-[#ECEFF4] p-6 text-center">
        <div className="max-w-md rounded-2xl border border-amber-200 bg-white p-6 shadow-sm">
          <AlertCircle className="mx-auto mb-3 h-7 w-7 text-amber-600" />
          <h3 className="text-[15px] font-semibold text-slate-900">
            Isolasi Peramban Belum Aktif
          </h3>
          <p className="mt-1.5 text-[13px] leading-relaxed text-slate-600">
            Pratinjau PDF lokal (LibreOffice WASM) memerlukan header{' '}
            <code className="rounded bg-slate-100 px-1 py-0.5 text-[12px]">COOP/COEP</code>.
            Muat ulang halaman atau gunakan pratinjau cepat.
          </p>
          <div className="mt-4 flex items-center justify-center gap-2">
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white hover:bg-[#133866]"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Muat Ulang
            </button>
            {onSwitchToFast && (
              <button
                type="button"
                onClick={onSwitchToFast}
                className="rounded-xl border border-slate-200 bg-white px-4 py-2 text-[12.5px] font-semibold text-slate-700 hover:bg-slate-50"
              >
                Pratinjau Cepat
              </button>
            )}
          </div>
        </div>
      </div>
    );
  }

  if (checkingCache) {
    return (
      <div className="flex h-full min-h-[420px] flex-col items-center justify-center gap-2 bg-[#ECEFF4] text-slate-600">
        <Loader2 className="h-5 w-5 animate-spin text-[#0B2545]" />
        <span className="text-[13px]">Memeriksa mesin pratinjau PDF lokal...</span>
      </div>
    );
  }

  // First-time explicit user consent prompt before downloading ~51 MB WASM runtime
  if (!consentGranted) {
    return (
      <div className="flex h-full min-h-[440px] flex-col items-center justify-center bg-[#ECEFF4] p-6">
        <div className="w-full max-w-md rounded-2xl border border-slate-200/90 bg-white p-6 shadow-sm">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#0B2545]/10 text-[#0B2545]">
              <HardDriveDownload className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-[15px] font-semibold text-slate-900">
                Aktifkan Pratinjau PDF 1:1 Word
              </h3>
              <p className="text-[12px] text-slate-500">
                Unduh mesin LibreOffice WASM sekali saja (±{ZETA_APPROX_MB} MB)
              </p>
            </div>
          </div>

          <p className="mt-4 text-[13px] leading-relaxed text-slate-600">
            Menampilkan tata letak cetak A4, diagram Word, tabel terbuka, dan batas halaman persis
            seperti Microsoft Word. Mesin disimpan otomatis di cache peramban sehingga kunjungan
            berikutnya langsung terbuka tanpa unduh ulang.
          </p>

          <div className="mt-3.5 flex items-center gap-2 rounded-xl bg-teal-50/80 px-3 py-2 text-[12px] font-medium text-teal-800">
            <ShieldCheck className="h-4 w-4 shrink-0 text-teal-700" />
            <span>100% lokal di peramban · naskah tidak dikirim ke server mana pun</span>
          </div>

          <div className="mt-5 flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setConsentGranted(true)}
              className="inline-flex flex-1 items-center justify-center gap-2 rounded-xl bg-[#0B2545] px-4 py-2.5 text-[13px] font-semibold text-white transition hover:bg-[#133866]"
            >
              <HardDriveDownload className="h-4 w-4" />
              Unduh & Aktifkan (±{ZETA_APPROX_MB} MB)
            </button>
            {onSwitchToFast && (
              <button
                type="button"
                onClick={onSwitchToFast}
                className="rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-[12.5px] font-semibold text-slate-700 transition hover:bg-slate-50"
              >
                Mode Cepat
              </button>
            )}
          </div>
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div className="flex h-full min-h-[420px] flex-col items-center justify-center bg-[#ECEFF4] p-6">
        <div className="w-full max-w-md rounded-2xl border border-rose-200 bg-white p-6 text-center shadow-sm">
          <AlertCircle className="mx-auto mb-2.5 h-6 w-6 text-rose-600" />
          <h3 className="text-[14.5px] font-semibold text-slate-900">
            Pratinjau PDF Lokal Gagal Dimuat
          </h3>
          <p className="mt-1.5 text-[12.5px] leading-relaxed text-slate-600">{error}</p>
          <div className="mt-4 flex items-center justify-center gap-2">
            <button
              type="button"
              onClick={() => {
                setError(null);
                setConsentGranted(false);
                window.setTimeout(() => setConsentGranted(true), 50);
              }}
              className="inline-flex items-center gap-1.5 rounded-xl bg-[#0B2545] px-4 py-2 text-[12.5px] font-semibold text-white hover:bg-[#133866]"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Coba Lagi
            </button>
            {onSwitchToFast && (
              <button
                type="button"
                onClick={onSwitchToFast}
                className="rounded-xl border border-slate-200 bg-white px-4 py-2 text-[12.5px] font-semibold text-slate-700 hover:bg-slate-50"
              >
                Pakai Mode Cepat
              </button>
            )}
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="relative flex h-full flex-col bg-[#ECEFF4]">
      {/* Subtle PDF Utility Strip */}
      {pdfDoc && !compact && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 bg-white/90 px-3.5 py-1.5 text-[11.5px] text-slate-600">
          <span className="inline-flex items-center gap-1.5 font-medium text-teal-800">
            <FileText className="h-3.5 w-3.5 text-teal-700" />
            Pratinjau PDF Asli (LibreOffice Lokal) · {totalPages} halaman
          </span>
          <div className="flex items-center gap-2">
            {pdfBytes && (
              <button
                type="button"
                onClick={handleDownloadPdf}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 font-semibold text-slate-700 transition hover:bg-slate-50"
                title="Unduh hasil pratinjau sebagai file PDF"
              >
                <Download className="h-3 w-3" />
                Unduh PDF
              </button>
            )}
            {cachedOnDisk && (
              <button
                type="button"
                onClick={handleClearCache}
                className="inline-flex items-center gap-1 rounded-lg px-2 py-1 text-slate-400 transition hover:bg-slate-100 hover:text-slate-700"
                title="Hapus cache lokal mesin LibreOffice WASM (±51 MB)"
              >
                <Trash2 className="h-3 w-3" />
                Hapus Cache
              </button>
            )}
          </div>
        </div>
      )}

      {/* Scrollable PDF Pages */}
      <div
        ref={scrollRef}
        onScroll={handleScroll}
        className="relative flex-1 overflow-auto p-5"
      >
        {!pdfDoc && (
          <div className="flex h-full min-h-[380px] flex-col items-center justify-center">
            <div className="w-full max-w-sm rounded-2xl border border-slate-200/80 bg-white p-5 shadow-sm">
              <div className="flex items-center gap-2.5">
                <Loader2 className="h-5 w-5 shrink-0 animate-spin text-[#0B2545]" />
                <div className="min-w-0 flex-1">
                  <div className="truncate text-[13px] font-semibold text-slate-900">
                    {progress?.message || 'Menyiapkan pratinjau PDF...'}
                  </div>
                  {progress?.stage === 'downloading' && progress.totalBytes > 0 && (
                    <div className="mt-0.5 text-[11.5px] tabular-nums text-slate-500">
                      {progress.fromCache
                        ? `Dari cache lokal · ${progress.percent}%`
                        : `${formatMb(progress.loadedBytes)} / ${formatMb(progress.totalBytes)} MB · ${progress.percent}%`}
                    </div>
                  )}
                </div>
              </div>
              <div className="mt-3 h-2 w-full overflow-hidden rounded-full bg-slate-100">
                <div
                  className="h-full rounded-full bg-[#0F766E] transition-all duration-200"
                  style={{ width: `${Math.max(6, progress?.percent || 12)}%` }}
                />
              </div>
              <p className="mt-2.5 text-[11.5px] text-slate-500">
                {progress?.stage === 'downloading' && !progress.fromCache
                  ? 'Unduhan ini hanya dilakukan sekali lalu tersimpan otomatis di peramban.'
                  : 'Memproses dokumen secara lokal di peramban Anda.'}
              </p>
            </div>
          </div>
        )}

        {pdfDoc &&
          Array.from({ length: totalPages }, (_, idx) => (
            <PdfPageCanvas
              key={`${fileName}-${idx + 1}`}
              pdfDoc={pdfDoc}
              pageNumber={idx + 1}
              targetCssWidth={targetCssWidth}
              showMarginGuides={showMarginGuides}
            />
          ))}
      </div>
    </div>
  );
};
