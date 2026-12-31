/**
 * 100% Client-Side LibreOffice WASM (ZetaOffice / zetajs) DOCX -> PDF Engine.
 *
 * - Downloads ~51 MB WASM runtime once from official ZetaOffice CDN (or loads from local Cache Storage).
 * - Persists downloaded assets in Cache API (`ipb-ppta-libreoffice-wasm-v1`) so subsequent visits need 0 MB download.
 * - Reports exact download & boot progress in bytes/MB.
 * - Serializes UNO conversions safely and memoizes converted PDFs by fast ArrayBuffer fingerprint.
 */

const DEFAULT_ZETA_CDN_BASE = 'https://cdn.zetaoffice.net/zetaoffice_latest/';
const envCdn =
  typeof import.meta !== 'undefined'
    ? (import.meta as unknown as { env?: Record<string, string | undefined> }).env?.VITE_ZETA_CDN_BASE
    : undefined;

export const ZETA_CDN_BASE = (envCdn?.trim() || DEFAULT_ZETA_CDN_BASE).replace(/\/?$/, '/');
export const ZETA_CACHE_NAME = 'ipb-ppta-libreoffice-wasm-v1';
export const ZETA_APPROX_MB = 51;
const ZETA_FETCH_TIMEOUT_MS = 45_000;

const CORE_FILES: Array<{ name: string; mime: string; fallbackBytes: number }> = [
  { name: 'soffice.js', mime: 'text/javascript', fallbackBytes: 860_000 },
  { name: 'soffice.data.js.metadata', mime: 'application/json', fallbackBytes: 220_000 },
  { name: 'soffice.data', mime: 'application/octet-stream', fallbackBytes: 15_900_000 },
  { name: 'soffice.wasm', mime: 'application/wasm', fallbackBytes: 36_300_000 },
];

export type WasmEngineStage =
  | 'idle'
  | 'checking_cache'
  | 'downloading'
  | 'booting'
  | 'ready'
  | 'converting'
  | 'error';

export interface WasmEngineProgress {
  stage: WasmEngineStage;
  message: string;
  loadedBytes: number;
  totalBytes: number;
  percent: number;
  fromCache?: boolean;
}

type ProgressListener = (progress: WasmEngineProgress) => void;

interface PendingJob {
  id: string;
  resolve: (pdfBytes: Uint8Array) => void;
  reject: (err: Error) => void;
}

interface ZetaMainLike {
  thrPort: MessagePort;
  FS: {
    writeFile: (path: string, data: Uint8Array) => void;
    readFile: (path: string) => Uint8Array;
    unlink: (path: string) => void;
  };
}

let engineReadyPromise: Promise<ZetaMainLike> | null = null;
let engineInstance: ZetaMainLike | null = null;
let blobUrlMap: Record<string, string> | null = null;
let jobCounter = 0;
let queueTail: Promise<unknown> = Promise.resolve();
let activeJob: PendingJob | null = null;

const pdfMemoCache = new Map<string, Uint8Array>();

export function isCrossOriginIsolatedSupported(): boolean {
  return typeof window !== 'undefined' && Boolean(window.crossOriginIsolated) && typeof SharedArrayBuffer !== 'undefined';
}

export function isWasmEngineLoaded(): boolean {
  return engineInstance !== null;
}

export async function isWasmEngineCached(): Promise<boolean> {
  if (typeof caches === 'undefined') return false;
  try {
    const cache = await caches.open(ZETA_CACHE_NAME);
    for (const f of CORE_FILES) {
      const hit = await cache.match(ZETA_CDN_BASE + f.name);
      if (!hit) return false;
    }
    return true;
  } catch {
    return false;
  }
}

export async function clearWasmEngineCache(): Promise<void> {
  if (typeof caches === 'undefined') return;
  try {
    await caches.delete(ZETA_CACHE_NAME);
  } catch {
    // ignore
  }
}

function fingerprintBuffer(buf: ArrayBuffer): string {
  const view = new Uint8Array(buf);
  const len = view.length;
  let h = 2166136261 >>> 0;
  const step = Math.max(1, Math.floor(len / 512));
  for (let i = 0; i < len; i += step) {
    h ^= view[i];
    h = Math.imul(h, 16777619) >>> 0;
  }
  return `${len}-${h.toString(16)}`;
}

function ensureHiddenQtCanvas(): HTMLCanvasElement {
  let canvas = document.getElementById('qtcanvas') as HTMLCanvasElement | null;
  if (!canvas) {
    canvas = document.createElement('canvas');
    canvas.id = 'qtcanvas';
    canvas.style.display = 'none';
    canvas.setAttribute('aria-hidden', 'true');
    document.body.appendChild(canvas);
  }
  return canvas;
}

async function prepareCachedBlobUrls(onProgress?: ProgressListener): Promise<Record<string, string>> {
  if (blobUrlMap) return blobUrlMap;

  onProgress?.({
    stage: 'checking_cache',
    message: 'Memeriksa cache lokal peramban...',
    loadedBytes: 0,
    totalBytes: 0,
    percent: 0,
  });

  const canCache = typeof caches !== 'undefined';
  const cache = canCache ? await caches.open(ZETA_CACHE_NAME) : null;

  const estimatedTotal = CORE_FILES.reduce((acc, f) => acc + f.fallbackBytes, 0);
  let loadedSoFar = 0;
  let dynamicTotal = estimatedTotal;
  let allFromCache = true;
  const map: Record<string, string> = {};

  for (const fileSpec of CORE_FILES) {
    const url = ZETA_CDN_BASE + fileSpec.name;
    let blob: Blob | null = null;

    if (cache) {
      const cached = await cache.match(url);
      if (cached) {
        blob = await cached.blob();
        loadedSoFar += blob.size;
        onProgress?.({
          stage: 'downloading',
          message: `Memuat ${fileSpec.name} dari cache lokal...`,
          loadedBytes: loadedSoFar,
          totalBytes: Math.max(dynamicTotal, loadedSoFar),
          percent: Math.min(98, Math.round((loadedSoFar / Math.max(dynamicTotal, loadedSoFar)) * 100)),
          fromCache: true,
        });
      }
    }

    if (!blob) {
      allFromCache = false;
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), ZETA_FETCH_TIMEOUT_MS);
      let resp: Response;
      try {
        resp = await fetch(url, { mode: 'cors', credentials: 'omit', signal: controller.signal });
      } catch (err) {
        if (err instanceof DOMException && err.name === 'AbortError') {
          throw new Error(
            `Unduhan ${fileSpec.name} melebihi batas waktu (${ZETA_FETCH_TIMEOUT_MS / 1000} detik). Periksa koneksi internet Anda lalu coba lagi.`,
          );
        }
        throw new Error(`Gagal terhubung ke CDN ZetaOffice untuk mengunduh ${fileSpec.name}.`);
      } finally {
        clearTimeout(timer);
      }
      if (!resp.ok) {
        throw new Error(`Gagal mengunduh ${fileSpec.name} dari CDN ZetaOffice (HTTP ${resp.status}).`);
      }

      const contentLen = Number(resp.headers.get('Content-Length') || 0);
      if (contentLen > 0) {
        dynamicTotal = dynamicTotal - fileSpec.fallbackBytes + contentLen;
      }

      if (resp.body) {
        const reader = resp.body.getReader();
        const chunks: BlobPart[] = [];
        let fileLoaded = 0;

        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          if (value) {
            chunks.push(value.buffer.slice(value.byteOffset, value.byteOffset + value.byteLength));
            fileLoaded += value.byteLength;
            const currentTotalLoaded = loadedSoFar + fileLoaded;
            const denom = Math.max(dynamicTotal, currentTotalLoaded, 1);
            onProgress?.({
              stage: 'downloading',
              message: `Mengunduh mesin cetak (${fileSpec.name})...`,
              loadedBytes: currentTotalLoaded,
              totalBytes: denom,
              percent: Math.min(99, Math.round((currentTotalLoaded / denom) * 100)),
              fromCache: false,
            });
          }
        }
        blob = new Blob(chunks, { type: fileSpec.mime });
        loadedSoFar += fileLoaded;
      } else {
        const arrBuf = await resp.arrayBuffer();
        blob = new Blob([arrBuf], { type: fileSpec.mime });
        loadedSoFar += blob.size;
      }

      if (cache) {
        try {
          await cache.put(
            url,
            new Response(blob, {
              status: 200,
              headers: { 'Content-Type': fileSpec.mime },
            }),
          );
        } catch {
          // Quota exceeded or private mode: still works in-memory for this session
        }
      }
    }

    map[fileSpec.name] = URL.createObjectURL(blob);
  }

  onProgress?.({
    stage: 'booting',
    message: allFromCache
      ? 'Menyiapkan LibreOffice Writer dari cache lokal...'
      : 'Unduhan selesai. Menyiapkan LibreOffice Writer...',
    loadedBytes: loadedSoFar,
    totalBytes: loadedSoFar,
    percent: 100,
    fromCache: allFromCache,
  });

  blobUrlMap = map;
  return map;
}

export async function initLibreOfficeWasmEngine(
  onProgress?: ProgressListener,
): Promise<ZetaMainLike> {
  if (engineInstance) {
    onProgress?.({
      stage: 'ready',
      message: 'Mesin pratinjau PDF siap.',
      loadedBytes: 1,
      totalBytes: 1,
      percent: 100,
      fromCache: true,
    });
    return engineInstance;
  }

  if (!isCrossOriginIsolatedSupported()) {
    throw new Error(
      'Peramban belum dalam mode Cross-Origin Isolated (COOP/COEP). Muat ulang halaman atau pastikan server mengirim header COOP/COEP.',
    );
  }

  if (engineReadyPromise) {
    return engineReadyPromise;
  }

  engineReadyPromise = (async () => {
    const urls = await prepareCachedBlobUrls(onProgress);
    const canvas = ensureHiddenQtCanvas();

    const originBase = new URL('/zetajs/', window.location.origin).toString();
    const zetajsScript = originBase + 'zeta.js';
    const zetaHelperUrl = originBase + 'zetaHelper.js';
    const threadJsUrl = originBase + 'pdfConvertThread.js';

    const threadWrapScript =
      'data:text/javascript;charset=UTF-8,' +
      `import("${zetaHelperUrl}").then(m => { m.zetaHelperWrapThread(); });`;

    const sofficeScriptUrl = urls['soffice.js'] || ZETA_CDN_BASE + 'soffice.js';

    const Module: Record<string, unknown> = {
      canvas,
      uno_scripts: [zetajsScript, threadWrapScript],
      locateFile: (filePath: string, prefix?: string) => {
        if (urls[filePath]) return urls[filePath];
        return (prefix || ZETA_CDN_BASE) + filePath;
      },
      modUrlDir: originBase,
      mainScriptUrlOrBlob: new Blob([`importScripts('${sofficeScriptUrl}');`], {
        type: 'text/javascript',
      }),
    };

    (window as unknown as Record<string, unknown>).Module = Module;

    return await new Promise<ZetaMainLike>((resolve, reject) => {
      const bootTimeout = window.setTimeout(() => {
        reject(new Error('Waktu inisialisasi LibreOffice WASM habis (>90 detik).'));
      }, 90_000);

      const script = document.createElement('script');
      script.src = sofficeScriptUrl;
      script.onerror = () => {
        window.clearTimeout(bootTimeout);
        reject(new Error('Gagal menjalankan runtime soffice.js.'));
      };
      script.onload = () => {
        const unoMain = (Module.uno_main as Promise<MessagePort> | undefined);
        if (!unoMain) {
          window.clearTimeout(bootTimeout);
          reject(new Error('Runtime soffice.js tidak menginisialisasi uno_main.'));
          return;
        }
        unoMain
          .then((thrPort: MessagePort) => {
            const FS = (window as unknown as Record<string, unknown>).FS as ZetaMainLike['FS'];
            thrPort.onmessage = (evt: MessageEvent) => {
              const data = evt.data || {};
              if (data.cmd === 'ZetaHelper::thr_started') {
                thrPort.postMessage({
                  cmd: 'ZetaHelper::run_thr_script',
                  threadJs: threadJsUrl,
                  threadJsType: 'module',
                });
                return;
              }
              if (data.cmd === 'start') {
                window.clearTimeout(bootTimeout);
                const inst: ZetaMainLike = { thrPort, FS };
                engineInstance = inst;
                onProgress?.({
                  stage: 'ready',
                  message: 'Mesin pratinjau PDF siap digunakan.',
                  loadedBytes: 1,
                  totalBytes: 1,
                  percent: 100,
                });
                resolve(inst);
                return;
              }
              if (data.cmd === 'converted' && activeJob && data.id === activeJob.id) {
                const job = activeJob;
                activeJob = null;
                try {
                  try {
                    FS.unlink(data.from);
                  } catch {
                    // ignore
                  }
                  const rawPdf = FS.readFile(data.to);
                  const copy = new Uint8Array(rawPdf.byteLength);
                  copy.set(rawPdf);
                  try {
                    FS.unlink(data.to);
                  } catch {
                    // ignore
                  }
                  job.resolve(copy);
                } catch (readErr) {
                  job.reject(
                    readErr instanceof Error
                      ? readErr
                      : new Error('Gagal membaca file PDF hasil konversi.'),
                  );
                }
                return;
              }
              if (data.cmd === 'error' && activeJob && data.id === activeJob.id) {
                const job = activeJob;
                activeJob = null;
                try {
                  FS.unlink(data.from);
                } catch {
                  // ignore
                }
                try {
                  FS.unlink(data.to);
                } catch {
                  // ignore
                }
                job.reject(new Error(data.message || 'Konversi PDF gagal di LibreOffice WASM.'));
              }
            };
          })
          .catch((err) => {
            window.clearTimeout(bootTimeout);
            reject(err instanceof Error ? err : new Error(String(err)));
          });
      };

      document.body.appendChild(script);
    });
  })().catch((err) => {
    engineReadyPromise = null;
    throw err;
  });

  return engineReadyPromise;
}

export async function convertDocxToPdfWasm(
  docxBuffer: ArrayBuffer,
  onProgress?: ProgressListener,
): Promise<Uint8Array> {
  const key = fingerprintBuffer(docxBuffer);
  const memoHit = pdfMemoCache.get(key);
  if (memoHit) {
    return memoHit;
  }

  const inst = await initLibreOfficeWasmEngine(onProgress);

  const runJob = async (): Promise<Uint8Array> => {
    const againHit = pdfMemoCache.get(key);
    if (againHit) return againHit;

    onProgress?.({
      stage: 'converting',
      message: 'Merender halaman PDF sesuai tata letak Word...',
      loadedBytes: 1,
      totalBytes: 1,
      percent: 100,
    });

    const id = `job-${++jobCounter}`;
    const from = `/tmp/${id}.docx`;
    const to = `/tmp/${id}.pdf`;

    const pdfBytes = await new Promise<Uint8Array>((resolve, reject) => {
      const timeout = window.setTimeout(() => {
        if (activeJob?.id === id) {
          activeJob = null;
          reject(new Error('Konversi dokumen ke PDF melebihi batas waktu (60 detik).'));
        }
      }, 60_000);

      activeJob = {
        id,
        resolve: (bytes) => {
          window.clearTimeout(timeout);
          resolve(bytes);
        },
        reject: (err) => {
          window.clearTimeout(timeout);
          reject(err);
        },
      };

      try {
        inst.FS.writeFile(from, new Uint8Array(docxBuffer));
        inst.thrPort.postMessage({ cmd: 'convert', id, from, to });
      } catch (writeErr) {
        window.clearTimeout(timeout);
        activeJob = null;
        reject(
          writeErr instanceof Error
            ? writeErr
            : new Error('Gagal menulis file ke memori virtual WASM.'),
        );
      }
    });

    // Keep memo cache bounded to last 6 documents to avoid memory bloat
    if (pdfMemoCache.size >= 6) {
      const oldestKey = pdfMemoCache.keys().next().value;
      if (oldestKey) pdfMemoCache.delete(oldestKey);
    }
    pdfMemoCache.set(key, pdfBytes);
    return pdfBytes;
  };

  const chained = queueTail.then(runJob, runJob);
  queueTail = chained.then(
    () => undefined,
    () => undefined,
  );
  return chained;
}
