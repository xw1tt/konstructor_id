// 0.52.15: вызов операций с PDF в отдельном потоке (один на сервер, запускается при первой сборке).
// Поток не запустился (нет файла, сбой) — операция выполняется здесь же, как раньше.
import { existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { Worker } from "node:worker_threads";
import { PDF_OPS, type PdfOp } from "./pdfOps.ts";

type Pending = { resolve: (v: unknown) => void; reject: (e: Error) => void };
let worker: Worker | null = null;
let broken = false;
let seq = 0;
const pending = new Map<number, Pending>();

/** Файл потока: в установленной программе — pdf-worker.mjs рядом с server.mjs, при разработке — pdfWorker.ts. */
function workerUrl(): URL | null {
  const here = dirname(fileURLToPath(import.meta.url));
  const bundled = join(here, "pdf-worker.mjs");
  if (existsSync(bundled)) return pathToFileURL(bundled);
  const dev = join(here, "pdfWorker.ts");
  return existsSync(dev) ? pathToFileURL(dev) : null;
}

function start(): Worker | null {
  if (worker || broken) return worker;
  const url = workerUrl();
  if (!url || process.env.IDK_PDF_INLINE) {
    broken = true;
    return null;
  }
  try {
    const w = new Worker(url);
    w.unref();
    w.on("message", (m: { id: number; ok: boolean; value?: unknown; error?: string }) => {
      const p = pending.get(m.id);
      if (!p) return;
      pending.delete(m.id);
      if (m.ok) p.resolve(m.value);
      else p.reject(new Error(m.error));
    });
    const fail = (e: Error) => {
      for (const p of pending.values()) p.reject(e);
      pending.clear();
      worker = null;
    };
    w.on("error", fail);
    w.on("exit", (code) => code !== 0 && fail(new Error(`Поток сборки PDF завершился (код ${code})`)));
    worker = w;
    return w;
  } catch {
    broken = true;
    return null;
  }
}

/** Операция с PDF в потоке сборки (иначе — здесь же). */
export function runPdf<K extends PdfOp>(op: K, ...args: Parameters<(typeof PDF_OPS)[K]>): ReturnType<(typeof PDF_OPS)[K]> {
  const w = start();
  if (!w) return (PDF_OPS[op] as (...a: unknown[]) => ReturnType<(typeof PDF_OPS)[K]>)(...args);
  const id = ++seq;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    w.ref();
    w.postMessage({ id, op, args });
  }).finally(() => {
    if (!pending.size) worker?.unref();
  }) as ReturnType<(typeof PDF_OPS)[K]>;
}

/** Остановить поток (выход сервера, тесты). */
export async function stopPdfWorker(): Promise<void> {
  const w = worker;
  worker = null;
  if (w) await w.terminate();
}

/** Для проверки: поток сборки запущен. */
export const pdfWorkerRunning = () => worker !== null;
