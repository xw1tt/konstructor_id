// 0.52.15: тяжёлая работа с PDF комплекта (разбор сканов, склейка, номера листов) — чистыми функциями над байтами,
// чтобы выполнять её в отдельном потоке (pdfWorker.ts): на время сборки сервер отвечает окну и панели.
import { PDFDocument, StandardFonts } from "pdf-lib";
import { loadScan, type ScanMime } from "./files.ts";
import { padToEven } from "./duplex.ts";
import { stampNumber } from "./stamp.ts";

/** Источник документа: готовый PDF (печать документа акта) или скан на диске. */
export type PdfSource = { kind: "bytes"; data: Uint8Array } | { kind: "scan"; path: string; mime: ScanMime };

const open = (s: PdfSource) => (s.kind === "bytes" ? PDFDocument.load(s.data) : loadScan(s));

/** Число страниц каждого источника; ошибка источника — текстом (строка реестра с ошибкой). */
export async function countPages(sources: PdfSource[]): Promise<({ ok: true; pages: number } | { ok: false; error: string })[]> {
  const out: ({ ok: true; pages: number } | { ok: false; error: string })[] = [];
  for (const s of sources) {
    try {
      out.push({ ok: true, pages: (await open(s)).getPageCount() });
    } catch (e) {
      out.push({ ok: false, error: (e as Error).message });
    }
  }
  return out;
}

/** Склейка: передние листы (титул, корешки, реестр) без номеров, затем документы с номером листа. */
export async function mergeKit(q: {
  title: string;
  front: Uint8Array[];
  docs: PdfSource[];
  duplex: boolean;
}): Promise<{ pdf: Uint8Array; pages: number; front: number }> {
  const out = await PDFDocument.create();
  out.setTitle(q.title);
  let frontPages = 0;
  for (const b of q.front) {
    const src = await PDFDocument.load(b);
    frontPages += src.getPageCount();
    for (const p of await out.copyPages(src, src.getPageIndices())) out.addPage(p);
    if (q.duplex) padToEven(out, src.getPageCount());
  }
  const font = await out.embedFont(StandardFonts.Helvetica);
  let n = 1;
  for (const s of q.docs) {
    const src = await open(s);
    for (const p of await out.copyPages(src, src.getPageIndices())) stampNumber(out.addPage(p), n++, font);
    if (q.duplex) padToEven(out, src.getPageCount());
  }
  return { pdf: await out.save(), pages: out.getPageCount(), front: frontPages };
}

export const PDF_OPS = { countPages, mergeKit };
export type PdfOp = keyof typeof PDF_OPS;
