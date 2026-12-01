// 0.52.7: двусторонняя печать — каждый документ начинается с лицевой стороны листа.
import type { PDFDocument } from "pdf-lib";

/** После блока из count страниц (нечётного) — пустая страница размера последней. */
export function padToEven(out: PDFDocument, count: number): void {
  if (count % 2 === 0 || !out.getPageCount()) return;
  const { width, height } = out.getPage(out.getPageCount() - 1).getSize();
  out.addPage([width, height]);
}
