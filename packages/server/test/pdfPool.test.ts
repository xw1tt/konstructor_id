// 0.52.15: подсчёт листов и склейка комплекта — в отдельном потоке; ошибка скана — текстом, сервер не падает.
import { test, after } from "node:test";
import assert from "node:assert/strict";
import { PDFDocument } from "pdf-lib";
import { runPdf, stopPdfWorker, pdfWorkerRunning } from "@idk/server/kit/pdfPool";

after(() => stopPdfWorker());

test("поток сборки: листы, склейка с номерами, ошибка битого файла", async () => {
  const mk = async (n: number) => {
    const d = await PDFDocument.create();
    for (let i = 0; i < n; i++) d.addPage();
    return d.save();
  };
  const [a, b] = [await mk(3), await mk(2)];
  const counts = await runPdf("countPages", [
    { kind: "bytes", data: a },
    { kind: "bytes", data: new Uint8Array([1, 2, 3]) },
  ]);
  assert.equal(pdfWorkerRunning(), true, "работа идёт в потоке");
  assert.deepEqual(counts[0], { ok: true, pages: 3 });
  assert.equal(counts[1]!.ok, false);
  const m = await runPdf("mergeKit", {
    title: "Т",
    front: [await mk(1)],
    docs: [
      { kind: "bytes", data: a },
      { kind: "bytes", data: b },
    ],
    duplex: true,
  });
  // 1 передний + пустой оборот, 3 + пустой, 2 → 8
  assert.equal(m.front, 1);
  assert.equal(m.pages, 8);
  assert.equal((await PDFDocument.load(m.pdf)).getPageCount(), 8);
});
