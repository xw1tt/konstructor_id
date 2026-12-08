import { test, after } from "node:test";
import assert from "node:assert/strict";
import { closeBrowser, htmlToPdf, currentBrowserForTests } from "@idk/server/print/browser";

after(() => closeBrowser());

test("print: после падения браузера печать восстанавливается", async () => {
  await htmlToPdf("<p>1</p>");
  const b = await currentBrowserForTests();
  await b!.close(); // имитация: Edge закрыт обновлением
  const pdf = await htmlToPdf("<p>2</p>");
  assert.ok(pdf.length > 100);
});

test("0.52.14: печать без скриптов и без сети", async () => {
  const { createServer } = await import("node:http");
  let hits = 0;
  const srv = createServer((_q, r) => {
    hits++;
    r.end("x");
  });
  await new Promise<void>((r) => srv.listen(0, "127.0.0.1", r));
  const port = (srv.address() as { port: number }).port;
  try {
    const { pdfText } = await import("@idk/server/scan/read");
    const pdf = await htmlToPdf(
      `<p>Текст</p><script>document.body.append("СКРИПТ")</script><img src="http://127.0.0.1:${port}/a.png"><link rel="stylesheet" href="http://127.0.0.1:${port}/s.css">`,
    );
    const { text } = await pdfText(pdf);
    assert.match(text, /Текст/);
    assert.doesNotMatch(text, /СКРИПТ/);
    assert.equal(hits, 0, "запросов в сеть нет");
  } finally {
    srv.close();
  }
});
