import { createServer } from "node:https";
import { setLogFile } from "./diag/log.ts";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { loadConfig } from "./config.ts";
import { openDb } from "./db.ts";
import { scheduleDailyBackup } from "./backup.ts";
import { ensureCerts } from "./tls/ensureCerts.ts";
import { createApp, defaultOrigins } from "./app.ts";
import { installShutdown } from "./shutdown.ts";
import { closeBrowser } from "./print/browser.ts";

const cfg = loadConfig();
// Установленная программа (установщик) задаёт папку панели явно; при запуске из исходников — packages/addin/dist.
const addinDir = process.env.IDK_ADDIN_DIR || join(dirname(fileURLToPath(import.meta.url)), "..", "..", "addin", "dist");

// «--selftest-pdf <файл>»: проверка сборки установщика — pdf.js загружается и читает текст (печатает число страниц).
const st = process.argv.indexOf("--selftest-pdf");
if (st >= 0) {
  const { pdfText } = await import("./scan/read.ts");
  const { readFileSync } = await import("node:fs");
  const buf = readFileSync(process.argv[st + 1]);
  const r = await pdfText(buf);
  // 0.52.15: и поток сборки комплекта — pdf-worker.mjs рядом с сервером запускается и считает листы.
  const { runPdf, pdfWorkerRunning, stopPdfWorker } = await import("./kit/pdfPool.ts");
  const c = await runPdf("countPages", [{ kind: "bytes", data: new Uint8Array(buf) }]);
  const worker = pdfWorkerRunning() && c[0]?.ok ? c[0].pages : 0;
  await stopPdfWorker();
  console.log(`pages=${r.pages} chars=${r.text.length} worker=${worker}`);
  process.exit(r.text.length ? 0 : 1);
}

// «--setup»: только подготовить сертификаты (для установщика) и выйти; печатает путь корневого сертификата.
if (process.argv.includes("--setup")) {
  console.log(ensureCerts(cfg.dataDir).caCertPath);
  process.exit(0);
}

scheduleDailyBackup(cfg.dataDir);
setLogFile(join(cfg.dataDir, "logs", "server.log"));
const db = openDb(join(cfg.dataDir, "db.sqlite"));
const tls = ensureCerts(cfg.dataDir);
const server = createServer(
  { key: tls.key, cert: tls.cert },
  createApp({ db, dataDir: cfg.dataDir, addinDir, allowedOrigins: defaultOrigins(cfg.port), hubToken: process.env.IDK_HUB_TOKEN || undefined }),
);

installShutdown(db, server, process, closeBrowser);

server.on("error", (e: NodeJS.ErrnoException) => {
  if (e.code === "EADDRINUSE") console.error(`Порт ${cfg.port} занят: сервер уже запущен?`);
  else console.error(e);
  process.exit(1);
});
server.listen(cfg.port, "127.0.0.1", () => {
  console.log(`Конструктор ИД: https://localhost:${cfg.port}/addin/  (данные: ${cfg.dataDir})`);
  console.log(`Корневой сертификат: ${tls.caCertPath}`);
});
