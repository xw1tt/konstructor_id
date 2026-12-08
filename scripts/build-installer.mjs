// Сборка установщика Windows «Конструктор ИД»: сервер одним файлом, панель, Node.js и скрипты запуска
// упаковываются в payload.zip и встраиваются в установщик на Go (installer/).
//
//   node scripts/build-installer.mjs <путь к node.exe для Windows> [версия]
//
// Результат: dist/KonstruktorID-Setup-<версия>.exe
import { build } from "esbuild";
import { cpSync, mkdirSync, rmSync, writeFileSync, readFileSync, existsSync, realpathSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const nodeExe = process.argv[2];
const version = process.argv[3] ?? "0.52.20";
if (!nodeExe || !existsSync(nodeExe)) {
  console.error("Укажите путь к node.exe для Windows (Node.js 22.13 или новее).");
  process.exit(1);
}

const work = join(root, "build", "installer");
const payload = join(work, "payload");
rmSync(work, { recursive: true, force: true });
mkdirSync(join(payload, "app"), { recursive: true });

// 1. Панель.
execFileSync(process.execPath, [join(root, "packages", "addin", "build.mjs")], { stdio: "inherit" });
cpSync(join(root, "packages", "addin", "dist"), join(payload, "addin"), { recursive: true });
// Версия манифеста — версия установщика (Excel обновляет надстройку по <Version>, формат X.Y.Z.W).
{
  const m = join(payload, "addin", "manifest.xml");
  const parts = version.split(".").map((p) => String(parseInt(p, 10) || 0));
  while (parts.length < 4) parts.push("0");
  writeFileSync(m, readFileSync(m, "utf8").replace(/<Version>[^<]*<\/Version>/, `<Version>${parts.slice(0, 4).join(".")}</Version>`));
}

// 2. Сервер одним файлом (playwright-core — рядом, как пакет: он грузит свои файлы динамически).
await build({
  entryPoints: [join(root, "packages", "server", "src", "main.ts")],
  outfile: join(payload, "app", "server.mjs"),
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node22",
  external: ["playwright-core", "pdfjs-dist"],
  banner: { js: 'import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);' },
  logLevel: "warning",
});
// 0.52.15: поток сборки комплекта (pdf-lib) — отдельным файлом рядом с сервером.
await build({
  entryPoints: [join(root, "packages", "server", "src", "kit", "pdfWorker.ts")],
  outfile: join(payload, "app", "pdf-worker.mjs"),
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node22",
  banner: { js: 'import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);' },
  logLevel: "warning",
});
cpSync(join(root, "packages", "server", "src", "migrations"), join(payload, "app", "migrations"), { recursive: true });
// print.css ищется как new URL("../print.css", server.mjs) — на уровень выше app/.
cpSync(join(root, "packages", "server", "src", "print", "print.css"), join(payload, "print.css"));
cpSync(realpathSync(join(root, "node_modules", "playwright-core")), join(payload, "app", "node_modules", "playwright-core"), { recursive: true });
// pdf.js — текстовый слой сканов PDF (0.28): только сборка для Node, шрифты и cmaps.
{
  const src = realpathSync(join(root, "node_modules", "pdfjs-dist")),
    dst = join(payload, "app", "node_modules", "pdfjs-dist");
  for (const f of ["package.json", "LICENSE", "legacy/build/pdf.mjs", "legacy/build/pdf.worker.mjs", "cmaps", "standard_fonts"])
    cpSync(join(src, f), join(dst, f), { recursive: true });
}

// Самопроверка: собранный сервер вне папки проекта (только свои node_modules) читает текст PDF — pdf.js загружается.
{
  const { mkdtempSync } = await import("node:fs");
  const { tmpdir } = await import("node:os");
  const { PDFDocument, StandardFonts } = await import("pdf-lib");
  const iso = mkdtempSync(join(tmpdir(), "idk-selftest-"));
  cpSync(join(payload, "app"), join(iso, "app"), { recursive: true });
  cpSync(join(payload, "print.css"), join(iso, "print.css"));
  const doc = await PDFDocument.create();
  doc
    .addPage()
    .drawText("Certificate of conformity No 123 valid until 01.01.2030", { x: 40, y: 700, size: 12, font: await doc.embedFont(StandardFonts.Helvetica) });
  writeFileSync(join(iso, "t.pdf"), await doc.save());
  const out = execFileSync(process.execPath, [join(iso, "app", "server.mjs"), "--selftest-pdf", join(iso, "t.pdf")], {
    cwd: iso,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "ignore"],
  });
  rmSync(iso, { recursive: true, force: true });
  if (!/pages=1 chars=[1-9]\d* worker=1/.test(out)) throw new Error(`Самопроверка pdf.js и потока сборки не прошла: ${out}`);
  console.log("Самопроверка pdf.js:", out.trim());
}

// 3. Node.js для Windows и лицензии.
mkdirSync(join(payload, "node"));
cpSync(nodeExe, join(payload, "node", "node.exe"));
cpSync(join(root, "installer", "files"), payload, { recursive: true });
// wscript читает не-ASCII только из UTF-16 с BOM: сообщения скриптов — по-русски.
for (const f of ["start-server.vbs", "restart-server.vbs"]) {
  const p = join(payload, f);
  writeFileSync(p, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(readFileSync(p, "utf8").replace(/\r?\n/g, "\r\n"), "utf16le")]));
}
writeFileSync(join(payload, "VERSION"), version);
// 0.36: окно программы (WebView2) — KonstruktorID.exe; зависимости — в installer/window/vendor (сборка без сети).
execFileSync("go", ["build", "-trimpath", "-ldflags", `-H windowsgui -s -w`, "-o", join(payload, "KonstruktorID.exe"), "."], {
  cwd: join(root, "installer", "window"),
  stdio: "inherit",
  env: { ...process.env, GOOS: "windows", GOARCH: "amd64", CGO_ENABLED: "0", GOFLAGS: "-mod=vendor", GOPROXY: "off" },
});
// 0.52.14: токен бота в установщик не кладётся — установщик публичный, токен из него доступен любому.
// Отчёт «Сообщить о проблеме» сохраняется на компьютере, пользователь пересылает файл сам.

// 4. Архив и установщик.
const zip = join(root, "installer", "payload.zip");
rmSync(zip, { force: true });
execFileSync("zip", ["-q", "-r", "-9", zip, "."], { cwd: payload, stdio: "inherit" });
mkdirSync(join(root, "dist"), { recursive: true });
const out = join(root, "dist", `KonstruktorID-Setup-${version}.exe`);
// Установщик на Go — «движок»: ставит программу (сертификат, надстройка, автозапуск, ярлыки, удаление).
const engine = join(work, "setup-engine.exe");
execFileSync("go", ["build", "-trimpath", "-ldflags", `-H windowsgui -s -w -X main.version=${version}`, "-o", engine, "."], {
  cwd: join(root, "installer"),
  stdio: "inherit",
  env: { ...process.env, GOOS: "windows", GOARCH: "amd64", CGO_ENABLED: "0", GOFLAGS: "-mod=mod", GOPROXY: "off" },
});
// 0.52.13: мастер установки (NSIS: «Далее», выбор папки, «Готово») вокруг движка — installer/wizard.nsi.
// Без makensis (apt install nsis) — установщиком остаётся сам движок, как до 0.52.13.
let makensis = true;
try {
  execFileSync("makensis", ["-VERSION"], { stdio: "ignore" });
} catch {
  makensis = false;
}
if (makensis) {
  const v3 = version.split(".").map((p) => String(parseInt(p, 10) || 0));
  while (v3.length < 3) v3.push("0");
  execFileSync(
    "makensis",
    [
      "-V2",
      "-INPUTCHARSET",
      "UTF8",
      `-DVERSION=${v3.slice(0, 3).join(".")}`,
      `-DENGINE=${engine}`,
      `-DICON=${join(root, "installer", "files", "app.ico")}`,
      `-DOUTFILE=${out}`,
      join(root, "installer", "wizard.nsi"),
    ],
    { stdio: "inherit" },
  );
} else {
  console.warn("ВНИМАНИЕ: makensis не найден — собран установщик без мастера (только движок). Установите NSIS: apt install nsis");
  cpSync(engine, out);
}
console.log(`Установщик: ${out} (${(readFileSync(out).length / 1048576).toFixed(1)} МБ)`);
