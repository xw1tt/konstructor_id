// 0.52.15: сквозные проверки окна — то, что раньше находилось только руками (аудит 0.52.13: Б1, Б2, Б3).
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { column } from "@idk/shared/workbook/schema";
import { startE2e, browserPath, type E2e } from "./helpers/windowE2e.ts";

let e: E2e;
let browser: import("playwright-core").Browser | null = null;

// Браузер: IDK_BROWSER, иначе Chromium playwright-core (как в CI). Нет ни того, ни другого — проверки пропускаются.
before(async () => {
  const { chromium } = await import("playwright-core");
  browser = await chromium.launch(browserPath ? { executablePath: browserPath, args: ["--no-sandbox"] } : {}).catch(() => null);
  if (browser) e = await startE2e();
});
after(async () => {
  await browser?.close();
  await e?.close();
});

const open = async (screen = "", width = 1360) => {
  const p = await browser!.newPage({ viewport: { width, height: 860 } });
  await p.goto(`${e.url}/addin/window.html${screen ? `?screen=${screen}` : ""}`);
  return p;
};

test("пустая книга: «Создать книгу объекта» с экрана «Объект» создаёт книгу сразу; без актов — «Актов пока нет», сборка недоступна", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const p = await open();
  await p.getByRole("button", { name: "Создать книгу объекта" }).first().click();

  // Один щелчок: листы создаются без второго нажатия на экране «Книга».
  const end = Date.now() + 30_000;
  while ((await e.port.read("Акты")) === null && Date.now() < end) await p.waitForTimeout(300);
  assert.ok((await e.port.read("Акты")) !== null, "листы созданы одним нажатием");
  await p.goto(`${e.url}/addin/window.html`);
  // Строки-примеры удаляем: книга без актов.
  const acts = (await e.port.read("Акты"))!;
  if (acts.rows.length)
    await e.port.remove(
      "Акты",
      acts.rows.map((_, i) => i),
    );
  await p.reload();
  await p.getByText("Актов пока нет — проверять нечего").waitFor({ timeout: 15_000 });
  assert.equal(await p.getByRole("button", { name: "Собрать комплект" }).isDisabled(), true);
  await p.close();
});

test("акт без кабелей: КЖ и протокол изоляции «не нужны», а не «не собирается»", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const H = (k: string) => column("Акты", k).header;
  await e.port.insert("Акты", 0, [{ [H("baseNumber")]: "Е2Е-1", [H("works")]: "Монтаж лотков" }]);
  for (const t of ["КабельныйЖурнал", "ДокументыКабелей", "Электролаборатория", "СредстваИзмерений"] as const) {
    const d = await e.port.read(t);
    if (d?.rows.length)
      await e.port.remove(
        t,
        d.rows.map((_, i) => i),
      );
  }
  const p = await open("acts");
  await p.getByText("Монтаж лотков").first().click();
  const note = p.locator(".ac-note").filter({ hasText: "Не нужны этому акту" });
  await note.waitFor({ timeout: 15_000 });
  const text = await note.innerText();
  assert.match(text, /КЖ|Кабельный журнал/);
  assert.match(text, /изоляц|Протокол/i);
  const broken = await p.locator(".ac-note-bad").allInnerTexts();
  assert.ok(!broken.some((t) => /КЖ|Кабельный журнал|изоляц/i.test(t)), `не должны быть «не печатаются»: ${broken.join(" | ")}`);
  await p.close();
});

test("«Схемы из папки»: файл с номером акта в имени находится, привязывается к акту и попадает в «Схемы» со ссылкой", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const { mkdtempSync, writeFileSync, mkdirSync } = await import("node:fs");
  const { join } = await import("node:path");
  const { tmpdir } = await import("node:os");
  const dir = mkdtempSync(join(tmpdir(), "idk-schemes-"));
  mkdirSync(join(dir, "Этаж 1"));
  const pdf = "%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj 2 0 obj<</Type/Pages/Kids[]/Count 0>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF";
  writeFileSync(join(dir, "Этаж 1", "Схема Е2Е-2 лотки.pdf"), pdf);
  writeFileSync(join(dir, "прочее.pdf"), pdf);
  const H = (k: string) => column("Акты", k).header;
  const actsNow = (await e.port.read("Акты"))!;
  if (!actsNow.rows.some((r) => String(r[actsNow.headers.indexOf(H("baseNumber"))] ?? "") === "Е2Е-2"))
    await e.port.insert("Акты", 0, [{ [H("baseNumber")]: "Е2Е-2", [H("works")]: "Монтаж кабеля" }]);

  const p = await open("home");
  await p.getByRole("tab", { name: /^Схемы/ }).click();
  await p.getByRole("button", { name: "Схемы из папки…" }).click();
  await p.locator(".sff input.mono").fill(dir);
  await p.getByRole("button", { name: "Найти файлы" }).click();
  const row = p.locator(".sff-table tr").filter({ hasText: "Схема Е2Е-2 лотки.pdf" });
  await row.waitFor({ timeout: 15_000 });
  assert.equal(await row.locator("select").inputValue(), "Е2Е-2");
  assert.equal(await p.locator(".sff-table tr").filter({ hasText: "прочее.pdf" }).locator("select").inputValue(), "");
  await p.getByRole("button", { name: /Добавить отмеченные \(1\)/ }).click();
  await p.getByText("Добавлено схем: 1.").waitFor({ timeout: 15_000 });

  const sheet = (await e.port.read("Схемы"))!;
  const S = (k: string) => sheet.headers.indexOf(column("Схемы", k).header);
  const added = sheet.rows.filter((r) => String(r[S("act")]) === "Е2Е-2");
  assert.equal(added.length, 1, JSON.stringify(sheet.rows));
  assert.equal(String(added[0]![S("number")]), "Схема Е2Е-2 лотки");
  assert.equal(String(added[0]![S("file")]), "Схема Е2Е-2 лотки.pdf");

  // 0.52.17: «Отменить» внизу окна убирает добавленную схему.
  await p.getByRole("button", { name: /Отменить: новая строка в «Схемы»/ }).click();
  await p.getByText(/Отменено: новая строка в «Схемы»/).waitFor({ timeout: 15_000 });
  const after = (await e.port.read("Схемы"))!;
  assert.equal(after.rows.filter((r) => String(r[S("act")]) === "Е2Е-2").length, 0, JSON.stringify(after.rows));
  await p.close();
});

test("«Документы по сканам → Из папки»: уже приложенный скан пропускается, новый разбирается", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const { mkdtempSync, writeFileSync } = await import("node:fs");
  const { join } = await import("node:path");
  const { tmpdir } = await import("node:os");
  const { PDFDocument, StandardFonts } = await import("pdf-lib");
  const doc = await PDFDocument.create();
  const page = doc.addPage();
  page.drawText("Certificate of conformity No RU C-RU.AB12.B.00123 valid until 01.01.2030", {
    x: 30,
    y: 700,
    size: 11,
    font: await doc.embedFont(StandardFonts.Helvetica),
  });
  const bytes = await doc.save();
  const dir = mkdtempSync(join(tmpdir(), "idk-scans-"));
  writeFileSync(join(dir, "старый.pdf"), bytes);
  writeFileSync(join(dir, "новый сертификат.pdf"), bytes);
  const M = (k: string) => column("Материалы", k).header;
  await e.port.insert("Материалы", 0, [
    { [M("name")]: "Кабель Е2Е", [M("unit")]: "м", [M("d1type")]: "Сертификат соответствия", [M("d1number")]: "1", [M("d1file")]: "старый.pdf" },
  ]);

  const p = await open("home");
  await p.getByRole("tab", { name: /^Материалы/ }).click();
  const box = p.locator(".scan-import").first();
  await box.getByRole("button", { name: "Из папки…" }).click();
  await box.locator("input.mono").fill(dir);
  await box.getByRole("button", { name: "Разобрать новые сканы" }).click();
  const card = box.locator(".scan-card").filter({ hasText: "новый сертификат.pdf" });
  await card.waitFor({ timeout: 20_000 });
  await card.getByText("читаю").waitFor({ state: "detached", timeout: 60_000 });
  assert.equal(await box.locator(".scan-card").filter({ hasText: "старый.pdf" }).count(), 0, "приложенный скан не предлагается");
  // Повторное нажатие: новых нет — оба уже в списке или приложены.
  await box.getByRole("button", { name: "Из папки…" }).click();
  await box.getByRole("button", { name: "Разобрать новые сканы" }).click();
  await box.getByText(/Новых сканов в папке нет/).waitFor({ timeout: 10_000 });
  await p.close();
});

test("скан схемы с другого компьютера: вместо текста ошибки — «нет на этом компьютере» и «Привязать сканы»", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const S = (k: string) => column("Схемы", k).header;
  const at = await e.port.insert("Схемы", 0, [
    { [S("act")]: "Е2Е-1", [S("kind")]: "Схема", [S("number")]: "Чужая-1", [S("name")]: "Чужая-1", [S("file")]: "Чужая-1.pdf" },
  ]);
  await e.port.write("Схемы", at, {}, { [S("file")]: `https://localhost:3443/api/files/987654?sha=${"a".repeat(64)}` });
  const p = await open("home");
  await p.getByRole("tab", { name: /^Схемы/ }).click();
  await p.getByText("Чужая-1", { exact: false }).first().click();
  const box = p.locator(".bk-scan-missing");
  await box.waitFor({ timeout: 15_000 });
  assert.match(await box.innerText(), /нет на этом компьютере/);
  assert.equal(await box.getByRole("button", { name: "Привязать сканы" }).count(), 1);
  assert.equal(await p.locator(".bk-scan iframe").count(), 0);
  await p.close();
});

test("узкое окно: прилипающий список строк не налезает на карточки справа внизу", async (t) => {
  if (!browser) return t.skip("нет браузера");
  const S = (k: string) => column("Схемы", k).header;
  await e.port.insert(
    "Схемы",
    0,
    Array.from({ length: 20 }, (_, i) => ({ [S("act")]: "Е2Е-1", [S("kind")]: "Схема", [S("number")]: `Н-${i + 1}`, [S("name")]: "Монтаж кабельных линий" })),
  );
  for (const width of [1110, 1400]) {
    const p = await open("home", width);
    await p.getByRole("tab", { name: /^Схемы/ }).click();
    await p.locator(".bk-row-body").nth(2).click();
    await p.locator(".bk-side > *").first().waitFor({ timeout: 15_000 });
    const overlap = await p.evaluate(() => {
      let el: HTMLElement | null = document.querySelector<HTMLElement>(".bk-side")!.parentElement;
      while (el && !(el.scrollHeight > el.clientHeight + 5 && getComputedStyle(el).overflowY !== "visible")) el = el.parentElement;
      (el ?? document.scrollingElement!).scrollTop = 1e6;
      const l = document.querySelector(".bk-list")!.getBoundingClientRect();
      return [...document.querySelectorAll(".bk-side > *")].some((s) => {
        const x = s.getBoundingClientRect();
        return x.left < l.right && x.right > l.left && x.top < l.bottom && x.bottom > l.top;
      });
    });
    assert.equal(overlap, false, `ширина ${width}`);
    await p.close();
  }
});
