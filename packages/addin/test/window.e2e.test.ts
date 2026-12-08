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
