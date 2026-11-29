// План 14, задачи 3–4: формы набора «ТИ» — ВД, РМ, РП, КЖ; выбор формы по опциям печати.
import { buildDocDataFromBundle } from "@idk/server/print/fromBundle";
import { test, after } from "node:test";
import assert from "node:assert/strict";
import { readBook } from "@idk/shared/workbook/records";
import { MemoryWorkbook } from "@idk/shared/workbook/memory";
import { defaultImportant } from "@idk/shared/workbook/important";
import { buildBundle } from "@idk/shared/workbook/bundle";
import { PrintOptions } from "@idk/shared/templates";
import { renderBundlePdf } from "@idk/server/routes/print";
import { tiVdHtml, tiRmHtml, tiRpHtml } from "@idk/server/print/templates/ti";
import { tiDocData, rmGroups } from "@idk/server/print/tiData";
import { closeBrowser } from "@idk/server/print/browser";
import { aov1Records, AOV1 } from "../../shared/test/fixtures/aov1Book.ts";
import { pdfPages } from "./helpers/pdftext.ts";

after(() => closeBrowser());

const TI = PrintOptions.parse({ formSet: "ti" });
const bundle = async (patch: (r: any) => void = () => {}) => {
  const r: any = aov1Records();
  patch(r);
  const res = buildBundle(await readBook(new MemoryWorkbook(r)), AOV1, defaultImportant());
  assert.deepEqual(res.issues, []);
  return res.bundle!;
};

test("ВД «ТИ»: шапка, номер, графы, марка (иначе артикул), подписи пяти ролей", async () => {
  const b = await bundle();
  const d = tiDocData(b);
  const h = tiVdHtml(d);
  assert.match(h, /ООО &quot;Велесстрой&quot;/, "подрядчик — выполнивший работы акта");
  assert.match(h, /\(подрядная организация\)/);
  assert.match(h, />Москва</);
  assert.match(h, /\(заказчик\)/);
  assert.match(h, /&quot;28&quot; июля 2026г\./);
  assert.match(h, new RegExp(`ВЕДОМОСТЬ № ${AOV1.replace(/\./g, "\\.")}\\.ВД`));
  assert.match(h, /СМОНТИРОВАННОГО ЭЛЕКТРООБОРУДОВАНИЯ И МАТЕРИАЛОВ/);
  for (const g of ["№ п/п", "Наименование электрооборудования, комплекта", "Тип, марка", "Кол-во", "Ед. изм.", "Примечания"]) assert.ok(h.includes(g), g);
  const first = b.materials.find((m) => m.id === b.actMaterials[0].materialId)!;
  assert.ok(h.includes(first.mark || first.article));
  assert.equal((h.match(/class="ti-sign"/g) ?? []).length, 5);
  assert.match(h, /Валерьянов А\.А\./);
  assert.match(h, /\(фамилия, инициалы, подпись\)/);
});

test("РМ «ТИ»: строки документов, под ними их материалы с номерами; документ без даты — «б/д»", async () => {
  const b = await bundle((r) => {
    r["ДокументыКачества"][0]["Дата"] = null;
    r["ДокументыКачества"][0]["Действует до"] = null;
  });
  const d = tiDocData(b);
  assert.ok(d.rm.length > 0);
  assert.ok(d.rm.every((g) => g.items.length > 0));
  const nums = d.rm.flatMap((g) => g.items.map((i) => i.n));
  assert.deepEqual(
    nums,
    nums.map((_, i) => i + 1),
    "материалы пронумерованы подряд",
  );
  assert.ok(d.rm.some((g) => g.docs.some((x) => x.date === "б/д")));
  const h = tiRmHtml(d);
  assert.match(h, /применённых материалов/);
  assert.match(h, new RegExp(`№${AOV1.replace(/\./g, "\\.")}\\.РМ`));
  assert.match(h, new RegExp(`к АОСР ${AOV1.replace(/\./g, "\\.")} от 28\\.07\\.2026г\\.`));
  assert.equal(
    (h.match(/class="ti-doc"/g) ?? []).length,
    d.rm.reduce((n, g) => n + g.docs.length, 0),
  );
});

test("РП «ТИ»: документы качества акта с листами", async () => {
  const b = await bundle();
  const d = tiDocData(b);
  const h = tiRpHtml(d);
  assert.match(h, /документов, подтверждающих соответствие работ/);
  assert.match(h, new RegExp(`№${AOV1.replace(/\./g, "\\.")}\\.РП`));
  assert.equal((h.match(/<tr class="row">/g) ?? []).length, d.rp.length);
  // 0.52.4: исполнительные схемы и документы акта, затем документы качества; ВД в РП «ТИ» не попадает.
  assert.equal(d.rp.length, b.documents.length + b.qualityDocs.length);
  assert.ok(!d.rp.some((r) => /ведомость/i.test(r.type)), "ВД — не в реестре приложений «ТИ»");
  assert.match(d.rp[0].type, /схема/i);
  assert.ok(h.includes(">Лист<"));
});

test("печать по опциям: ВД и РИМ — форма набора; РП; имена файлов по нумерации набора", async () => {
  const b = await bundle();
  const vd = await renderBundlePdf(b, "vd", "ti", TI);
  assert.equal(vd.name, `${AOV1}.ВД.pdf`);
  assert.match((await pdfPages(vd.pdf)).join(" "), /СМОНТИРОВАННОГО ЭЛЕКТРООБОРУДОВАНИЯ/);
  const rim = await renderBundlePdf(b, "rim", "ti", TI);
  assert.equal(rim.name, `${AOV1}.РМ.pdf`);
  assert.match((await pdfPages(rim.pdf)).join(" "), /применённых материалов/);
  const rp = await renderBundlePdf(b, "rp", "ti", TI);
  assert.equal(rp.name, `${AOV1}.РП.pdf`);
  const aosr = await renderBundlePdf(b, "aosr", "ti", TI);
  assert.equal(aosr.name, `${AOV1}.pdf`);
  const sbdVd = await renderBundlePdf(b, "vd", "ti", PrintOptions.parse({ formSet: "ti", forms: { vd: "sbd" } }));
  assert.match(
    (await pdfPages(sbdVd.pdf)).join(" "),
    /Ведомость смонтированного оборудования, технических средств и материалов/,
    "форма ВД «СБД» в наборе «ТИ»",
  );
});

test("КЖ «ТИ»: шапка, номер по набору, графы способов прокладки; 120 кабелей — шапка таблицы на страницах; протокол — №акт.П", async () => {
  const { buildCableBundle } = await import("@idk/shared/workbook/cables");
  const recs: any = aov1Records();
  recs["ДокументыКабелей"] = [];
  const first = recs["КабельныйЖурнал"][0];
  recs["КабельныйЖурнал"] = Array.from({ length: 120 }, (_, i) => ({
    ...first,
    "Обозначение кабеля, жгута, трубы": `N-${i + 1}`,
    "Труба гладкая, м": 5,
    "Труба гофрированная, м": 2,
  }));
  const b = buildCableBundle(await readBook(new MemoryWorkbook(recs)), AOV1, defaultImportant(), "kj", { set: "ti" }).bundle!;
  const kj = await renderBundlePdf(b, "kj", "ti", TI);
  assert.equal(kj.name, `${AOV1}.КЖ.pdf`);
  const pages = await pdfPages(kj.pdf);
  assert.ok(pages.length >= 3, String(pages.length));
  assert.match(pages[0], new RegExp(`Кабельный журнал №${AOV1.replace(/\./g, "\\.")}\\.КЖ`));
  assert.match(pages[0], /\(подрядная организация\)/);
  for (const [i, t] of pages.entries()) if (/N-\d/.test(t)) assert.match(t, /Труба гофрированная/, `шапка на странице ${i + 1}`);
  const all = pages.join(" ");
  assert.match(all, /N-120/);
  assert.match(all, /Итого всего/);
  assert.match(all, /в т\.ч\. \S[^]*? с учетом кф запаса 2%/, "запас — в строке марки");
  assert.doesNotMatch(all, /(^|\s)с учетом кф запаса 2%\s*\d+\s+\d+\s+\d+/, "отдельной строки запаса со способами нет");
  assert.match(all, /Принял:/);
  const ipB = buildCableBundle(await readBook(new MemoryWorkbook(recs)), AOV1, defaultImportant(), "ip", { set: "ti" }).bundle!;
  const ip = await renderBundlePdf(ipB, "ip", "ti", TI);
  assert.equal(ip.name, `${AOV1}.П.pdf`);
  assert.match((await pdfPages(ip.pdf)).join(" "), new RegExp(`Протокол №${AOV1.replace(/\./g, "\\.")}\\.П`));
});

test("РМ «ТИ»: несколько документов одного материала — сначала документы, затем материал один раз", () => {
  const d = (id: string, m: number[]) => ({ id, materialIds: m });
  const g = rmGroups([d("п1", [1]), d("с1", [1]), d("п2", [2]), d("общий", [1, 2])], [{ materialId: 1 }, { materialId: 2 }]);
  assert.deepEqual(
    g.map((x) => [x.docs.map((y) => y.id), x.mats.map((m) => m.materialId)]),
    [
      [["п1", "с1"], [1]],
      [["п2"], [2]],
      [["общий"], [1, 2]],
    ],
  );
});

test("0.52.3: АОСР «ТИ» — больше 5 приложений в п.4 ссылкой на реестр приложений, до 5 — списком", async () => {
  const b = await bundle();
  assert.ok(b.documents.length > 5);
  assert.deepEqual(buildDocDataFromBundle(b, "aosr", TI).p4, ["Согласно реестру приложений"]);
  const few = { ...b, documents: b.documents.slice(0, 3) };
  const p4 = buildDocDataFromBundle(few, "aosr", TI).p4;
  assert.equal(p4.length, 3);
  assert.match(p4[0], /Исполнительная схема/);
});
