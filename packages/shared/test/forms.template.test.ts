// План 11: модель шаблона пользователя.
import { test } from "node:test";
import assert from "node:assert/strict";
import { BUILTIN_SBD, SBD_ID, UserTemplate, validateTemplate, BUILTIN_DOC_LABELS } from "@idk/shared/forms/template";

test("встроенный «СБД»: все встроенные документы по порядку", () => {
  assert.equal(BUILTIN_SBD.id, SBD_ID);
  assert.equal(SBD_ID, "sbd");
  assert.equal(BUILTIN_SBD.name, "СБД");
  assert.deepEqual(
    BUILTIN_SBD.docs.map((d) => d.kind === "builtin" && d.doc),
    ["aosr", "rim", "vd", "vor", "avk", "kj", "ip"],
  );
  assert.deepEqual(Object.fromEntries(Object.entries(BUILTIN_DOC_LABELS).slice(0, 7)), {
    aosr: "АОСР",
    rim: "РИМ",
    vd: "ВД",
    vor: "ВОР",
    avk: "АВК",
    kj: "КЖ",
    ip: "Протокол",
  });
  assert.equal(BUILTIN_DOC_LABELS.pav, "ПАВ", "протоколы плана 13 — по кодам справочника");
  assert.ok(UserTemplate.safeParse(BUILTIN_SBD).success);
});

test("проверка кодов своих документов", () => {
  const t = (codes: string[]) => ({ ...BUILTIN_SBD, id: "t-1", docs: codes.map((code) => ({ kind: "custom" as const, code, name: "Док", form: null })) });
  assert.deepEqual(validateTemplate(t(["АГИ", "агИ"])), ["Код «агИ» уже есть в шаблоне"]);
  assert.deepEqual(validateTemplate(t(["аоср"])), ["Код «аоср» занят встроенным документом"]);
  assert.deepEqual(validateTemplate(t(["А-1"])), ["Код «А-1»: 1–10 букв или цифр"]);
  assert.deepEqual(validateTemplate(t(["АГИ", "ИСП2"])), []);
  assert.deepEqual(validateTemplate({ ...t([]), name: "  " }), ["Укажите имя шаблона"]);
});

test("п.4 АОСР — настройка шаблона: у «СБД» перед первой схемой, старый шаблон без настройки читается", () => {
  assert.deepEqual(BUILTIN_SBD.print, { schemeEach: false, formSet: "sbd", forms: {}, kjReserve: 2, kjDecimals: null, blanks: {}, styles: {}, texts: {} });
  const old = UserTemplate.parse({ id: "t-1", name: "Старый", docs: [] });
  assert.deepEqual(old.print, { schemeEach: false, formSet: "sbd", forms: {}, kjReserve: 2, kjDecimals: null, blanks: {}, styles: {}, texts: {} });
  assert.deepEqual(UserTemplate.parse({ id: "t-1", name: "Т", docs: [], print: { schemeEach: true } }).print, {
    schemeEach: true,
    formSet: "sbd",
    forms: {},
    kjReserve: 2,
    kjDecimals: null,
    blanks: {},
    styles: {},
    texts: {},
  });
});

test("0.52.7: настройки книги поверх шаблона — документы выключены и добавлены, «Исполнительная схема» книги", async () => {
  const { applyBookOverride, parseBookOverride, BUILTIN_TI, docKey } = await import("@idk/shared/forms/template");
  assert.equal(applyBookOverride(BUILTIN_TI, null), BUILTIN_TI);
  const o = parseBookOverride(JSON.stringify({ off: ["rim"], add: ["vor", "kj"], schemeEach: true }))!;
  const t = applyBookOverride(BUILTIN_TI, o);
  assert.deepEqual(t.docs.map(docKey), ["aosr", "rp", "vd", "kj", "ip", "vor"]);
  assert.equal(t.print.schemeEach, true);
  assert.equal(t.id, BUILTIN_TI.id, "шаблон тот же — встроенный, с исправлениями новых версий");
  assert.equal(BUILTIN_TI.docs.length, 6, "встроенный шаблон не меняется");
  assert.equal(parseBookOverride("не json"), null);
  assert.equal(applyBookOverride(BUILTIN_TI, parseBookOverride(JSON.stringify({ schemeEach: null }))).print.schemeEach, false);
});
