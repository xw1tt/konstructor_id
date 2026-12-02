// 0.52.10: постоянные тексты документов — по умолчанию набора форм, свои из книги, подстановки.
import { test } from "node:test";
import assert from "node:assert/strict";
import { docText } from "@idk/shared/docs/texts";
import { applyBookOverride, BUILTIN_SBD, EMPTY_OVERRIDE, isEmptyOverride } from "@idk/shared/forms/template";

test("п.3 АОСР по умолчанию: «ТИ» — наименование ВД своего набора, знак препинания между реестрами", () => {
  assert.equal(
    docText({}, "aosr.p3", "ti", { РИМ: "№ 1-РМ", ВД: "№ 1-ВД" }),
    "Согласно реестру использованных материалов № 1-РМ, ведомости смонтированного электрооборудования и материалов № 1-ВД",
  );
  assert.match(docText({}, "aosr.p3", "sbd", { РИМ: "1", ВД: "2" }), /1, ведомости смонтированного оборудования, технических средств и материалов 2$/);
  assert.equal(docText({}, "aosr.p3", "kam"), "Согласно реестра примененных материалов");
});

test("свой текст заменяет по умолчанию; пустой — по умолчанию; неизвестная подстановка остаётся", () => {
  assert.equal(docText({ "aosr.p3": "  Свой {РИМ}  и {Х} " }, "aosr.p3", "ti", { РИМ: "№ 7" }), "Свой № 7 и {Х}");
  assert.equal(docText({ "aosr.p4": "   " }, "aosr.p4", "ti"), "Согласно реестру приложений");
});

test("тексты книги ложатся поверх шаблона", () => {
  const o = { ...EMPTY_OVERRIDE, texts: { "name.vd": "Ведомость смонтированного электрооборудования" } };
  assert.ok(isEmptyOverride(EMPTY_OVERRIDE));
  assert.ok(!isEmptyOverride(o));
  assert.equal(applyBookOverride(BUILTIN_SBD, o).print.texts["name.vd"], "Ведомость смонтированного электрооборудования");
});
