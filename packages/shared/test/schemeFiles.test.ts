import { test } from "node:test";
import assert from "node:assert/strict";
import { matchSchemeFiles } from "@idk/shared/acts/schemeFiles";

const acts = ["АОВ1-1", "АОВ1-12", "К32.В.СТ.АОВ1.01.00.2"];

test("схемы из папки: номер в имени — целым словом, самый длинный", () => {
  const files = ["Схема АОВ1-12 лотки.pdf", "АОВ1-1_кабели.pdf", "АОВ1-123.pdf", "план.pdf", "К32.В.СТ.АОВ1.01.00.2 этаж 3.pdf"].map((path) => ({ path }));
  assert.deepEqual(matchSchemeFiles(files, acts, "name"), ["АОВ1-12", "АОВ1-1", null, null, "К32.В.СТ.АОВ1.01.00.2"]);
});

test("схемы из папки: папка = акт; авто — сначала папка", () => {
  const files = [{ path: "АОВ1-1/лотки АОВ1-12.pdf" }, { path: "Акт АОВ1-12/схема.pdf" }, { path: "прочее/АОВ1-1 схема.pdf" }];
  assert.deepEqual(matchSchemeFiles(files, acts, "folder"), ["АОВ1-1", "АОВ1-12", null]);
  assert.deepEqual(matchSchemeFiles(files, acts, "auto"), ["АОВ1-1", "АОВ1-12", "АОВ1-1"]);
  assert.deepEqual(matchSchemeFiles(files, acts, "name"), ["АОВ1-12", null, "АОВ1-1"]);
});

test("схемы из папки: короткий номер не цепляется к «Этаж 1»; папка «12» или «Акт 12» — акт", () => {
  const acts = ["ЭМ-1", "ЭМ-2", "ЭМ-12"];
  const files = [
    { path: "Этаж 1/Схема ЭМ-2 лотки.pdf" },
    { path: "Этаж 1/план.pdf" },
    { path: "12/схема.pdf" },
    { path: "Акт 2/схема.pdf" },
    { path: "лотки 12.pdf" },
  ];
  assert.deepEqual(matchSchemeFiles(files, acts, "auto"), ["ЭМ-2", null, "ЭМ-12", "ЭМ-2", "ЭМ-12"]);
  assert.deepEqual(matchSchemeFiles(files, acts, "folder"), [null, null, "ЭМ-12", "ЭМ-2", null]);
});
