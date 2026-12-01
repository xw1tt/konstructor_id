// План 14, задача 4: кабельный журнал набора «ТИ» — длины, итоги, запас; пакет без шифра журнала и № протокола.
import { test } from "node:test";
import assert from "node:assert/strict";
import { tiJournal } from "@idk/shared/acts/cableDocs";
import { CableRow } from "@idk/shared/workbook/cableTypes";
import { buildCableBundle } from "@idk/shared/workbook/cables";
import { readBook } from "@idk/shared/workbook/records";
import { MemoryWorkbook } from "@idk/shared/workbook/memory";
import { defaultImportant } from "@idk/shared/workbook/important";
import { aov1Records, AOV1 } from "./fixtures/aov1Book.ts";
import { TABLES, RETIRED_COLUMNS } from "@idk/shared/workbook/schema";

const row = (p: Partial<CableRow>) => CableRow.parse({ designation: "N-1", cableMark: "КСПЭВПнг(А)-HF 2х2х0.97", ...p });

test("факт = сумма способов прокладки; частично заполнено — сумма заполненных; пусто — длина кабеля", () => {
  const j = tiJournal(
    [row({ tray: 0, smoothPipe: 9, corrugatedPipe: 5, projectLength: 15 }), row({ smoothPipe: 7, cableLength: 99 }), row({ cableLength: 12 })],
    2,
  );
  const cables = j.lines.filter((l) => l.kind === "cable");
  assert.deepEqual(
    cables.map((c) => c.kind === "cable" && [c.project, c.fact, c.tray, c.smooth, c.corrugated]),
    [
      ["15", "14", "0", "9", "5"],
      ["-", "7", "", "7", ""],
      ["-", "12", "", "", ""],
    ],
  );
});

test("группы, итоги по способам, «в т.ч.» по маркам, запас N % вверх до целого", () => {
  const j = tiJournal(
    [
      row({ group: "2 этаж, отм. +5.400", tray: 0, smoothPipe: 9, corrugatedPipe: 5, projectLength: 15 }),
      row({ group: "2 этаж, отм. +5.400", smoothPipe: 7, corrugatedPipe: 5, projectLength: 10 }),
      row({ group: "3 этаж", cableMark: "UTP 4x2x0.52", tray: 10, smoothPipe: 1 }),
    ],
    2,
  );
  assert.deepEqual(
    j.lines.filter((l) => l.kind === "group").map((l) => l.kind === "group" && l.title),
    ["2 этаж, отм. +5.400", "3 этаж"],
  );
  assert.deepEqual(j.total, { tray: "10", smooth: "17", corrugated: "10" });
  assert.deepEqual(j.byMark, [
    { mark: "КСПЭВПнг(А)-HF 2х2х0.97", project: "25", fact: "26", factReserve: "27", reserveLabel: true },
    { mark: "UTP 4x2x0.52", project: "-", fact: "11", factReserve: "12", reserveLabel: true },
  ]);
  assert.deepEqual(j.totalReserve, { tray: "11", smooth: "18", corrugated: "11" }, "0.52.4: «Итого всего» с кф запаса");
  assert.deepEqual(j.reserve, { pct: "2", fact: "38", tray: "11", smooth: "18", corrugated: "11" }, "37 × 1,02 = 37,74 → 38");
});

test("пакет КЖ и протокола в наборе «ТИ» без строки «ДокументыКабелей»; в «СБД» — ошибка, как раньше", async () => {
  const recs: any = aov1Records();
  recs["ДокументыКабелей"] = [];
  const book = await readBook(new MemoryWorkbook(recs));
  const ti = buildCableBundle(book, AOV1, defaultImportant(), "kj", { set: "ti" });
  assert.deepEqual(ti.issues, []);
  assert.equal(ti.bundle!.cables!.doc, null);
  assert.deepEqual(buildCableBundle(book, AOV1, defaultImportant(), "ip", { set: "ti" }).issues, []);
  const sbd = buildCableBundle(book, AOV1, defaultImportant(), "kj");
  assert.ok(sbd.issues.some((i) => i.table === "ДокументыКабелей"));
});

test("новые столбцы книги попадают в строки пакета", async () => {
  const recs: any = aov1Records();
  recs["КабельныйЖурнал"][0]["Лоток, м"] = 3;
  recs["КабельныйЖурнал"][0]["Длина по проекту, м"] = 20;
  const b = buildCableBundle(await readBook(new MemoryWorkbook(recs)), AOV1, defaultImportant(), "kj", { set: "ti" }).bundle!;
  assert.equal(b.cables!.rows[0].tray, 3);
  assert.equal(b.cables!.rows[0].projectLength, 20);
});

test("0.28.2: знаков после запятой в итогах и строках марок — как разрядность в Excel; запас — вверх до этого знака", () => {
  const rows = [
    row({ group: "", tray: 1.234, smoothPipe: 2.5, corrugatedPipe: 0.25, projectLength: 10.05 }),
    row({ group: "", tray: 2.2, smoothPipe: 0, corrugatedPipe: 1.3, projectLength: 5 }),
  ];
  const as = tiJournal(rows, 10);
  assert.deepEqual(as.total, { tray: "3,434", smooth: "2,5", corrugated: "1,55" });
  assert.equal(as.byMark[0].fact, "7,484");
  assert.equal(as.byMark[0].factReserve, "9", "как раньше: 7,484 × 1,1 = 8,2324 → вверх до целого");
  const d0 = tiJournal(rows, 10, 0);
  assert.deepEqual(d0.total, { tray: "3", smooth: "3", corrugated: "2" });
  assert.deepEqual([d0.byMark[0].project, d0.byMark[0].fact, d0.byMark[0].factReserve], ["15", "7", "9"]);
  const d2 = tiJournal(rows, 10, 2);
  assert.deepEqual(d2.total, { tray: "3,43", smooth: "2,50", corrugated: "1,55" });
  assert.deepEqual([d2.byMark[0].project, d2.byMark[0].fact, d2.byMark[0].factReserve], ["15,05", "7,48", "8,24"]);
  assert.equal(d2.lines.find((l) => l.kind === "cable" && l.tray === "1,234") !== undefined, true, "строки кабелей — как в книге");
});

test("0.52.4: кф запаса по кабелю — сборка с заводским метражом без запаса в расчёте; «Итого всего» с запасом", () => {
  const ASM = "Кабельная сборка КСПВПнг(А)-HF 2х2х0.8";
  const rows = [
    row({ tray: 10, smoothPipe: 5, corrugatedPipe: 1 }),
    row({ designation: "N-2", cableMark: ASM, tray: 20, reserveCalc: false }),
    row({ designation: "N-3", cableMark: ASM, smoothPipe: 3, reserveCalc: false, reserveLabel: false }),
  ];
  const j = tiJournal(rows, 2);
  // Лоток: 10 × 1,02 = 10,2 → 11 (вверх до целого) + 20 без запаса = 31; гладкая: 5 × 1,02 → 6 + 3 = 9; гофра: 1,02 → 2.
  assert.deepEqual(j.totalReserve, { tray: "31", smooth: "9", corrugated: "2" });
  assert.deepEqual(j.total, { tray: "30", smooth: "8", corrugated: "1" });
  const asm = j.byMark.find((m) => m.mark === ASM)!;
  assert.equal(asm.factReserve, "23", "сборка: заводской метраж без кф запаса");
  assert.equal(asm.reserveLabel, true, "подпись «с учетом кф запаса» — пока хоть у одного кабеля марки не «нет»");
  const cable = j.byMark.find((m) => m.mark !== ASM)!;
  assert.equal(cable.factReserve, "17", "16 × 1,02 = 16,32 → 17");
  const off = tiJournal([row({ cableMark: ASM, tray: 20, reserveCalc: false, reserveLabel: false })], 2);
  assert.equal(off.byMark[0].reserveLabel, false);
  assert.equal(off.byMark[0].factReserve, "20");
});

test("0.52.5: «Кф запаса в расчёте/в наименовании» — по марке кабеля («ИзмеренияМарок»), для всех её линий", async () => {
  const recs: any = aov1Records();
  const mark = recs["ИзмеренияМарок"][0]["Марка"];
  recs["ИзмеренияМарок"][0]["Кф запаса в расчёте"] = "нет";
  const b = buildCableBundle(await readBook(new MemoryWorkbook(recs)), AOV1, defaultImportant(), "kj", { set: "ti" }).bundle!;
  const key = (x: string) => x.replace(/\s+/g, " ").trim();
  const same = b.cables!.rows.filter((r) => key(r.cableMark) === key(mark));
  assert.ok(same.length >= 1);
  for (const r of same) assert.equal(r.reserveCalc, false);
  for (const r of same) assert.equal(r.reserveLabel, true);
  for (const r of b.cables!.rows.filter((r) => key(r.cableMark) !== key(mark))) assert.equal(r.reserveCalc, true);
  assert.ok(!TABLES["КабельныйЖурнал"].columns.some((c) => c.key === "reserveCalc"), "в кабельном журнале по линиям — нет");
  assert.deepEqual(RETIRED_COLUMNS["КабельныйЖурнал"], ["Кф запаса в расчёте", "Кф запаса в наименовании"]);
});
