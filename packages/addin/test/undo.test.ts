// 0.52.17: «Отменить» в окне — обёртка порта книги запоминает прежнее и возвращает его, проверив, что строки те же.
import { test } from "node:test";
import assert from "node:assert/strict";
import { MemoryWorkbook } from "@idk/shared/workbook/memory";
import { withUndo, undoOf } from "../src/book/undo.ts";
import type { BookPort } from "../src/book/bookPort.ts";

const setup = () => {
  const wb = new MemoryWorkbook({ Акты: [{ "Номер акта": "1" }, { "Номер акта": "2" }, { "Номер акта": "3" }] } as never);
  let t = 0;
  const clock = { tick: (ms: number) => (t += ms) };
  const store = Object.assign(Object.create(wb), {
    readMany: async (names: readonly string[]) => new Map(await Promise.all(names.map(async (n) => [n, await wb.read(n as never)] as const))),
  });
  const port = withUndo(store as unknown as BookPort, () => t);
  return { wb, port, u: undoOf(port)!, clock };
};
const numbers = async (wb: MemoryWorkbook) => (await wb.read("Акты"))!.rows.map((r) => r[0]);

test("отмена правки: две правки подряд — одно действие, возвращается исходное", async () => {
  const { wb, port, u, clock } = setup();
  assert.equal(u.label(), null);
  await port.read("Акты");
  await port.write("Акты", 1, { "Номер акта": "2а" });
  clock.tick(100);
  await port.write("Акты", 1, { "Номер акта": "2б" });
  assert.deepEqual(await numbers(wb), ["1", "2б", "3"]);
  assert.match(u.label()!, /правка «Акты», строка 2 и ещё 1/);
  await u.undo();
  assert.deepEqual(await numbers(wb), ["1", "2", "3"]);
  assert.equal(u.label(), null);
});

test("отмена вставки и удаления: строки уходят и возвращаются на свои места", async () => {
  const { wb, port, u, clock } = setup();
  await port.insert("Акты", 1, [{ "Номер акта": "1.1" }]);
  assert.deepEqual(await numbers(wb), ["1", "1.1", "2", "3"]);
  clock.tick(5000);
  await port.remove("Акты", [0, 2]);
  assert.deepEqual(await numbers(wb), ["1.1", "3"]);
  await u.undo();
  assert.deepEqual(await numbers(wb), ["1", "1.1", "2", "3"]);
  await u.undo();
  assert.deepEqual(await numbers(wb), ["1", "2", "3"]);
});

test("книгу поправили после действия — отмена отказывается и ничего не меняет", async () => {
  const { wb, port, u } = setup();
  await port.write("Акты", 0, { "Номер акта": "1а" });
  await wb.write("Акты", 0, { "Номер акта": "1б" });
  await assert.rejects(u.undo(), /уже изменили/);
  assert.deepEqual(await numbers(wb), ["1б", "2", "3"]);
});

test("вставка и правка вставленной строки подряд — отменяются вместе", async () => {
  const { wb, port, u } = setup();
  const at = await port.insert("Акты", 3, [{ "Номер акта": "4" }]);
  await port.write("Акты", at, { "Номер акта": "4а" });
  assert.deepEqual(await numbers(wb), ["1", "2", "3", "4а"]);
  await u.undo();
  assert.deepEqual(await numbers(wb), ["1", "2", "3"]);
});
