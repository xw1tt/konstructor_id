// 0.52.14: устаревшие задания убираются из памяти без нового запроса.
import { test } from "node:test";
import assert from "node:assert/strict";
import { sweepOnce } from "@idk/server/routes/sweep";

test("sweepOnce: удаляет только устаревшие", () => {
  const m = new Map([
    ["old", { at: 0 }],
    ["new", { at: 900 }],
  ]);
  sweepOnce(m, 500, () => 1000);
  assert.deepEqual([...m.keys()], ["new"]);
});
