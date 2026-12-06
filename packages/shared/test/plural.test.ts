import { test } from "node:test";
import assert from "node:assert/strict";
import { plural } from "@idk/shared/plural";

test("склонение по числу", () => {
  const f = (n: number) => `${n} ${plural(n, "акт", "акта", "актов")}`;
  assert.deepEqual([1, 2, 5, 11, 12, 21, 22, 30, 111, 0].map(f), [
    "1 акт",
    "2 акта",
    "5 актов",
    "11 актов",
    "12 актов",
    "21 акт",
    "22 акта",
    "30 актов",
    "111 актов",
    "0 актов",
  ]);
});
