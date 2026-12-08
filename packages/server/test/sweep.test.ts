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

test("0.52.15: DiskJobs — файл на диске, устаревший и лишний удаляются вместе с файлом", async () => {
  const { DiskJobs } = await import("@idk/server/routes/sweep");
  const { tmpDir } = await import("./helpers/tmp.ts");
  const { existsSync } = await import("node:fs");
  const { join } = await import("node:path");
  let t = 0;
  const j = new DiskJobs<{ name: string }>(join(tmpDir(), "jobs"), 100, 2, () => t);
  j.put("a", Buffer.from("A"), { name: "a.pdf" });
  const a = j.get("a")!;
  assert.ok(existsSync(a.path));
  assert.equal(j.read("a")!.toString(), "A");
  j.put("b", Buffer.from("B"), { name: "b" });
  j.put("c", Buffer.from("C"), { name: "c" });
  assert.equal(j.get("a"), null, "больше двух — самый старый удалён");
  assert.ok(!existsSync(a.path));
  t = 500;
  j.sweep();
  assert.equal(j.get("b"), null);
});
