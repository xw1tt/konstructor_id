// 0.52.16: файлы папки (схемы, сканы пачкой) и импорт выбранных — только внутри папки.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { startTestServer } from "./helpers/server.ts";
import { tmpDir } from "./helpers/tmp.ts";
import { makePdf } from "./helpers/pdf.ts";

test("папка: список с подпапками, импорт, выход за папку запрещён", async () => {
  const dir = tmpDir();
  mkdirSync(join(dir, "АОВ1-1"));
  writeFileSync(join(dir, "АОВ1-1", "схема.pdf"), await makePdf(1));
  writeFileSync(join(dir, "заметка.txt"), "x");
  const s = await startTestServer();
  const l = (await s.req("POST", "/api/files/list-folder", { folder: dir })).json;
  assert.deepEqual(
    l.files.map((f: any) => f.path),
    ["АОВ1-1/схема.pdf"],
  );
  const r = (await s.req("POST", "/api/files/import", { folder: dir, paths: ["АОВ1-1/схема.pdf", "../x.pdf", "заметка.txt"] })).json;
  assert.equal(r.items[0].ok, true);
  assert.equal(r.items[0].name, "схема.pdf");
  assert.equal(r.items[1].ok, false);
  assert.equal(r.items[2].ok, false);
  assert.equal((await s.raw("GET", `/api/files/${r.items[0].id}`)).status, 200);
  assert.equal((await s.req("POST", "/api/files/list-folder", { folder: join(dir, "нет") })).status, 404);
});
