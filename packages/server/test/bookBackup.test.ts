// 0.52.16: резервные копии книги Excel — файл в папке копий книги, 30 последних, «сегодня уже есть».
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { startTestServer } from "./helpers/server.ts";

test("копия книги: сохраняется, список, не-xlsx отклоняется", async () => {
  const s = await startTestServer();
  const book = Buffer.concat([Buffer.from("PK\u0003\u0004"), Buffer.alloc(100, 1)]);
  const q = `name=${encodeURIComponent("Объект: корпус 1.xlsx")}`;
  assert.equal((await s.req("GET", `/api/book-backup?${q}`)).json.today, false);
  const r = await s.raw("POST", `/api/book-backup?${q}`, { headers: { "content-type": "application/octet-stream" }, body: book });
  assert.equal(r.status, 201);
  const j = await r.json();
  assert.ok(existsSync(j.path) && readFileSync(j.path).equals(book));
  assert.match(j.folder, /Объект_ корпус 1$/);
  const second = await (await s.raw("POST", `/api/book-backup?${q}`, { body: book })).json();
  assert.notEqual(second.file, j.file, "две копии в одну минуту — разные файлы");
  const list = (await s.req("GET", `/api/book-backup?${q}`)).json;
  assert.equal(list.today, true);
  assert.equal(list.items.length, 2);
  assert.equal((await s.raw("POST", `/api/book-backup?${q}`, { body: "не книга" })).status, 400);
});
