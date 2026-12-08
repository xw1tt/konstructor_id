// 0.52.17: отчёт «Сообщить о проблеме» уходит на сервер сканов с его ключом — своего секрета в программе нет.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { startTestServer } from "./helpers/server.ts";
import { ReportInbox, REPORTS_PER_HOUR, reportName } from "../src/hub/reports.ts";

const via =
  (base: string): typeof fetch =>
  (url, init) =>
    fetch(String(url).replace("https://hub.example", base), init);

test("отчёт: собран на компьютере → отправлен на сервер сканов → виден и скачивается с другого компьютера", async () => {
  const hub = await startTestServer({ hubToken: "secret-123" });
  const a = await startTestServer({ fetchImpl: via(hub.url), reportsDir: mkdtempSync(join(tmpdir(), "idk-rep-")), telegram: null });
  const b = await startTestServer({ fetchImpl: via(hub.url) });

  const made = await a.req("POST", "/api/report", { description: "КЖ не печатается" });
  assert.equal(made.status, 201);
  assert.equal(made.json.hub, false);
  assert.equal((await a.req("POST", `/api/report/${made.json.id}/send`)).status, 409, "без сервера сканов — отказ");

  for (const pc of [a, b]) assert.equal((await pc.req("PUT", "/api/hub/config", { url: "https://hub.example/", token: "secret-123" })).status, 200);
  const again = await a.req("POST", "/api/report", { description: "КЖ не печатается" });
  assert.equal(again.json.hub, true);
  const sent = await a.req("POST", `/api/report/${again.json.id}/send`);
  assert.equal(sent.status, 200, JSON.stringify(sent.json));
  assert.equal(sent.json.where, "на сервер сканов");

  const list = await b.req("GET", "/api/hub/inbox");
  assert.equal(list.json.reports.length, 1);
  assert.equal(list.json.reports[0].name, again.json.name);
  const zip = await b.raw("GET", `/api/hub/inbox/${encodeURIComponent(again.json.name)}`);
  assert.equal(zip.status, 200);
  const bytes = Buffer.from(await zip.arrayBuffer());
  assert.equal(bytes.subarray(0, 2).toString(), "PK");

  // Без ключа отчёты на сервере не видны и не принимаются.
  assert.equal((await hub.raw("GET", "/api/hub/reports")).status, 401);
  assert.equal((await hub.raw("PUT", "/api/hub/report", { body: bytes })).status, 401);
  // Не архив — отказ.
  assert.equal((await hub.raw("PUT", "/api/hub/report", { headers: { authorization: "Bearer secret-123" }, body: Buffer.from("hello") })).status, 400);
});

test("приём отчётов: не больше 20 в час, имена без путей, одинаковые имена не затираются", () => {
  let t = 0;
  const box = new ReportInbox(mkdtempSync(join(tmpdir(), "idk-inbox-")), () => t);
  const zip = Buffer.from("PK\u0003\u0004 архив");
  assert.equal(box.save("отчёт.zip", zip).name, "отчёт.zip");
  assert.equal(box.save("отчёт.zip", zip).name, "отчёт (2).zip");
  for (let i = 2; i < REPORTS_PER_HOUR; i++) box.save(`r${i}.zip`, zip);
  assert.throws(() => box.save("лишний.zip", zip), /Слишком много/);
  t += 3600_001;
  assert.ok(box.save("лишний.zip", zip));
  assert.equal(reportName("../../etc/passwd.zip"), "passwd.zip");
  assert.equal(reportName("a.exe"), null);
  assert.equal(box.path("../x.zip"), null);
});

test("общие шаблоны: выложен с компьютера А, на компьютере Б загружается и заменяет свою копию без смены id", async () => {
  const { BUILTIN_SBD } = await import("@idk/shared/forms/template");
  const hub = await startTestServer({ hubToken: "secret-123" });
  const a = await startTestServer({ fetchImpl: via(hub.url) });
  const b = await startTestServer({ fetchImpl: via(hub.url) });
  assert.deepEqual((await b.req("GET", "/api/shared-templates")).json, { configured: false, items: [] });
  for (const pc of [a, b]) assert.equal((await pc.req("PUT", "/api/hub/config", { url: "https://hub.example/", token: "secret-123" })).status, 200);

  const tpl = (await a.req("POST", "/api/templates", { name: "Эталон/офис", from: BUILTIN_SBD.id })).json;
  const pub = await a.req("POST", "/api/shared-templates/publish", { id: tpl.id });
  assert.equal(pub.status, 200, JSON.stringify(pub.json));
  assert.equal(pub.json.name, "Эталон_офис.idk-template");

  const list = (await b.req("GET", "/api/shared-templates")).json;
  assert.equal(list.items.length, 1);
  const got = await b.req("POST", "/api/shared-templates/install", { name: "Эталон_офис.idk-template" });
  assert.equal(got.status, 201);
  assert.equal(got.json.name, "Эталон/офис");

  // Новая версия эталона заменяет загруженную копию на Б — тот же id, новое имя.
  await a.req("PUT", `/api/templates/${tpl.id}`, { ...tpl, name: "Эталон/офис", docs: tpl.docs, print: { ...tpl.print, startNumber: 7 } });
  await a.req("POST", "/api/shared-templates/publish", { id: tpl.id });
  const again = await b.req("POST", "/api/shared-templates/install", { name: "Эталон_офис.idk-template", replace: got.json.id });
  assert.equal(again.status, 201);
  assert.equal(again.json.id, got.json.id);
  assert.equal((await b.req("GET", "/api/templates")).json.filter((t: { name: string }) => t.name === "Эталон/офис").length, 1);
  // Встроенный не заменяется.
  assert.equal((await b.req("POST", "/api/shared-templates/install", { name: "Эталон_офис.idk-template", replace: BUILTIN_SBD.id })).status, 400);
});
