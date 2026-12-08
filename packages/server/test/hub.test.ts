// 0.52: сервер сканов — скан, загруженный на одном компьютере, открывается на другом без ручного копирования.
import { test } from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { startTestServer } from "./helpers/server.ts";
import { makePdf } from "./helpers/pdf.ts";

const wait = async (cond: () => Promise<boolean>, ms = 5000) => {
  const end = Date.now() + ms;
  while (Date.now() < end) {
    if (await cond()) return;
    await new Promise((r) => setTimeout(r, 50));
  }
  throw new Error("не дождались");
};

test("скан с компьютера А попадает на сервер и открывается на компьютере Б по ссылке книги", async () => {
  const hub = await startTestServer({ hubToken: "secret-123" });
  const via =
    (base: string): typeof fetch =>
    (url, init) =>
      fetch(String(url).replace("https://hub.example", base), init);
  const a = await startTestServer({ fetchImpl: via(hub.url) });
  const b = await startTestServer({ fetchImpl: via(hub.url) });
  for (const pc of [a, b]) assert.equal((await pc.req("PUT", "/api/hub/config", { url: "https://hub.example/", token: "secret-123" })).status, 200);
  assert.equal((await a.req("POST", "/api/hub/test")).json.ok, true);

  const pdf = await makePdf(2);
  const sha = createHash("sha256").update(pdf).digest("hex");
  const up = await a.raw("POST", "/api/files", {
    headers: { "content-type": "application/pdf", "x-file-name": encodeURIComponent("Паспорт.pdf") },
    body: Buffer.from(pdf),
  });
  assert.equal(up.status, 201);
  await wait(async () => (await a.req("GET", "/api/hub/status")).json.pushed === 1);

  // Компьютер Б: такого файла нет — ссылка из книги скачивает его с сервера.
  const got = await b.raw("GET", `/api/files/1?sha=${sha}`);
  assert.equal(got.status, 200);
  assert.equal(
    createHash("sha256")
      .update(Buffer.from(await got.arrayBuffer()))
      .digest("hex"),
    sha,
  );
  assert.match(decodeURIComponent(got.headers.get("content-disposition") ?? ""), /Паспорт\.pdf/);
  assert.equal((await b.req("GET", `/api/files/1/pages?sha=${sha}`)).json.pages, 2);

  // Фоновая сверка: неизвестный скан — «нет ни здесь, ни на сервере».
  const other = "a".repeat(64);
  await b.req("POST", "/api/hub/sync", { shas: [sha, other] });
  await wait(async () => !(await b.req("GET", "/api/hub/status")).json.running);
  assert.equal((await b.req("GET", "/api/hub/status")).json.missing, 1);
});

test("сервер сканов: без ключа — отказ; без IDK_HUB_TOKEN — выключен; адрес только https", async () => {
  const hub = await startTestServer({ hubToken: "k" });
  assert.equal((await hub.raw("GET", "/api/hub/ping")).status, 401);
  assert.equal((await hub.raw("GET", "/api/hub/ping", { headers: { authorization: "Bearer wrong" } })).status, 401);
  assert.equal((await hub.raw("GET", "/api/hub/ping", { headers: { authorization: "Bearer k" } })).status, 200);
  // 0.52.14: на сервере сканов настройки и сверки нет — нельзя перенастроить его на чужой адрес без ключа.
  for (const [m, p] of [
    ["GET", "/api/hub/config"],
    ["PUT", "/api/hub/config"],
    ["POST", "/api/hub/sync"],
    ["POST", "/api/hub/test"],
    ["GET", "/api/hub/status"],
  ] as const)
    assert.equal((await hub.raw(m, p)).status, 404, `${m} ${p}`);
  const plain = await startTestServer();
  assert.equal((await plain.raw("GET", "/api/hub/ping", { headers: { authorization: "Bearer k" } })).status, 404);
  assert.equal((await plain.req("PUT", "/api/hub/config", { url: "http://1.2.3.4", token: "k" })).status, 400);
  assert.deepEqual((await plain.req("GET", "/api/hub/config")).json, { url: "", hasToken: false, kind: "" });
});

test("0.52.1: общая папка вместо сервера — скан с компьютера А открывается на компьютере Б", async () => {
  const { tmpDir } = await import("./helpers/tmp.ts");
  const { existsSync } = await import("node:fs");
  const { join } = await import("node:path");
  const share = tmpDir();
  const a = await startTestServer();
  const b = await startTestServer();
  for (const pc of [a, b]) {
    const r = await pc.req("PUT", "/api/hub/config", { url: share });
    assert.equal(r.status, 200, JSON.stringify(r.json));
    assert.equal(r.json.kind, "folder");
  }
  assert.match((await a.req("POST", "/api/hub/test")).json.message, /Общая папка доступна/);
  const pdf = Buffer.from(await makePdf(3));
  const sha = createHash("sha256").update(pdf).digest("hex");
  await a.raw("POST", "/api/files", { headers: { "content-type": "application/pdf", "x-file-name": encodeURIComponent("Сертификат.pdf") }, body: pdf });
  await wait(async () => existsSync(join(share, "Конструктор ИД — сканы", sha.slice(0, 2), `${sha}.json`)));
  const got = await b.raw("GET", `/api/files/7?sha=${sha}`);
  assert.equal(got.status, 200);
  assert.equal(
    createHash("sha256")
      .update(Buffer.from(await got.arrayBuffer()))
      .digest("hex"),
    sha,
  );
  assert.match(decodeURIComponent(got.headers.get("content-disposition") ?? ""), /Сертификат\.pdf/);
  // Папка пропала (VPN выключен) — понятное сообщение, а не «нет файла».
  const c = await startTestServer();
  const gone = tmpDir();
  await c.req("PUT", "/api/hub/config", { url: gone });
  const { rmSync } = await import("node:fs");
  rmSync(gone, { recursive: true, force: true });
  const t = (await c.req("POST", "/api/hub/test")).json;
  assert.equal(t.ok, false);
  assert.match(t.message, /недоступна/);
  assert.equal((await c.req("PUT", "/api/hub/config", { url: "папка" })).status, 400);
});
