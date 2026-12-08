// 0.52.15: обновление из окна — проверка релиза на GitHub, скачивание установщика и запуск.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { startTestServer } from "./helpers/server.ts";
import { compareVersions, RELEASES_API } from "@idk/server/routes/update";

test("compareVersions", () => {
  assert.equal(compareVersions("0.52.14", "0.52.9"), 1);
  assert.equal(compareVersions("0.52", "0.52.0"), 0);
  assert.equal(compareVersions("0.51.9", "0.52"), -1);
  assert.equal(compareVersions("0.52.1", "разработка"), 1);
});

test("проверка и установка обновления", async () => {
  const exe = Buffer.from("MZ-установщик");
  const url = "https://github.com/xw1tt/konstructor_id/releases/download/v0.53.0/KonstruktorID-Setup-0.53.0.exe";
  const fetchImpl: typeof fetch = async (u) => {
    if (String(u) === RELEASES_API)
      return Response.json({
        tag_name: "v0.53.0",
        body: "## 0.53.0\n- новое",
        html_url: "https://github.com/x",
        assets: [
          { name: "KonstruktorID-Setup-0.53.0.exe", browser_download_url: url, size: exe.length },
          { name: "evil.exe", browser_download_url: "https://evil.example/x.exe", size: 1 },
        ],
      });
    if (String(u) === url) return new Response(exe);
    return new Response("", { status: 404 });
  };
  const launched: string[] = [];
  const s = await startTestServer({ fetchImpl, update: { current: () => "0.52.15", platform: "win32", launch: async (f) => void launched.push(f) } });
  const c = (await s.req("GET", "/api/update/check")).json;
  assert.equal(c.latest, "0.53.0");
  assert.equal(c.newer, true);
  assert.equal(c.asset.name, "KonstruktorID-Setup-0.53.0.exe");
  const r = await s.req("POST", "/api/update/install");
  assert.equal(r.status, 200, JSON.stringify(r.json));
  assert.equal(launched.length, 1);
  assert.deepEqual(readFileSync(launched[0]!), exe);

  const same = await startTestServer({
    fetchImpl,
    update: { current: () => "0.53.0", platform: "win32", launch: async () => assert.fail("не должно запускаться") },
  });
  assert.equal((await same.req("GET", "/api/update/check")).json.newer, false);
  assert.equal((await same.req("POST", "/api/update/install")).status, 409);
});
