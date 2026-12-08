// 0.52.18: ключи на диске — зашифрованными (на Windows — DPAPI). Здесь — подставной «шифровальщик».
import { test, after } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setSealer, sealSecret, openSecret, SEALED } from "../src/secret.ts";
import { AiStore } from "../src/ai/store.ts";
import { HubClient } from "../src/hub/hub.ts";
import { openDb } from "../src/db.ts";

const xor = (b: Buffer) => Buffer.from(b.map((x) => x ^ 0x5a));
after(() => setSealer(undefined));

test("ключ нейросети и ключ сервера сканов на диске зашифрованы, в программе — открытые", async () => {
  setSealer({ seal: xor, open: xor });
  const dir = mkdtempSync(join(tmpdir(), "idk-secret-"));
  const ai = new AiStore(dir);
  const { ProviderInput } = await import("@idk/shared/ai/model");
  const p = ai.save("new", ProviderInput.parse({ kind: "openai", name: "Тест", baseUrl: "https://api.example/v1", model: "m", key: "sk-secret-123" }));
  assert.ok(!readFileSync(join(dir, "ai.json"), "utf8").includes("sk-secret-123"));
  assert.match(readFileSync(join(dir, "ai.json"), "utf8"), new RegExp(SEALED));
  assert.equal(new AiStore(dir).get(p.id).key, "sk-secret-123");

  const db = openDb(join(dir, "db.sqlite"));
  new HubClient(db, dir).setConfig("https://hub.example", "hub-key-1");
  assert.ok(!readFileSync(join(dir, "hub.json"), "utf8").includes("hub-key-1"));
  assert.equal(new HubClient(db, dir).config().hasToken, true);
  // Прежний файл с открытым ключом читается как раньше.
  writeFileSync(join(dir, "hub.json"), JSON.stringify({ url: "https://hub.example", token: "plain-key" }));
  assert.equal(new HubClient(db, dir).config().hasToken, true);
});

test("общая папка сохраняется после перезапуска; ключ, зашифрованный не здесь, — «нужно ввести заново»", () => {
  setSealer({ seal: xor, open: xor });
  const dir = mkdtempSync(join(tmpdir(), "idk-secret-"));
  const db = openDb(join(dir, "db.sqlite"));
  const share = mkdtempSync(join(tmpdir(), "idk-share-"));
  new HubClient(db, dir).setConfig(share);
  assert.equal(new HubClient(db, dir).config().kind, "folder");

  setSealer({
    seal: xor,
    open: () => {
      throw new Error("чужой ключ");
    },
  });
  assert.equal(openSecret(`${SEALED}AAAA`), "");
  // Шифрование сломано — ключ сохраняется как раньше.
  setSealer({ seal: () => Buffer.from("x"), open: () => Buffer.from("y") });
  assert.equal(sealSecret("k-1"), "k-1");
});
