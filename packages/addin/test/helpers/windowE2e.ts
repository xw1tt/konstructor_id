// 0.52.15: сквозные проверки окна программы без Excel — сервер (как в установленной программе), окно в браузере и
// «панель книги» в этом же процессе: имитация Excel (fakeExcel) + ExcelPort + исполнитель вызовов по настоящему протоколу
// (/api/book/link → /api/book/result). Нужен браузер: IDK_BROWSER (Chromium или Edge); без него проверки пропускаются.
import { createServer, type Server } from "node:http";
import { existsSync, readdirSync, statSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";
import { openDb } from "@idk/server/db";
import { createApp } from "@idk/server/app";
import { installFakeExcel } from "./fakeExcel.ts";
import { ExcelPort } from "../../src/book/excelPort.ts";
import { executor } from "../../src/book/bridgeLink.ts";
import { tmpDir } from "../../../server/test/helpers/tmp.ts";

const addin = join(dirname(fileURLToPath(import.meta.url)), "..", "..");
export const browserPath = process.env.IDK_BROWSER && existsSync(process.env.IDK_BROWSER) ? process.env.IDK_BROWSER : null;

/** Собранное окно (packages/addin/dist): нет или старее исходников — собирается. */
function newest(dir: string): number {
  let t = 0;
  for (const e of readdirSync(dir, { withFileTypes: true })) {
    const p = join(dir, e.name);
    t = Math.max(t, e.isDirectory() ? newest(p) : statSync(p).mtimeMs);
  }
  return t;
}
function ensureBuilt() {
  const dist = join(addin, "dist", "window.js");
  const src = Math.max(newest(join(addin, "src")), newest(join(addin, "..", "shared", "src")));
  if (existsSync(dist) && statSync(dist).mtimeMs >= src) return;
  execFileSync(process.execPath, [join(addin, "build.mjs")], { stdio: "ignore" });
}

export interface E2e {
  url: string;
  wb: ReturnType<typeof installFakeExcel>;
  port: ExcelPort;
  close(): Promise<void>;
}

export async function startE2e(): Promise<E2e> {
  ensureBuilt();
  const dataDir = tmpDir();
  const db = openDb(join(dataDir, "db.sqlite"));
  const server: Server = createServer();
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  const a = server.address();
  const url = `http://127.0.0.1:${typeof a === "object" && a ? a.port : 0}`;
  // Окно шлёт запросы с Origin своего адреса — он разрешён, как https://localhost:3443 в установленной программе.
  server.on("request", createApp({ db, dataDir, addinDir: join(addin, "dist"), openWindow: null, allowedOrigins: [url] }));

  const wb = installFakeExcel();
  wb.addSheet("Лист1");
  const port = new ExcelPort();
  const exec = executor(port) as Record<string, (...x: unknown[]) => Promise<unknown>>;
  exec.getSelection = async () => ({ sheet: "Лист1", table: null, row: null, rows: [], column: null, sheetRow: 0, sheetCol: 0, sheetRows: [0] });
  exec.activeCell = async () => null;
  const ac = new AbortController();
  const post = (p: string, b: unknown) => fetch(url + p, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(b) });
  const res = await fetch(`${url}/api/book/link?panel=e2e&book=${encodeURIComponent("Объект.xlsx")}`, { signal: ac.signal });
  void (async () => {
    const dec = new TextDecoder();
    let buf = "";
    try {
      for await (const chunk of res.body as unknown as AsyncIterable<Uint8Array>) {
        buf += dec.decode(chunk, { stream: true });
        let i;
        while ((i = buf.indexOf("\n\n")) >= 0) {
          const line = buf
            .slice(0, i)
            .split("\n")
            .find((l) => l.startsWith("data: "));
          buf = buf.slice(i + 2);
          if (!line) continue;
          const m = JSON.parse(line.slice(6));
          if (m.type !== "call") continue;
          try {
            const v = await exec[m.method]!(...m.args);
            await post("/api/book/result", { id: m.id, ok: true, value: v === undefined ? null : v });
          } catch (e) {
            await post("/api/book/result", { id: m.id, ok: false, error: String((e as Error)?.message ?? e) });
          }
        }
      }
    } catch {
      /* поток закрыт */
    }
  })();
  return {
    url,
    wb,
    port,
    async close() {
      ac.abort();
      server.closeAllConnections();
      server.close();
      db.close();
    },
  };
}
