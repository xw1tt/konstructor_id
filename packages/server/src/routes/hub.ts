// 0.52: «Сервер сканов». На VPS (IDK_HUB_TOKEN задан) — хранилище по отпечатку для компьютеров пользователя:
// /api/hub/ping, /api/hub/have, /api/hub/file/:sha (только с ключом). На компьютере — настройка и сверка:
// /api/hub/config, /api/hub/test, /api/hub/sync, /api/hub/status.
import { createReadStream, statSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { HttpError, Reply, type Router, type Ctx } from "../http/router.ts";
import type { Db } from "../db.ts";
import { fileBySha } from "../files/locate.ts";
import { saveFile, ALLOWED_MIME } from "../files/store.ts";
import { HubClient, HUB_LIMIT, sameToken } from "../hub/hub.ts";
import { ReportInbox, REPORT_LIMIT, TEMPLATES } from "../hub/reports.ts";
import { readRaw } from "./rkc.ts";
import { attachment } from "./print.ts";
import { FORM_LIMIT } from "./templates.ts";

export function hubRoutes(r: Router, db: Db, dataDir: string, client: HubClient, hubToken?: string, inbox = new ReportInbox(join(dataDir, "reports"))) {
  // --- сервер сканов (VPS)
  const auth = (c: Ctx) => {
    if (!hubToken) throw new HttpError(404, "Сервер сканов не включён");
    const h = String(c.req.headers.authorization ?? "");
    if (!h.startsWith("Bearer ") || !sameToken(h.slice(7), hubToken)) throw new HttpError(401, "Неверный ключ доступа");
  };
  const sha = (c: Ctx) => {
    const s = c.params.sha.toLowerCase();
    if (!/^[0-9a-f]{64}$/.test(s)) throw new HttpError(400, "Неверный отпечаток файла");
    return s;
  };
  r.get("/api/hub/ping", (c) => {
    auth(c);
    return { ok: true, files: (db.prepare("SELECT COUNT(*) AS n FROM files").get() as { n: number }).n };
  });
  r.post("/api/hub/have", async (c) => {
    auth(c);
    const { shas } = await c.body(z.object({ shas: z.array(z.string()).max(5000) }), 1024 * 1024);
    return { have: shas.filter((s) => /^[0-9a-f]{64}$/.test(s) && fileBySha(db, s)) };
  });
  r.get("/api/hub/file/:sha", (c) => {
    auth(c);
    const f = fileBySha(db, sha(c));
    if (!f) throw new HttpError(404, "Нет файла");
    const abs = join(dataDir, "files", f.path);
    statSync(abs);
    c.res.writeHead(200, { "content-type": f.mime, "content-length": f.size, "x-file-name": encodeURIComponent(f.name) });
    createReadStream(abs)
      .on("error", () => c.res.destroy())
      .pipe(c.res);
  });
  r.put("/api/hub/file/:sha", async (c) => {
    auth(c);
    const want = sha(c);
    const mime = String(c.req.headers["content-type"] ?? "").split(";")[0];
    if (!ALLOWED_MIME[mime]) throw new HttpError(415, "Поддерживаются только PDF, JPEG и PNG");
    let name = want;
    try {
      name = decodeURIComponent(String(c.req.headers["x-file-name"] ?? want));
    } catch {
      /* имя как есть */
    }
    const f = await saveFile(db, dataDir, c.req, { name, mime }, HUB_LIMIT);
    if (f.sha256 !== want) throw new HttpError(400, "Файл повреждён при передаче (отпечаток не совпал)");
    return new Reply(201, { ok: true });
  });

  // 0.52.17: отчёты «Сообщить о проблеме» и общие шаблоны — с ключом сервера сканов (своего секрета в программе нет).
  const shelf = (one: string, many: string, box: ReportInbox, limit: number, fallback: string) => {
    r.put(one, async (c) => {
      auth(c);
      let name = fallback;
      try {
        name = decodeURIComponent(String(c.req.headers["x-file-name"] ?? name));
      } catch {
        /* имя по умолчанию */
      }
      const data = await readRaw(c.req, limit);
      try {
        return new Reply(201, box.save(name, data));
      } catch (e) {
        throw new HttpError((e as { status?: number }).status ?? 400, (e as Error).message);
      }
    });
    r.get(many, (c) => {
      auth(c);
      return { items: box.list() };
    });
    r.get(`${many}/:name`, (c) => {
      auth(c);
      const p = box.path(c.params.name);
      if (!p) throw new HttpError(400, "Неверное имя файла");
      let size: number;
      try {
        size = statSync(p).size;
      } catch {
        throw new HttpError(404, "Нет такого файла");
      }
      c.res.writeHead(200, { "content-type": "application/zip", "content-length": size, "x-file-name": encodeURIComponent(c.params.name) });
      createReadStream(p)
        .on("error", () => c.res.destroy())
        .pipe(c.res);
    });
  };
  shelf("/api/hub/report", "/api/hub/reports", inbox, REPORT_LIMIT, "отчёт.zip");
  shelf(
    "/api/hub/template",
    "/api/hub/templates",
    new ReportInbox(join(dataDir, "templates-shared"), Date.now, TEMPLATES),
    FORM_LIMIT * 4,
    "шаблон.idk-template",
  );

  // --- компьютер пользователя. 0.52.14: на сервере сканов (задан ключ) этих путей нет — иначе любой из интернета
  // мог бы перенастроить сверку на свой адрес и забрать все сканы.
  if (hubToken) return;
  r.get("/api/hub/config", () => client.config());
  r.put("/api/hub/config", async (c) => {
    const q = await c.body(z.object({ url: z.string(), token: z.string().optional() }));
    try {
      client.setConfig(q.url, q.token);
    } catch (e) {
      throw new HttpError(400, (e as Error).message);
    }
    return client.config();
  });
  r.post("/api/hub/test", () => client.test());
  r.post("/api/hub/sync", async (c) => {
    const q = await c.body(z.object({ shas: z.array(z.string()).max(20000).default([]) }), 4 * 1024 * 1024);
    return client.sync(q.shas.map((s) => s.toLowerCase()));
  });
  r.get("/api/hub/status", () => client.status);
  // 0.52.17: отчёты, присланные на сервер сканов (или в общую папку), — посмотреть и скачать с этого компьютера.
  r.get("/api/hub/inbox", async () => {
    try {
      return { reports: await client.list("report") };
    } catch (e) {
      throw new HttpError(502, (e as Error).message);
    }
  });
  r.get("/api/hub/inbox/:name", async (c) => {
    let data: Buffer;
    try {
      data = await client.get("report", c.params.name);
    } catch (e) {
      throw new HttpError(404, (e as Error).message);
    }
    c.res.writeHead(200, {
      "content-type": "application/zip",
      "content-length": data.length,
      "content-disposition": attachment(c.params.name),
      "cache-control": "no-store",
    });
    c.res.end(data);
  });
}
