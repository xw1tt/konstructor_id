// 0.52.15: обновление из окна программы. Проверка последнего опубликованного релиза на GitHub (черновики не видны),
// скачивание установщика во временную папку и запуск мастера установки — без Телеграма.
import { createWriteStream, existsSync, mkdirSync, rmSync, statSync } from "node:fs";
import { spawn } from "node:child_process";
import { join } from "node:path";
import { Readable } from "node:stream";
import { pipeline } from "node:stream/promises";
import { HttpError, type Router } from "../http/router.ts";
import { appVersion } from "./report.ts";

export const RELEASES_API = "https://api.github.com/repos/xw1tt/konstructor_id/releases/latest";
/** Скачивать можно только установщики этого репозитория. */
const ASSET_PREFIX = "https://github.com/xw1tt/konstructor_id/releases/download/";
const MAX_SIZE = 200 * 1024 * 1024;

export interface UpdateInfo {
  current: string;
  latest: string | null;
  newer: boolean;
  notes: string;
  asset: { name: string; url: string; size: number } | null;
  page: string;
}

/** «0.52.14» > «0.52.9»: по числам; не версия (разработка) — всегда старее. */
export function compareVersions(a: string, b: string): number {
  const p = (v: string) => (/^\d+(\.\d+)*$/.test(v) ? v.split(".").map(Number) : null);
  const x = p(a),
    y = p(b);
  if (!x || !y) return x ? 1 : y ? -1 : 0;
  for (let i = 0; i < Math.max(x.length, y.length); i++) {
    const d = (x[i] ?? 0) - (y[i] ?? 0);
    if (d) return Math.sign(d);
  }
  return 0;
}

export interface UpdateDeps {
  fetchImpl?: typeof fetch;
  current?: () => string;
  /** Запуск скачанного установщика (по умолчанию — на Windows отдельным процессом). */
  launch?: (exe: string) => Promise<void>;
  platform?: string;
}

export async function checkUpdate(deps: UpdateDeps = {}): Promise<UpdateInfo> {
  const f = deps.fetchImpl ?? fetch;
  const current = (deps.current ?? appVersion)();
  let res: Response;
  try {
    res = await f(RELEASES_API, { headers: { accept: "application/vnd.github+json", "user-agent": "konstruktor-id" }, signal: AbortSignal.timeout(15_000) });
  } catch (e) {
    throw new HttpError(502, `Нет связи с GitHub (${(e as Error).message}) — возможно, он недоступен в сети компании`);
  }
  if (res.status === 404) return { current, latest: null, newer: false, notes: "", asset: null, page: "" };
  if (!res.ok) throw new HttpError(502, `GitHub ответил: ${res.status}`);
  const r = (await res.json()) as {
    tag_name?: string;
    body?: string;
    html_url?: string;
    assets?: { name: string; browser_download_url: string; size: number }[];
  };
  const latest = String(r.tag_name ?? "").replace(/^v/, "");
  const a = (r.assets ?? []).find((x) => /^KonstruktorID-Setup-.*\.exe$/.test(x.name) && x.browser_download_url.startsWith(ASSET_PREFIX));
  return {
    current,
    latest: latest || null,
    newer: !!latest && compareVersions(latest, current) > 0,
    notes: String(r.body ?? "").slice(0, 20_000),
    asset: a ? { name: a.name, url: a.browser_download_url, size: a.size } : null,
    page: String(r.html_url ?? ""),
  };
}

const defaultLaunch = (exe: string) =>
  new Promise<void>((resolve, reject) => {
    const child = spawn(exe, [], { detached: true, stdio: "ignore", windowsHide: false });
    child.once("error", (e) => reject(new Error(`Не удалось запустить установщик: ${e.message}`)));
    child.once("spawn", () => {
      child.unref();
      resolve();
    });
  });

export function updateRoutes(r: Router, dataDir: string, deps: UpdateDeps = {}) {
  let busy = false;
  r.get("/api/update/check", () => checkUpdate(deps));
  r.post("/api/update/install", async () => {
    if ((deps.platform ?? process.platform) !== "win32") throw new HttpError(400, "Установка обновления — только на Windows");
    if (busy) throw new HttpError(409, "Обновление уже скачивается");
    busy = true;
    try {
      const info = await checkUpdate(deps);
      if (!info.newer || !info.asset) throw new HttpError(409, info.latest ? `Установлена последняя версия (${info.current})` : "Опубликованных версий нет");
      if (info.asset.size > MAX_SIZE) throw new HttpError(502, "Файл установщика слишком большой — скачайте его со страницы релиза");
      const dir = join(dataDir, "tmp", "update");
      rmSync(dir, { recursive: true, force: true });
      mkdirSync(dir, { recursive: true });
      const exe = join(dir, info.asset.name.replace(/[\\/:*?"<>|]/g, "_"));
      const f = deps.fetchImpl ?? fetch;
      let res: Response;
      try {
        res = await f(info.asset.url, { headers: { "user-agent": "konstruktor-id" }, signal: AbortSignal.timeout(10 * 60_000) });
      } catch (e) {
        throw new HttpError(502, `Не удалось скачать установщик: ${(e as Error).message}`);
      }
      if (!res.ok || !res.body) throw new HttpError(502, `Не удалось скачать установщик: GitHub ответил ${res.status}`);
      await pipeline(Readable.fromWeb(res.body as import("node:stream/web").ReadableStream), createWriteStream(exe));
      if (!existsSync(exe) || statSync(exe).size !== info.asset.size) throw new HttpError(502, "Установщик скачан не полностью — повторите");
      await (deps.launch ?? defaultLaunch)(exe);
      return { ok: true, version: info.latest, file: exe };
    } finally {
      busy = false;
    }
  });
}
