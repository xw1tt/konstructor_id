import { cpSync, existsSync, linkSync, mkdirSync, readdirSync, renameSync, rmSync, statSync } from "node:fs";
import { join } from "node:path";
import { openDb } from "./db.ts";

const KEEP = 30;

/** 0.52.14: дата по местному времени (раньше — по UTC, и копия «за сегодня» до 3 часов ночи по Москве шла вчерашним днём). */
const dayOf = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;

/** 0.52.14: кроме базы и сканов — настройки, шаблоны, справочник, библиотека (то, что пользователь настраивал руками). */
const EXTRA_FILES = ["catalog.json", "settings.json", "ai.json", "hub.json"];
const EXTRA_DIRS = ["templates", "library"];

/** Копирует дерево жёсткими ссылками (мгновенно, без лишнего места); при ошибке — обычным копированием. */
function linkTree(src: string, dst: string) {
  for (const name of readdirSync(src)) {
    if (name === "tmp") continue;
    const s = join(src, name);
    const d = join(dst, name);
    if (statSync(s).isDirectory()) {
      mkdirSync(d, { recursive: true });
      linkTree(s, d);
    } else {
      try {
        linkSync(s, d);
      } catch {
        cpSync(s, d);
      }
    }
  }
}

/**
 * Ежедневная копия базы, сканов, настроек и шаблонов в backups/ГГГГ-ММ-ДД; хранит 30 последних. null — копия за сегодня
 * уже есть. 0.52.14: копия собирается во временной папке и переименовывается в конце — оборванная копия не считается сделанной.
 */
export function runDailyBackup(dataDir: string, now = new Date()): string | null {
  const root = join(dataDir, "backups");
  const target = join(root, dayOf(now));
  if (existsSync(target)) return null;
  const work = join(root, `.tmp-${dayOf(now)}`);
  rmSync(work, { recursive: true, force: true });
  mkdirSync(work, { recursive: true });
  try {
    const dbPath = join(dataDir, "db.sqlite");
    if (existsSync(dbPath)) {
      const db = openDb(dbPath);
      try {
        db.prepare("VACUUM INTO ?").run(join(work, "db.sqlite"));
      } finally {
        db.close();
      }
    }
    for (const dir of ["files", ...EXTRA_DIRS]) {
      const src = join(dataDir, dir);
      if (!existsSync(src) || !statSync(src).isDirectory()) continue;
      mkdirSync(join(work, dir), { recursive: true });
      linkTree(src, join(work, dir));
    }
    for (const f of EXTRA_FILES) if (existsSync(join(dataDir, f))) cpSync(join(dataDir, f), join(work, f));
    renameSync(work, target);
  } catch (e) {
    rmSync(work, { recursive: true, force: true });
    throw e;
  }
  const all = readdirSync(root)
    .filter((n) => /^\d{4}-\d{2}-\d{2}$/.test(n))
    .sort();
  for (const old of all.slice(0, Math.max(0, all.length - KEEP))) rmSync(join(root, old), { recursive: true, force: true });
  return target;
}

/** 0.52.14: сервер работает неделями — копия раз в день по таймеру, а не только при запуске. */
export function scheduleDailyBackup(dataDir: string, log: (msg: string) => void = console.log): () => void {
  const tick = () => {
    try {
      const b = runDailyBackup(dataDir);
      if (b) log(`Резервная копия: ${b}`);
    } catch (e) {
      console.error("Не удалось сделать резервную копию:", (e as Error).message);
    }
  };
  tick();
  const t = setInterval(tick, 60 * 60 * 1000);
  t.unref();
  return () => clearInterval(t);
}
