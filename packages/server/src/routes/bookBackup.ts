// 0.52.16: резервные копии книги объекта (.xlsx). Панель Excel присылает файл книги целиком (Office.js getFileAsync):
// по кнопке и сама раз в день. Копии — в папке данных: book-backups/<имя книги>/ГГГГ-ММ-ДД ЧЧ-ММ.xlsx, 30 последних.
import { existsSync, mkdirSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { HttpError, Reply, type Router } from "../http/router.ts";
import { readRaw } from "./rkc.ts";

export const BOOK_BACKUP_LIMIT = 300 * 1024 * 1024;
export const BOOK_BACKUP_KEEP = 30;

const safe = (name: string) =>
  (name || "Книга")
    .replace(/\.xls[xm]?$/i, "")
    // eslint-disable-next-line no-control-regex
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_")
    .trim()
    .slice(0, 120) || "Книга";
const pad = (n: number) => String(n).padStart(2, "0");
const stamp = (d: Date) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}-${pad(d.getMinutes())}`;
const day = (d: Date) => stamp(d).slice(0, 10);

export function bookBackupRoutes(r: Router, dataDir: string, now: () => Date = () => new Date()) {
  const root = join(dataDir, "book-backups");
  const dirOf = (name: string) => join(root, safe(name));
  const list = (name: string) => {
    const dir = dirOf(name);
    if (!existsSync(dir)) return [];
    return readdirSync(dir)
      .filter((f) => /^\d{4}-\d{2}-\d{2} \d{2}-\d{2}( \d+)?\.xls[xm]$/.test(f))
      .sort()
      .reverse()
      .map((f) => ({ file: f, size: statSync(join(dir, f)).size }));
  };

  r.get("/api/book-backup", (c) => {
    const name = c.query.get("name") ?? "";
    const items = list(name);
    return { folder: dirOf(name), items, today: items.some((i) => i.file.startsWith(day(now()))) };
  });
  r.post("/api/book-backup", async (c) => {
    const name = c.query.get("name") ?? "";
    const ext = c.query.get("ext") === "xlsm" ? "xlsm" : "xlsx";
    const buf = await readRaw(c.req, BOOK_BACKUP_LIMIT);
    // Файл книги Excel — zip: начинается с «PK».
    if (buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) throw new HttpError(400, "Это не файл книги Excel");
    const dir = dirOf(name);
    mkdirSync(dir, { recursive: true });
    const base = stamp(now());
    let file = `${base}.${ext}`;
    for (let i = 2; existsSync(join(dir, file)); i++) file = `${base} ${i}.${ext}`;
    writeFileSync(join(dir, file), buf);
    for (const old of list(name).slice(BOOK_BACKUP_KEEP)) rmSync(join(dir, old.file), { force: true });
    return new Reply(201, { folder: dir, file, path: join(dir, file), size: buf.length });
  });
}
