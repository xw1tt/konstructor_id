// 0.52.17: приём отчётов «Сообщить о проблеме» на сервере сканов. В программе нет своего секрета: отчёт уходит
// с ключом сервера сканов, который пользователь сам вписал в «Настройках». На сервере — папка reports с ограничением
// частоты (не больше REPORTS_PER_HOUR в час) и числа хранимых отчётов (старые удаляются).
import { mkdirSync, readdirSync, statSync, writeFileSync, rmSync, renameSync } from "node:fs";
import { join, basename } from "node:path";

export const REPORT_LIMIT = 20 * 1024 * 1024;
export const REPORTS_PER_HOUR = 20;
export const REPORTS_KEEP = 300;

export interface ReportInfo {
  name: string;
  size: number;
  at: string;
}

/** Имя файла полки: только с нужным расширением и без путей. */
export const shelfName = (raw: string, ext = ".zip") => {
  const n = basename(raw.replace(/\\/g, "/"))
    // eslint-disable-next-line no-control-regex
    .replace(/[<>:"|?*\u0000-\u001f]/g, "_")
    .trim()
    .slice(0, 150);
  return n.toLowerCase().endsWith(ext) && n.length > ext.length ? n : null;
};
export const reportName = (raw: string) => shelfName(raw, ".zip");

export interface ShelfOptions {
  ext: string;
  perHour: number;
  keep: number;
  /** Одноимённый файл заменяется (шаблоны: «эталон» один), иначе сохраняется рядом с номером (отчёты). */
  replace: boolean;
  what: string;
}
export const REPORTS: ShelfOptions = { ext: ".zip", perHour: REPORTS_PER_HOUR, keep: REPORTS_KEEP, replace: false, what: "Отчёт — архив .zip" };
/** 0.52.17: шаблоны (.idk-template) на сервере сканов — один «эталонный» набор форм для всех инженеров. */
export const TEMPLATES: ShelfOptions = { ext: ".idk-template", perHour: 60, keep: 200, replace: true, what: "Шаблон — файл .idk-template" };

export class ReportInbox {
  private times: number[] = [];
  constructor(
    private dir: string,
    private now: () => number = Date.now,
    private o: ShelfOptions = REPORTS,
  ) {}

  list(): ReportInfo[] {
    try {
      return readdirSync(this.dir)
        .filter((f) => !!shelfName(f, this.o.ext))
        .map((name) => {
          const s = statSync(join(this.dir, name));
          return { name, size: s.size, at: s.mtime.toISOString() };
        })
        .sort((a, b) => b.at.localeCompare(a.at));
    } catch {
      return [];
    }
  }

  path(name: string): string | null {
    const n = shelfName(name, this.o.ext);
    return n && n === name ? join(this.dir, n) : null;
  }

  /** Сохраняет отчёт; ошибка — текстом для ответа. */
  save(name: string, data: Buffer): ReportInfo {
    const t = this.now();
    this.times = this.times.filter((x) => t - x < 3600_000);
    if (this.times.length >= this.o.perHour) throw Object.assign(new Error("Слишком много файлов за час — попробуйте позже"), { status: 429 });
    const n = shelfName(name, this.o.ext);
    if (!n) throw Object.assign(new Error(this.o.what), { status: 400 });
    if (data.length < 4 || data[0] !== 0x50 || data[1] !== 0x4b) throw Object.assign(new Error(this.o.what), { status: 400 });
    mkdirSync(this.dir, { recursive: true });
    // Одинаковые имена с разных компьютеров не затирают друг друга.
    let file = n,
      i = 1;
    const taken = new Set(readdirSync(this.dir));
    const stem = n.slice(0, n.length - this.o.ext.length);
    while (!this.o.replace && taken.has(file)) file = `${stem} (${++i})${this.o.ext}`;
    const tmp = join(this.dir, `.${file}.tmp`);
    writeFileSync(tmp, data);
    renameSync(tmp, join(this.dir, file));
    this.times.push(t);
    for (const old of this.list().slice(this.o.keep)) rmSync(join(this.dir, old.name), { force: true });
    return { name: file, size: data.length, at: new Date(t).toISOString() };
  }
}
