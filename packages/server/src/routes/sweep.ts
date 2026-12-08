// 0.52.14: устаревшие задания печати и комплекты (готовые PDF до сотни мегабайт) убираются из памяти по таймеру,
// а не только при следующем запросе: сервер работает неделями, и последний собранный комплект держал память до перезапуска.

import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";

export const SWEEP_EVERY_MS = 60_000;

/** Раз в минуту удаляет записи старше ttl. Таймер не держит процесс. */
export function sweepEvery<T extends { at: number }>(m: Map<string, T>, ttl: number, now: () => number = Date.now): void {
  const t = setInterval(() => sweepOnce(m, ttl, now), SWEEP_EVERY_MS);
  t.unref();
}

export function sweepOnce<T extends { at: number }>(m: Map<string, T>, ttl: number, now: () => number = Date.now): void {
  for (const [k, j] of m) if (now() - j.at > ttl) m.delete(k);
}

/**
 * 0.52.15: готовые файлы (комплекты, архивы) — на диске во временной папке, а не в памяти: комплект со сканами
 * весит сотни мегабайт. Запись удаляется из списка — файл тоже. Папка очищается при запуске сервера.
 */
export class DiskJobs<M extends object> {
  private readonly m = new Map<string, M & { at: number; path: string; size: number }>();
  constructor(
    private readonly dir: string,
    private readonly ttl: number,
    private readonly max: number,
    private readonly now: () => number = Date.now,
  ) {
    rmSync(dir, { recursive: true, force: true });
    const t = setInterval(() => this.sweep(), SWEEP_EVERY_MS);
    t.unref();
  }
  put(id: string, data: Buffer, meta: M): void {
    mkdirSync(this.dir, { recursive: true });
    const path = join(this.dir, id);
    writeFileSync(path, data);
    this.m.set(id, { ...meta, at: this.now(), path, size: data.length });
    while (this.m.size > this.max) this.drop(this.m.keys().next().value!);
  }
  get(id: string): (M & { at: number; path: string; size: number }) | null {
    const j = this.m.get(id);
    if (!j || this.now() - j.at > this.ttl || !existsSync(j.path)) {
      this.drop(id);
      return null;
    }
    return j;
  }
  read(id: string): Buffer | null {
    const j = this.get(id);
    return j ? readFileSync(j.path) : null;
  }
  sweep(): void {
    for (const [k, j] of this.m) if (this.now() - j.at > this.ttl) this.drop(k);
  }
  private drop(id: string) {
    const j = this.m.get(id);
    this.m.delete(id);
    if (j) rmSync(j.path, { force: true });
  }
}
