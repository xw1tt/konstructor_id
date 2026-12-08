// 0.52.14: устаревшие задания печати и комплекты (готовые PDF до сотни мегабайт) убираются из памяти по таймеру,
// а не только при следующем запросе: сервер работает неделями, и последний собранный комплект держал память до перезапуска.

export const SWEEP_EVERY_MS = 60_000;

/** Раз в минуту удаляет записи старше ttl. Таймер не держит процесс. */
export function sweepEvery<T extends { at: number }>(m: Map<string, T>, ttl: number, now: () => number = Date.now): void {
  const t = setInterval(() => sweepOnce(m, ttl, now), SWEEP_EVERY_MS);
  t.unref();
}

export function sweepOnce<T extends { at: number }>(m: Map<string, T>, ttl: number, now: () => number = Date.now): void {
  for (const [k, j] of m) if (now() - j.at > ttl) m.delete(k);
}
