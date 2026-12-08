// 0.52.17: «Отменить» в окне программы. Обёртка над BookPort запоминает, что было в книге до записи, вставки
// и удаления строк, и умеет вернуть это обратно. Действия, сделанные подряд (меньше чем за UNDO_GAP_MS друг
// от друга — например, добавление документа качества пишет в несколько строк), отменяются вместе.
// Перед отменой программа проверяет, что строки в книге — те самые, что записала она: если книгу успели
// поправить в Excel или строки сдвинулись, отмена отказывается и ничего не трогает.
import { cellText, type CellValue } from "@idk/shared/workbook/values";
import { columnByHeader, type TableName } from "@idk/shared/workbook/schema";
import type { TableData } from "@idk/shared/workbook/store";
import type { BookPort } from "./bookPort.ts";

export const UNDO_GAP_MS = 700;
export const UNDO_DEPTH = 30;

type Values = Record<string, CellValue>;
type Links = Record<string, string | null>;
type Op =
  | { kind: "write"; table: TableName; row: number; before: Values; beforeLinks: Links; after: Values }
  | { kind: "insert"; table: TableName; first: number; rows: Values[] }
  | { kind: "remove"; table: TableName; rows: { at: number; values: Values; links: Links }[] };
interface Step {
  ops: Op[];
  at: number;
}

export interface UndoApi {
  /** Что отменится (для подписи кнопки); null — нечего. */
  label(): string | null;
  /** Отменяет последнее действие; возвращает, что отменено. Ошибка — если книга изменилась. */
  undo(): Promise<string>;
  subscribe(cb: () => void): () => void;
}

const same = (a: CellValue | undefined, b: CellValue | undefined) => cellText(a ?? null).trim() === cellText(b ?? null).trim();
/** Формульные столбцы не пишутся (порт их пропускает) — и не сравниваются. */
const plain = (table: TableName, header: string) => columnByHeader(table, header)?.type !== "formula";

export function opLabel(op: Op): string {
  if (op.kind === "write") return `правка «${op.table}», строка ${op.row + 1}`;
  if (op.kind === "insert") return op.rows.length === 1 ? `новая строка в «${op.table}»` : `новые строки в «${op.table}» (${op.rows.length})`;
  return op.rows.length === 1 ? `удаление строки из «${op.table}»` : `удаление строк из «${op.table}» (${op.rows.length})`;
}

const UNDO = Symbol("undo");
export const undoOf = (port: BookPort): UndoApi | null => (port as unknown as { [UNDO]?: UndoApi })[UNDO] ?? null;

export function withUndo(inner: BookPort, now: () => number = Date.now): BookPort {
  const steps: Step[] = [];
  const subs = new Set<() => void>();
  const changed = () => subs.forEach((cb) => cb());
  // Последнее прочитанное — чтобы не читать таблицу заново перед каждой правкой (кабельный журнал большой).
  // Прочитанное не меняется на месте (его держат экраны): записанное после чтения лежит отдельно, по строкам.
  const cache = new Map<TableName, TableData>();
  const written = new Map<TableName, Map<number, { values: Values; links: Links }>>();
  const remember = (t: TableName, d: TableData | null) => {
    written.delete(t);
    if (d) cache.set(t, d);
    else cache.delete(t);
  };
  const forget = (t: TableName) => {
    cache.delete(t);
    written.delete(t);
  };
  let busy = false;
  const fresh = async (t: TableName) => cache.get(t) ?? (await inner.read(t));
  const record = (op: Op) => {
    const last = steps.at(-1);
    const t = now();
    if (last && t - last.at < UNDO_GAP_MS) {
      last.ops.push(op);
      last.at = t;
    } else steps.push({ ops: [op], at: t });
    if (steps.length > UNDO_DEPTH) steps.shift();
    changed();
  };
  const rowValues = (t: TableName, d: TableData, i: number): Values => ({
    ...Object.fromEntries(d.headers.map((h, k) => [h, d.rows[i]?.[k] ?? null])),
    ...written.get(t)?.get(i)?.values,
  });
  const rowLinks = (t: TableName, d: TableData, i: number): Links =>
    Object.fromEntries(
      Object.entries({ ...Object.fromEntries(d.headers.map((h, k) => [h, d.links[i]?.[k] ?? null])), ...written.get(t)?.get(i)?.links }).filter(([, v]) => v),
    );

  const api: UndoApi = {
    label() {
      const s = steps.at(-1);
      if (!s) return null;
      const first = opLabel(s.ops[0]!);
      return s.ops.length > 1 ? `${first} и ещё ${s.ops.length - 1}` : first;
    },
    subscribe(cb) {
      subs.add(cb);
      return () => subs.delete(cb);
    },
    async undo() {
      const s = steps.at(-1);
      if (!s) throw new Error("Отменять нечего");
      if (busy) throw new Error("Подождите — предыдущая отмена ещё идёт");
      busy = true;
      try {
        const label = api.label()!;
        const ops = [...s.ops].reverse();
        // Сначала проверка всех строк, потом запись: отмена не должна остановиться на полпути из-за чужой правки.
        // Проверка идёт по копии таблицы, на которой отмена «проигрывается» шаг за шагом.
        const sim = new Map<TableName, { headers: string[]; rows: CellValue[][] }>();
        for (const op of ops)
          if (!sim.has(op.table)) {
            const d = await inner.read(op.table);
            if (!d) throw new Error(`Таблица «${op.table}» не найдена — отменить нельзя`);
            sim.set(op.table, { headers: d.headers, rows: [...d.rows] });
          }
        for (const op of ops) {
          const d = sim.get(op.table)!;
          const col = (h: string) => d.headers.indexOf(h);
          const fits = (row: CellValue[] | undefined, v: Values) =>
            !!row && Object.entries(v).every(([h, x]) => col(h) < 0 || !plain(op.table, h) || same(row[col(h)], x));
          const asRow = (v: Values) => d.headers.map((h) => v[h] ?? null);
          if (op.kind === "write") {
            if (!fits(d.rows[op.row], op.after))
              throw new Error(`Строку ${op.row + 1} в «${op.table}» уже изменили после этого — отменить нельзя. Поправьте её вручную.`);
            const r = [...d.rows[op.row]!];
            for (const [h, v] of Object.entries(op.before)) if (col(h) >= 0) r[col(h)] = v;
            d.rows[op.row] = r;
          } else if (op.kind === "insert") {
            if (!op.rows.every((v, i) => fits(d.rows[op.first + i], v)))
              throw new Error(`Добавленные строки в «${op.table}» уже изменили или сдвинули — отменить нельзя. Удалите их вручную.`);
            d.rows.splice(op.first, op.rows.length);
          } else for (const r of [...op.rows].sort((a, b) => a.at - b.at)) d.rows.splice(r.at, 0, asRow(r.values));
        }
        for (const op of ops) {
          if (op.kind === "write") {
            const values = Object.fromEntries(Object.entries(op.before).filter(([h]) => plain(op.table, h)));
            await inner.write(op.table, op.row, values, op.beforeLinks);
          } else if (op.kind === "insert") {
            await inner.remove(
              op.table,
              op.rows.map((_, i) => op.first + i),
            );
          } else {
            // Возвращаем строки на свои места по возрастанию номера — так номера остальных совпадут с прежними.
            for (const r of [...op.rows].sort((a, b) => a.at - b.at)) {
              const values = Object.fromEntries(Object.entries(r.values).filter(([h]) => plain(op.table, h)));
              const at = await inner.insert(op.table, r.at, [values]);
              if (Object.keys(r.links).length) await inner.write(op.table, at, {}, r.links);
            }
          }
          forget(op.table);
        }
        steps.pop();
        changed();
        return label;
      } finally {
        busy = false;
      }
    },
  };

  const wrap: Partial<BookPort> = {
    async read(t) {
      const d = await inner.read(t);
      remember(t, d);
      return d;
    },
    async readMany(names) {
      const m = await inner.readMany(names);
      for (const [t, d] of m) remember(t, d);
      return m;
    },
    async write(t, row, values, links = {}) {
      const d = await fresh(t).catch(() => null);
      const col = (h: string) => d?.headers.indexOf(h) ?? -1;
      const w = written.get(t)?.get(row);
      const before: Values = {};
      for (const h of Object.keys(values)) before[h] = w && h in w.values ? w.values[h]! : col(h) >= 0 ? (d!.rows[row]?.[col(h)] ?? null) : null;
      const beforeLinks: Links = {};
      for (const h of Object.keys(links)) beforeLinks[h] = w && h in w.links ? w.links[h]! : col(h) >= 0 ? (d!.links[row]?.[col(h)] ?? null) : null;
      await inner.write(t, row, values, links);
      if (!d || row >= d.rows.length) return forget(t);
      // Следующая правка той же строки до нового чтения запомнит уже записанное значение.
      const rows = written.get(t) ?? new Map();
      written.set(t, rows);
      const prev = rows.get(row) ?? { values: {}, links: {} };
      rows.set(row, { values: { ...prev.values, ...values }, links: { ...prev.links, ...links } });
      record({ kind: "write", table: t, row, before, beforeLinks, after: values });
    },
    async insert(t, at, rows) {
      const first = await inner.insert(t, at, rows);
      forget(t);
      record({ kind: "insert", table: t, first, rows });
      return first;
    },
    async remove(t, rows) {
      const d = await fresh(t).catch(() => null);
      const saved = d ? rows.filter((i) => i < d.rows.length).map((i) => ({ at: i, values: rowValues(t, d, i), links: rowLinks(t, d, i) })) : null;
      await inner.remove(t, rows);
      forget(t);
      if (saved) record({ kind: "remove", table: t, rows: saved });
    },
  };

  return new Proxy(inner, {
    get(target, key, recv) {
      if (key === UNDO) return api;
      if (typeof key === "string" && key in wrap) return wrap[key as keyof BookPort];
      const v = Reflect.get(target, key, recv);
      return typeof v === "function" ? v.bind(target) : v;
    },
  });
}
