// Кабельный журнал и протокол изоляции: строки документов из данных кабелей акта.
import type { Organization, Representative } from "../schemas.ts";
import { activeRepresentatives } from "../rules.ts";
import { formatNumber } from "./format.ts";
import type { CableRow, MarkMeasure } from "../workbook/cableTypes.ts";
import { markKey } from "../workbook/cables.ts";

export type JournalLine =
  { kind: "group"; title: string } | { kind: "cable"; row: CableRow } | { kind: "total"; label: "ИТОГО" | "Всего"; mark: string; length: string; pipe?: true };

/** Строк данных (кабели, группы, итоги) на одном листе журнала — как в образце СБД. */
export const JOURNAL_LINES_PER_SHEET = 30;

function totals(items: { mark: string; length: number | null }[], pipe: boolean): JournalLine[] {
  const sums = new Map<string, { mark: string; sum: number }>();
  for (const it of items) {
    if (!it.mark.trim()) continue;
    const k = markKey(it.mark);
    const s = sums.get(k) ?? { mark: it.mark, sum: 0 };
    s.sum += it.length ?? 0;
    sums.set(k, s);
  }
  const out: JournalLine[] = [...sums.values()].map((s) => ({
    kind: "total",
    label: "ИТОГО",
    mark: s.mark,
    length: formatNumber(s.sum),
    ...(pipe ? { pipe: true as const } : {}),
  }));
  if (sums.size > 1) {
    const all = [...sums.values()].reduce((a, s) => a + s.sum, 0);
    out.push({ kind: "total", label: "Всего", mark: "", length: formatNumber(all), ...(pipe ? { pipe: true as const } : {}) });
  }
  return out;
}

/** Кабели с заголовками групп, затем итоги по маркам кабеля и (если есть) по трубам. */
export function journalLines(rows: CableRow[]): JournalLine[] {
  const out: JournalLine[] = [];
  let group = "";
  for (const row of rows) {
    const g = row.group.trim();
    if (g && g !== group) out.push({ kind: "group", title: g });
    if (g) group = g;
    out.push({ kind: "cable", row });
  }
  out.push(
    ...totals(
      rows.map((r) => ({ mark: r.cableMark, length: r.cableLength })),
      false,
    ),
  );
  out.push(
    ...totals(
      rows.map((r) => ({ mark: r.pipeMark, length: r.pipeLength })),
      true,
    ),
  );
  return out;
}

/** Раскладка строк по листам; пустой журнал — один пустой лист. */
export function journalSheets(lines: JournalLine[]): JournalLine[][] {
  const sheets: JournalLine[][] = [];
  for (let i = 0; i < lines.length; i += JOURNAL_LINES_PER_SHEET) sheets.push(lines.slice(i, i + JOURNAL_LINES_PER_SHEET));
  return sheets.length ? sheets : [[]];
}

/** Подписи в штампе: выполнившие работы (последний по «Порядку» — первым, как в образце), затем технадзор застройщика. */
export function journalSigners(reps: Representative[], orgs: Organization[], date: string): { position: string; name: string; org: string }[] {
  const org = (id: number) => orgs.find((o) => o.id === id)?.shortName ?? "";
  const list = [...activeRepresentatives(reps, "performer", date).reverse(), ...activeRepresentatives(reps, "developer_control", date)];
  return list.slice(0, 5).map((r) => ({ position: r.position, name: r.fullName, org: org(r.orgId) }));
}

/** «ММ.ГГ» для даты журнала в штампе. */
export function monthYear(iso: string | null): string {
  if (!iso) return "";
  const [y, m] = iso.split("-");
  return `${m}.${y.slice(2)}`;
}

export interface ProtocolRow {
  n: number;
  line: string;
  mark: string;
  voltage: string;
  allowed: string;
  values: string[];
}

/** Строки протокола: каждая линия журнала со значениями своей марки; пустые значения — «—». */
export function protocolRows(rows: CableRow[], marks: MarkMeasure[]): ProtocolRow[] {
  const byMark = new Map(marks.map((m) => [markKey(m.mark), m]));
  // Марки с «В протокол» — «нет» (кабельные сборки) не измеряются: их линий в протоколе нет, номера — подряд.
  return rows
    .filter((r) => byMark.get(markKey(r.cableMark))?.inProtocol !== false)
    .map((r, i) => {
      const m = byMark.get(markKey(r.cableMark));
      const purpose = m?.purpose.trim() ?? "";
      return {
        n: i + 1,
        line: purpose ? `${r.designation}; ${purpose}` : r.designation,
        mark: r.cableMark,
        voltage: formatNumber(m?.voltage ?? null),
        allowed: formatNumber(m?.allowed ?? null),
        values: (m?.values ?? Array(10).fill("")).map((v) => v.trim() || "—"),
      };
    });
}

// ---------- План 14: кабельный журнал набора «ТИ» ----------

export type TiJournalLine =
  | { kind: "group"; title: string }
  | {
      kind: "cable";
      designation: string;
      from: string;
      to: string;
      mark: string;
      project: string;
      fact: string;
      tray: string;
      smooth: string;
      corrugated: string;
    };

export interface TiJournal {
  lines: TiJournalLine[];
  /** «Итого всего» по способам прокладки. */
  total: { tray: string; smooth: string; corrugated: string };
  /** 0.52.4: «Итого всего» с кф запаса (кабели с «Кф запаса в расчёте» — «нет» — без запаса). */
  totalReserve: { tray: string; smooth: string; corrugated: string };
  /**
   * «в т.ч. <марка>»: длина по проекту («-», если не задана ни у одного кабеля), фактическая и фактическая с запасом
   * (0.52.4: кабели марки без запаса в расчёте — как есть); reserveLabel — «с учетом кф запаса N%» в наименовании.
   */
  byMark: { mark: string; project: string; fact: string; factReserve: string; reserveLabel: boolean }[];
  /** «с учетом кф запаса N%»: факт и способы × (1 + N/100), вверх до целого. */
  reserve: { pct: string; fact: string; tray: string; smooth: string; corrugated: string };
}

const sum = (xs: (number | null)[]) => xs.reduce<number>((a, x) => a + (x ?? 0), 0);
const round3 = (x: number) => Math.round(x * 1000) / 1000;

/** Фактическая длина кабеля: сумма заполненных способов прокладки; ни одного — «Кабель: длина». */
export const factLength = (r: CableRow): number | null =>
  [r.tray, r.smoothPipe, r.corrugatedPipe].some((x) => x !== null) ? round3(sum([r.tray, r.smoothPipe, r.corrugatedPipe])) : r.cableLength;

/** Число с заданным числом знаков после запятой (как разрядность в Excel: по правилам округления, нули дописываются). */
export function fixedNumber(x: number, decimals: number): string {
  const k = 10 ** decimals;
  const v = (Math.sign(x) * Math.round(Math.abs(x) * k + 1e-9)) / k;
  return v.toFixed(decimals).replace(".", ",");
}

/** Кф запаса применяется к длине кабеля (по умолчанию — да). */
const reserveCalc = (r: CableRow) => r.reserveCalc !== false;

/**
 * decimals — знаков после запятой в итогах и строках «в т.ч.» (строки кабелей — как в книге); null — как посчитано
 * (до 3 знаков), длина с запасом — вверх до целого. С decimals длина с запасом — вверх до этого знака.
 * 0.52.4: длины кабелей с «Кф запаса в расчёте» — «нет» в длины с запасом входят как есть.
 */
export function tiJournal(rows: CableRow[], reservePct: number, decimals: number | null = null): TiJournal {
  const lines: TiJournalLine[] = [];
  let group = "";
  for (const r of rows) {
    const g = r.group.trim();
    if (g && g !== group) lines.push({ kind: "group", title: g });
    if (g) group = g;
    lines.push({
      kind: "cable",
      designation: r.designation,
      from: r.from,
      to: r.to,
      mark: r.cableMark,
      project: r.projectLength === null ? "-" : formatNumber(r.projectLength),
      fact: formatNumber(factLength(r)),
      tray: formatNumber(r.tray),
      smooth: formatNumber(r.smoothPipe),
      corrugated: formatNumber(r.corrugatedPipe),
    });
  }
  const d = decimals;
  const k = 10 ** (d ?? 0);
  const upN = (x: number) => Math.ceil(round3(x * (1 + reservePct / 100) * k) - 1e-9) / k;
  const up = (x: number) => {
    const v = upN(x);
    return d === null ? String(v) : fixedNumber(v, d);
  };
  const num = (x: number) => (d === null ? formatNumber(x) : fixedNumber(x, d));
  /** Сумма с запасом: кабели с запасом — × кф вверх (одним итогом), остальные — как есть. */
  const withReserve = (list: CableRow[], len: (r: CableRow) => number | null) => {
    const on = round3(sum(list.filter(reserveCalc).map(len)));
    const off = round3(sum(list.filter((r) => !reserveCalc(r)).map(len)));
    if (!off) return up(on);
    const v = round3((on ? upN(on) : 0) + off);
    return d === null ? formatNumber(v) : fixedNumber(v, d);
  };
  const tray = round3(sum(rows.map((r) => r.tray))),
    smooth = round3(sum(rows.map((r) => r.smoothPipe))),
    corr = round3(sum(rows.map((r) => r.corrugatedPipe)));
  const marks = new Map<string, { mark: string; project: number | null; fact: number; rows: CableRow[] }>();
  for (const r of rows) {
    if (!r.cableMark.trim()) continue;
    const key = markKey(r.cableMark);
    const m = marks.get(key) ?? { mark: r.cableMark, project: null, fact: 0, rows: [] };
    if (r.projectLength !== null) m.project = round3((m.project ?? 0) + r.projectLength);
    m.fact = round3(m.fact + (factLength(r) ?? 0));
    m.rows.push(r);
    marks.set(key, m);
  }
  const marked = [...marks.values()].flatMap((m) => m.rows);
  return {
    lines,
    total: { tray: num(tray), smooth: num(smooth), corrugated: num(corr) },
    totalReserve: {
      tray: withReserve(rows, (r) => r.tray),
      smooth: withReserve(rows, (r) => r.smoothPipe),
      corrugated: withReserve(rows, (r) => r.corrugatedPipe),
    },
    byMark: [...marks.values()].map((m) => ({
      mark: m.mark,
      project: m.project === null ? "-" : num(m.project),
      fact: num(m.fact),
      factReserve: withReserve(m.rows, factLength),
      // «с учетом кф запаса» — если хоть у одного кабеля марки не указано «нет».
      reserveLabel: m.rows.some((r) => r.reserveLabel !== false),
    })),
    reserve: {
      pct: formatNumber(reservePct),
      fact: withReserve(marked, factLength),
      tray: withReserve(rows, (r) => r.tray),
      smooth: withReserve(rows, (r) => r.smoothPipe),
      corrugated: withReserve(rows, (r) => r.corrugatedPipe),
    },
  };
}

// ---------- 0.46: кабельный журнал СКС набора «Камчатка» ----------

export type KamJournalLine =
  | { kind: "group"; title: string }
  | {
      kind: "cable";
      designation: string;
      zku: string;
      cabinet: string;
      panel: string;
      port: string;
      outlet: string;
      mark: string;
      project: string;
      fact: string;
    };

export interface KamJournal {
  lines: KamJournalLine[];
  /** Итоги по маркам под таблицей: марка, сумма длин по проекту и фактических (как СУММЕСЛИ образца). */
  byMark: { mark: string; project: string; fact: string }[];
}

/** КЖ «Камчатка»: группы (шкафы) и кабели; пустая длина — пустая графа; итоги по маркам. */
export function kamJournal(rows: CableRow[], decimals: number | null = null): KamJournal {
  const lines: KamJournalLine[] = [];
  let group = "";
  for (const r of rows) {
    const g = r.group.trim();
    if (g && g !== group) lines.push({ kind: "group", title: g });
    if (g) group = g;
    lines.push({
      kind: "cable",
      designation: r.designation,
      // Начало трассы без граф СКС — «Откуда», конец без розеточного модуля — «Куда».
      zku: r.zku || r.from,
      cabinet: r.cabinet,
      panel: r.panel,
      port: r.port,
      outlet: r.outlet || r.to,
      mark: r.cableMark,
      project: formatNumber(r.projectLength),
      fact: formatNumber(factLength(r)),
    });
  }
  const num = (x: number) => (decimals === null ? formatNumber(x) : fixedNumber(x, decimals));
  const marks = new Map<string, { mark: string; project: number; fact: number }>();
  for (const r of rows) {
    if (!r.cableMark.trim()) continue;
    const k = markKey(r.cableMark);
    const m = marks.get(k) ?? { mark: r.cableMark, project: 0, fact: 0 };
    m.project = round3(m.project + (r.projectLength ?? 0));
    m.fact = round3(m.fact + (factLength(r) ?? 0));
    marks.set(k, m);
  }
  return { lines, byMark: [...marks.values()].map((m) => ({ mark: m.mark, project: num(m.project), fact: num(m.fact) })) };
}
