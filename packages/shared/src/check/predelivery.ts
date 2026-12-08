// Проверка перед сдачей ИД: то, за что технадзор обычно возвращает документы. Только предупреждения — печать, сборку
// и прочие действия программа не блокирует. Каждое предупреждение указывает ячейку книги (как ошибки печати).
import type { RoleCode } from "../roles.ts";
import { column, roleFromBook } from "../workbook/schema.ts";
import { cellText, parseDateCell, splitRefs, type CellValue } from "../workbook/values.ts";
import { hasUploadedScan, type Book, type BookRow } from "../workbook/records.ts";
import type { Issue } from "../workbook/bundle.ts";

export interface Warning extends Issue {
  act: string;
}

const iso = (v: CellValue | undefined): string | null => {
  const p = parseDateCell(v ?? null);
  return p.ok ? p.value : null;
};
const ru = (d: string) => d.split("-").reverse().join(".");
const norm = (s: string) => s.trim().toLowerCase();
const roleOf = (label: string): RoleCode | null => roleFromBook(label);
const hasScan = (r: BookRow) => hasUploadedScan(r);
/** Нет скана: в «Скане» только имя файла (сам файл не загружен) или пусто. */
const noScanText = (r: BookRow) => {
  const name = cellText(r.v.file ?? null);
  return name ? `в «Скане» только имя «${name}» — файл не загружен` : "нет скана";
};

/**
 * Предупреждения по актам (в порядке актов). Повтор одной и той же ячейки (документ качества в нескольких актах)
 * — один раз, с первым актом. today — ГГГГ-ММ-ДД.
 */
export function checkActs(book: Book, acts: readonly string[], today: string): Warning[] {
  const rows = (t: keyof Book["tables"]) => book.tables[t] ?? [];
  const out: Warning[] = [];
  const seen = new Set<string>();
  const warn = (act: string, table: Warning["table"], row: number | null, column: string, message: string, key?: string) => {
    const k = key ?? `${table}|${row}|${column}|${message.replace(/«[^»]*»/g, "")}`;
    if (seen.has(k)) return;
    seen.add(k);
    out.push({ act, table, row, column, message });
  };
  const contract = iso(book.object.contractDate);
  const docsOf = (m: string) => rows("ДокументыКачества").filter((d) => splitRefs(d.v.materials ?? null).some((x) => norm(x) === norm(m)));
  const reps = rows("Представители");
  const rolesInBook = [...new Set(reps.map((r) => roleOf(cellText(r.v.role ?? null))).filter((r): r is RoleCode => !!r))];

  for (const act of acts) {
    const a = rows("Акты").find((r) => cellText(r.v.baseNumber ?? null) === act);
    if (!a) continue;
    const date = iso(a.v.date);
    const start = iso(a.v.dateStart),
      end = iso(a.v.dateEnd);
    const A = `акт ${act}`;

    // Даты акта и работ.
    if (start && end && start > end) warn(act, "Акты", a.row, "Окончание работ", `${A}: окончание работ (${ru(end)}) раньше начала (${ru(start)})`);
    if (date && end && end > date) warn(act, "Акты", a.row, "Окончание работ", `${A}: окончание работ (${ru(end)}) позже даты акта (${ru(date)})`);
    if (date && date > today) warn(act, "Акты", a.row, "Дата акта", `${A}: дата акта ${ru(date)} ещё не наступила`);
    if (contract && start && start < contract)
      warn(act, "Акты", a.row, "Начало работ", `${A}: начало работ (${ru(start)}) раньше даты договора (${ru(contract)})`);

    // Подписанты: роль есть в книге, но ни у кого полномочия не действуют на дату акта — подписи не будет.
    // 0.30: по ролям, где подписанты выбраны в акте, — проверка выбранных (не блокирует: выбор пользователя главнее).
    const chosen = splitRefs(a.v.signers ?? null);
    const chosenSet = new Set(chosen.map(norm));
    const picked = reps.filter((r) => chosenSet.has(norm(cellText(r.v.fullName ?? null))));
    const pickedRoles = new Set(picked.map((r) => roleOf(cellText(r.v.role ?? null))));
    for (const name of chosen)
      if (!picked.some((r) => norm(cellText(r.v.fullName ?? null)) === norm(name)))
        warn(act, "Акты", a.row, "Подписанты", `${A}: подписанта «${name}» нет в «Представителях» — его подпись не попадёт в документы`);
    if (date)
      for (const name of new Set(picked.map((r) => cellText(r.v.fullName ?? null)))) {
        const own = picked.filter((r) => cellText(r.v.fullName ?? null) === name);
        const ok = own.some((r) => {
          const f = iso(r.v.validFrom),
            t = iso(r.v.validTo);
          return (!f || f <= date) && (!t || date <= t);
        });
        if (!ok)
          warn(
            act,
            "Представители",
            own[0].row,
            "Действует по",
            `${A} от ${ru(date)}: у выбранного подписанта ${name} полномочия по «Действует с/по» на эту дату не действуют — подпись будет, проверьте приказ`,
          );
      }
    if (date)
      for (const role of rolesInBook) {
        if (pickedRoles.has(role)) continue;
        const of = reps.filter((r) => roleOf(cellText(r.v.role ?? null)) === role);
        const active = of.filter((r) => {
          const f = iso(r.v.validFrom),
            t = iso(r.v.validTo);
          return (!f || f <= date) && (!t || date <= t);
        });
        if (!active.length)
          warn(
            act,
            "Представители",
            of[0].row,
            "Действует по",
            `${A} от ${ru(date)}: нет представителя «${cellText(of[0].v.role ?? null)}» с действующими полномочиями — строка подписи будет пустой (проверьте «Действует с/по»)`,
            `role|${role}`,
          );
      }

    // Материалы акта и их документы качества.
    const vor = rows("ВОР").filter((r) => cellText(r.v.act ?? null) === act);
    for (const m of rows("МатериалыАктов").filter((r) => cellText(r.v.act ?? null) === act)) {
      const name = cellText(m.v.material ?? null);
      if (!name || !rows("Материалы").some((x) => norm(cellText(x.v.name ?? null)) === norm(name))) continue;
      const docs = docsOf(name);
      if (!docs.length) warn(act, "МатериалыАктов", m.row, "Материал", `${A}: у материала «${name}» нет документов качества`);
      // Документ качества считается по загруженному файлу, а не по строке с названием в таблице.
      else if (!docs.some(hasScan))
        warn(
          act,
          "МатериалыАктов",
          m.row,
          "Материал",
          `${A}: у материала «${name}» нет загруженного документа качества — в «Документах качества» ${docs.length === 1 ? "есть строка" : `есть ${docs.length} строки`}, но без файла скана`,
        );
      const hasVor = vor.some((v) => norm(cellText(v.v.material ?? null)) === norm(name) && cellText(v.v.quantity ?? null));
      if (!cellText(m.v.quantity ?? null) && !hasVor)
        warn(act, "МатериалыАктов", m.row, "Кол-во", `${A}: у материала «${name}» нет количества — пусто и в ВОР нет объёмов`);
      for (const d of docs) {
        const label = `${cellText(d.v.type ?? null) || "документ"} ${cellText(d.v.number ?? null)}`.trim();
        const valid = iso(d.v.validUntil),
          issued = iso(d.v.issueDate);
        if (date && valid && valid < date)
          warn(
            act,
            "ДокументыКачества",
            d.row,
            "Действует до",
            `«${label}» (${name}): срок действия истёк ${ru(valid)} — раньше даты акта ${act} (${ru(date)}); проверьте, что материал поставлен в период действия, или приложите действующий`,
          );
        if (date && issued && issued > date)
          warn(act, "ДокументыКачества", d.row, "Дата", `«${label}» (${name}): дата документа ${ru(issued)} позже даты акта ${act} (${ru(date)})`);
        if (!hasScan(d)) warn(act, "ДокументыКачества", d.row, "Скан", `«${label}» (${name}): ${noScanText(d)}`);
        if (!cellText(d.v.sheets ?? null)) warn(act, "ДокументыКачества", d.row, "Листов", `«${label}» (${name}): не указано число листов`);
      }
    }

    // Исполнительные схемы акта.
    for (const s of rows("Схемы").filter((r) => cellText(r.v.act ?? null) === act)) {
      const label = `${cellText(s.v.kind ?? null) || "Схема"} ${cellText(s.v.number ?? null)}`.trim();
      const sd = iso(s.v.date);
      if (date && sd && sd > date) warn(act, "Схемы", s.row, "Дата", `${A}: «${label}» датирована ${ru(sd)} — позже даты акта (${ru(date)})`);
      if (!hasScan(s)) warn(act, "Схемы", s.row, "Скан", `${A}: у «${label}» ${noScanText(s)}`);
    }
  }
  return out;
}

/** Все акты книги по порядку строк «Базы актов». */
export const allActs = (book: Book): string[] => [...new Set((book.tables["Акты"] ?? []).map((r) => cellText(r.v.baseNumber ?? null)).filter(Boolean))];

/** «3 предупреждения» */
export function warningsText(n: number): string {
  const m10 = n % 10,
    m100 = n % 100;
  const w = m10 === 1 && m100 !== 11 ? "предупреждение" : m10 >= 2 && m10 <= 4 && (m100 < 12 || m100 > 14) ? "предупреждения" : "предупреждений";
  return `${n} ${w}`;
}

/**
 * 0.52.16: полномочия представителя скоро кончаются (в ближайшие days дней), а замены по этой роли нет —
 * после этой даты новые акты останутся без подписи. Предупреждение заранее, а не на уже напечатанном акте.
 */
export function expiringAuthorities(book: Book, today: string, days = 30): Warning[] {
  const reps = book.tables["Представители"] ?? [];
  const limit = new Date(`${today}T00:00:00Z`);
  limit.setUTCDate(limit.getUTCDate() + days);
  const until = limit.toISOString().slice(0, 10);
  const out: Warning[] = [];
  for (const r of reps) {
    const to = iso(r.v.validTo);
    const name = cellText(r.v.fullName ?? null);
    if (!to || !name || to < today || to > until) continue;
    const role = roleOf(cellText(r.v.role ?? null));
    // Есть другой представитель той же роли, чьи полномочия идут дальше, — замена уже внесена.
    const replaced = reps.some((x) => {
      if (x === r || roleOf(cellText(x.v.role ?? null)) !== role) return false;
      const xTo = iso(x.v.validTo);
      return xTo === null || xTo > to;
    });
    if (replaced) continue;
    const left = Math.round((Date.parse(`${to}T00:00:00Z`) - Date.parse(`${today}T00:00:00Z`)) / 86_400_000);
    out.push({
      act: "",
      table: "Представители",
      row: r.row,
      column: column("Представители", "validTo").header,
      message: `Полномочия «${name}» действуют по ${ru(to)} (${left ? `осталось ${left} дн.` : "последний день"}) — внесите продлённое полномочие или нового представителя`,
    });
  }
  return out;
}
