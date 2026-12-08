// 0.42: «Книга» в окне программы по макету — оглавление разделов с состоянием и листы Excel; вкладки разделов:
// список строк (поиск, +1, +10, копия, вверх/вниз, удалить) | карточка строки (поля книги) | как будет напечатано / инструменты.
import { inExcel } from "./excelFront.ts";
import { docIssues } from "./docCheck.ts";
import type { CellTarget } from "./cellNav.ts";
import { useContext, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { SHEETS, TABLES, column, type TableName } from "@idk/shared/workbook/schema";
import { TableGrid } from "./grid/TableGrid.tsx";
import { KjSummary } from "./extras/KjSummary.tsx";
import type { TableData } from "@idk/shared/workbook/store";
import { tableRows } from "@idk/shared/workbook/store";
import { addRows, deleteRows, duplicateRow, moveRow } from "@idk/shared/workbook/rowOps";
import { hasUploadedScan, type BookRow } from "@idk/shared/workbook/records";
import { sheetPlan } from "@idk/shared/workbook/sheets";
import { actsOverview, shortNumbers, statusText } from "@idk/shared/acts/overview";
import { findReferences, renameKey } from "@idk/shared/workbook/refs";
import { cellText, parseNumberCell } from "@idk/shared/workbook/values";
import type { BookPort } from "../book/bookPort.ts";
import type { BookState } from "./useBook.ts";
import type { ScreenId } from "./screens.ts";
import { RowCard, type PendingRename } from "./card/RowCard.tsx";
import { ImportantDialog } from "./ImportantDialog.tsx";
import { IssueIcon } from "./IssueTable.tsx";
import { ScanImport } from "./extras/ScanImport.tsx";
import { SpecExtras, SpecMatchTool } from "./extras/SpecExtras.tsx";
import { OjrExtras } from "./extras/OjrExtras.tsx";
import { PreDelivery } from "./extras/PreDelivery.tsx";
import { BookHygiene } from "./extras/BookHygiene.tsx";
import { PrintOptionsContext, UserTemplateContext } from "./templateContext.ts";
import { bundleFor } from "./print.ts";
import { todayIso } from "./today.ts";
import type { UserTemplate } from "@idk/shared/forms/template";
import { libKindOf } from "@idk/shared/library/model";
import { SchemesFromFolder } from "./extras/SchemesFromFolder.tsx";
import {
  emptyImportant,
  rowView,
  ObjectCard,
  ActPreview,
  MaterialQuantity,
  OjrCalendar,
  RepTimeline,
  rowMarks,
  ScanCard,
  SchemesSide,
  Point4,
  WherePrinted,
  LibCard,
  word,
  t,
} from "./bookSide.tsx";

type TabId = "toc" | "requisites" | "reps" | "acts" | "materials" | "schemes" | "volumes" | "cables" | "tests" | "kits" | "ojr";
interface Tab {
  id: TabId;
  label: string;
  tables: TableName[];
  sheet: string;
}
const TABS: Tab[] = [
  { id: "requisites", label: "Реквизиты", tables: ["Объект", "Организации", "Шифры"], sheet: "Реквизиты" },
  { id: "reps", label: "Представители", tables: ["Представители"], sheet: "Представители" },
  { id: "materials", label: "Материалы", tables: ["Материалы"], sheet: "Материалы" },
  { id: "schemes", label: "Схемы", tables: ["Схемы"], sheet: "Исполнительные схемы" },
  { id: "volumes", label: "Объёмы", tables: ["МатериалыАктов", "ВОР"], sheet: "Материалы в актах" },
  { id: "cables", label: "Кабельный журнал", tables: ["КабельныйЖурнал"], sheet: "Кабельный журнал" },
  {
    id: "tests",
    label: "Испытания",
    tables: [
      "Протоколы",
      "ПереченьОборудования",
      "Электролаборатория",
      "СредстваИзмерений",
      "ИзмеренияМарок",
      "ДокументыКабелей",
      "ИспытанияКЛ",
      "ЗамерыАвтоматов",
      "ЗамерыУЗО",
      "ЗамерыФазаНуль",
      "ЗамерыМеталлосвязи",
      "ЗамерыЗаземления",
      "ОсмотрБарабанов",
      "ПрогревБарабанов",
      "ТрубныеПроводки",
      "ЗамерыВолокон",
      "ЗамерыСКС",
    ],
    sheet: "Протоколы и акты",
  },
  { id: "kits", label: "Комплекты", tables: ["Комплекты", "АктыКомплектов", "РеестрИД"], sheet: "Комплекты" },
  { id: "ojr", label: "ОЖР", tables: ["ОЖР3", "ОЖР5"], sheet: "ОЖР Раздел 3" },
];
/** Вспомогательные таблицы — на какой вкладке показать их строку при переходе к исправлению. */
const TAB_OF: Partial<Record<TableName, TabId>> = {
  МатериалыАктов: "volumes",
  ВОР: "volumes",
  ДокументыКачества: "materials",
  Спецификация: "materials",
  Электролаборатория: "cables",
  СредстваИзмерений: "cables",
  ИзмеренияМарок: "cables",
  ДокументыКабелей: "cables",
  Протоколы: "tests",
  ПереченьОборудования: "tests",
};

/** Подписи таблиц вкладки «Испытания» (в карточках — заголовки групп). */
const TABLE_LABEL: Partial<Record<TableName, string>> = {
  ПереченьОборудования: "Перечень оборудования",
  Электролаборатория: "Электролаборатория",
  СредстваИзмерений: "Средства измерений",
  ДокументыКабелей: "Документы кабелей",
  ИспытанияКЛ: "Испытания КЛ",
  ЗамерыАвтоматов: "Автоматы",
  ЗамерыУЗО: "УЗО",
  ЗамерыФазаНуль: "Фаза–нуль",
  ЗамерыМеталлосвязи: "Металлосвязь",
  ЗамерыЗаземления: "Заземление",
  ОсмотрБарабанов: "Осмотр барабанов",
  ПрогревБарабанов: "Прогрев барабанов",
  ТрубныеПроводки: "Трубные проводки",
  ЗамерыВолокон: "Волокна",
  ЗамерыСКС: "СКС",
};

const GROUP: Partial<Record<TableName, string>> = {
  МатериалыАктов: "Материалы в актах",
  ВОР: "ВОР",
  Протоколы: "Протоколы",
  ИзмеренияМарок: "Измерения марок",
  Объект: "Объект",
  Организации: "Организации",
  Шифры: "Шифры",
  Комплекты: "Комплекты",
  АктыКомплектов: "Акты комплектов",
  РеестрИД: "Реестр ИД",
  ОЖР3: "Раздел 3",
  ОЖР5: "Раздел 5",
};

type Level = "ok" | "warn" | "critical";

/** Пустые важные ячейки строки (подсвечиваются в Excel и в карточке; акт с ними не собирается). */
export function BookScreen({
  port,
  state,
  template,
  needed,
  onScreen,
  onRowsAdded,
  focus,
}: {
  port: BookPort;
  state: BookState;
  template: UserTemplate;
  needed: { on: boolean; set(v: boolean): Promise<void> };
  onScreen(s: ScreenId): void;
  onRowsAdded?: (t: TableName, first: number, n: number) => Promise<void>;
  /** 0.45: открыть место исправления — вкладку, строку и поле. */
  focus?: (CellTarget & { n: number }) | null;
}) {
  const book = state.book!;
  const [tab, setTab] = useState<TabId>("toc");
  const [extra, setExtra] = useState<TableName | null>(null);
  const [sel, setSel] = useState<{ table: TableName; row: number } | null>(null);
  const [data, setData] = useState<Map<TableName, TableData | null>>(new Map());
  const [query, setQuery] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [askDelete, setAskDelete] = useState(false);
  const [important, setImportant] = useState<TableName | null>(null);
  const [rename, setRename] = useState<PendingRename | null>(null);
  const [checkAll, setCheckAll] = useState(0);
  const printOptions = useContext(PrintOptionsContext);
  // Для «Шапки каждого акта» — первый акт, который собирается (шапка у всех актов одна).
  const headerAct = useMemo(() => {
    const nums = (book.tables["Акты"] ?? []).map((r) => t(r.v.baseNumber)).filter(Boolean);
    return nums.find((n) => !!bundleFor(book, n, {}, "aosr", printOptions).bundle) ?? nums[0] ?? null;
  }, [book, printOptions]);
  const current = TABS.find((x) => x.id === tab);
  const tabTables: TableName[] = current ? (extra && !current.tables.includes(extra) ? [...current.tables, extra] : current.tables) : [];
  const short = useMemo(() => shortNumbers((book.tables["Акты"] ?? []).map((r) => t(r.v.baseNumber)).filter(Boolean)), [book]);
  const tplCtx = useContext(UserTemplateContext);
  const optCtx = useContext(PrintOptionsContext);
  const overview = useMemo(
    () => actsOverview(book, state.important, todayIso(), docIssues(book, state.important, tplCtx.template, optCtx)),
    [book, state.important, tplCtx.template, optCtx],
  );
  const actStatus = useMemo(() => new Map(overview.map((a) => [a.number, a])), [overview]);

  // Таблицы вкладки — из книги (с гиперссылками и порядком столбцов листа).
  useEffect(() => {
    if (!current) return;
    let alive = true;
    void port
      .readMany(tabTables)
      .then((m) => alive && setData(m))
      .catch((e: Error) => alive && setError(e.message));
    return () => {
      alive = false;
    };
  }, [port, book, tab, extra]);
  // Место исправления: вкладка таблицы (или ближайшая, со вспомогательной таблицей группой), строка и поле.
  const [flash, setFlash] = useState<{ column: string; n: number } | null>(null);
  const pending = useRef<{ table: TableName; row: number | null; tab: TabId } | null>(null);
  useEffect(() => {
    if (!focus) return;
    const own = TABS.find((x) => x.tables.includes(focus.table));
    // 0.52.7: поля акта — на экране «Акты».
    if (focus.table === "Акты") return onScreen("acts");
    const id = own?.id ?? TAB_OF[focus.table] ?? "toc";
    setExtra(own ? null : focus.table);
    pending.current = { table: focus.table, row: focus.row, tab: id };
    if (id === tab) applyPending();
    else setTab(id);
    const label = focus.table === "Объект" && focus.row !== null ? t((book.tables["Объект"] ?? [])[focus.row]?.v.field ?? null) : focus.column;
    setFlash({ column: label, n: focus.n });
  }, [focus?.n]);
  const applyPending = () => {
    const p = pending.current;
    pending.current = null;
    setQuery("");
    if (!p) return setSel(null);
    if (p.table === "Объект") return setSel({ table: "Объект", row: 0 });
    if (p.row !== null) setModeState("cards");
    setSel(p.row !== null ? { table: p.table, row: p.row } : null);
  };
  useEffect(() => {
    if (pending.current) {
      if (pending.current.tab === tab) applyPending();
    } else {
      setSel(null);
      setQuery("");
      setExtra(null);
    }
    setAskDelete(false);
    setError("");
  }, [tab]);
  // Подсветить поле с ошибкой в карточке (после отрисовки карточки).
  useEffect(() => {
    if (!flash) return;
    const timer = setTimeout(() => {
      const fields = [...document.querySelectorAll<HTMLElement>(".bk-card .field")];
      const want = flash.column.trim().toLowerCase();
      const f =
        fields.find((el) => (el.querySelector(".field-label")?.firstChild?.textContent ?? "").trim().toLowerCase() === want) ??
        fields.find((el) => (el.querySelector(".field-label")?.textContent ?? "").toLowerCase().startsWith(want));
      if (!f) return;
      f.closest("details")?.setAttribute("open", "");
      f.scrollIntoView({ block: "center", behavior: "smooth" });
      f.classList.add("field-flash");
      (f.querySelector("input,textarea,select") as HTMLElement | null)?.focus({ preventScroll: true });
      setTimeout(() => f.classList.remove("field-flash"), 2500);
    }, 350);
    return () => clearTimeout(timer);
  }, [flash, sel, data]);

  const levelOf = (table: TableName, r: BookRow): Level => {
    if (table === "Акты") {
      const a = actStatus.get(t(r.v.baseNumber));
      return a?.status === "blocked" ? "critical" : a?.status === "warn" ? "warn" : "ok";
    }
    return emptyImportant(state, table, r) ? "critical" : "ok";
  };
  const tabLevel = (x: Tab): Level | null => {
    let lv: Level | null = null;
    for (const table of x.tables)
      for (const r of book.tables[table] ?? []) {
        const l = levelOf(table, r);
        if (l === "critical") return "critical";
        if (l === "warn") lv = "warn";
      }
    return lv;
  };

  const rowsOf = (table: TableName) => book.tables[table] ?? [];
  const visibleRows = (table: TableName) => {
    const q = query.trim().toLowerCase();
    return rowsOf(table).filter((r) => {
      if (table === "Объект") return false;
      if (!q) return true;
      return Object.values(r.v).some((v) =>
        cellText(v ?? null)
          .toLowerCase()
          .includes(q),
      );
    });
  };
  const firstTable = tabTables[0];
  const selected =
    sel ??
    (current && firstTable
      ? firstTable === "Объект"
        ? { table: "Объект" as TableName, row: 0 }
        : rowsOf(firstTable)[0]
          ? { table: firstTable, row: rowsOf(firstTable)[0].row }
          : null
      : null);
  const selData = selected ? data.get(selected.table) : null;
  // 0.44: адреса ячеек в карточке — первый столбец таблицы и строка листа первой строки данных.
  const [origin, setOrigin] = useState<{ table: TableName; col: number; row: number } | null>(null);
  const selTable = selected?.table ?? null;
  useEffect(() => {
    if (!selTable) return;
    let alive = true;
    void Promise.all([port.tableStartColumn(selTable), port.tableSheetOffset(selTable)])
      .then(([col, row]) => alive && setOrigin({ table: selTable, col, row }))
      .catch(() => alive && setOrigin(null));
    return () => {
      alive = false;
    };
  }, [port, selTable]);
  const org = origin && origin.table === selTable && origin.col >= 0 ? { col: origin.col, row: origin.row } : null;
  const total = current ? tabTables.reduce((n, x) => n + (x === "Объект" ? 0 : rowsOf(x).length), 0) : 0;

  const run = async (f: () => Promise<void>) => {
    setBusy(true);
    setError("");
    try {
      await f();
      state.refresh();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };
  const target = (table: TableName) => tableRows(port, table);
  const add = (n: number) =>
    run(async () => {
      const table = selected?.table && selected.table !== "Объект" ? selected.table : (current?.tables.find((x) => x !== "Объект") ?? null);
      if (!table) return;
      if (await port.isFiltered(table)) await port.clearFilters(table);
      const first = await addRows(target(table), selected?.table === table ? selected.row : null, n);
      await onRowsAdded?.(table, first, n);
      setSel({ table, row: first });
    });
  const canEdit = !!selected && selected.table !== "Объект";

  const confirmRename = async () => {
    if (!rename) return;
    const r = await renameKey(port, book, rename.table, rename.from, rename.to);
    setRename(null);
    setError(r.ok ? "" : r.message);
    state.refresh();
  };

  // ---------- Оглавление ----------
  const toc = () => {
    const plan = sheetPlan(template, book, needed.on);
    const n = (x: TableName) => (book.tables[x] ?? []).length;
    const acts = overview;
    const blocked = acts.filter((a) => a.status === "blocked").length;
    const warn = acts.filter((a) => a.status === "warn").length;
    const docs = book.tables["ДокументыКачества"] ?? [];
    const noScan = docs.filter((r) => (t(r.v.number) || t(r.v.type)) && !hasUploadedScan(r)).length;
    const schemesNoScan = (book.tables["Схемы"] ?? []).filter((r) => !hasUploadedScan(r)).length;
    const cableM = (book.tables["КабельныйЖурнал"] ?? []).reduce((s, r) => {
      const p = parseNumberCell(r.v.cableLength ?? null);
      return s + (p.ok && p.value ? p.value : 0);
    }, 0);
    const marks = new Set((book.tables["КабельныйЖурнал"] ?? []).map((r) => t(r.v.cableMark)).filter(Boolean)).size;
    const crit = (tabId: TabId) => {
      const x = TABS.find((y) => y.id === tabId)!;
      return x.tables.reduce((s, table) => s + (book.tables[table] ?? []).filter((r) => table !== "Акты" && emptyImportant(state, table, r)).length, 0);
    };
    const items: { id: TabId; text: ReactNode; count: number | null; level: Level }[] = [
      {
        id: "requisites",
        text: (
          <>
            объект, <b>{n("Организации")}</b> {word(n("Организации"), "организация", "организации", "организаций")}, <b>{n("Шифры")}</b>{" "}
            {word(n("Шифры"), "шифр", "шифра", "шифров")}
          </>
        ),
        count: null,
        level: !t(book.object.name) ? "critical" : crit("requisites") ? "critical" : "ok",
      },
      {
        id: "reps",
        text: crit("reps") ? (
          <>
            <b>{crit("reps")}</b> строк с пустыми важными ячейками
          </>
        ) : (
          "полномочия — по датам «Действует с/по»"
        ),
        count: n("Представители"),
        level: crit("reps") ? "critical" : n("Представители") ? "ok" : "warn",
      },
      {
        id: "acts",
        text:
          blocked || warn ? (
            <>
              {blocked > 0 && (
                <>
                  <b>{blocked}</b> не {word(blocked, "собирается", "собираются", "собираются")}
                </>
              )}
              {blocked > 0 && warn > 0 && " · "}
              {warn > 0 && (
                <>
                  <b>{warn}</b> с замечаниями
                </>
              )}
            </>
          ) : acts.length ? (
            "все акты собираются"
          ) : (
            "актов пока нет"
          ),
        count: acts.length,
        level: blocked ? "critical" : warn ? "warn" : "ok",
      },
      {
        id: "materials",
        text: noScan ? (
          <>
            <b>{noScan}</b> {word(noScan, "документ", "документа", "документов")} качества без скана
          </>
        ) : !n("Материалы") ? (
          "материалов пока нет"
        ) : (
          "документы качества со сканами"
        ),
        count: n("Материалы"),
        level: crit("materials") ? "critical" : noScan ? "warn" : "ok",
      },
      {
        id: "schemes",
        text: schemesNoScan ? (
          <>
            <b>{schemesNoScan}</b> без скана
          </>
        ) : n("Схемы") ? (
          "сканы приложены"
        ) : (
          "схем пока нет"
        ),
        count: n("Схемы"),
        level: schemesNoScan ? "warn" : "ok",
      },
      {
        id: "cables",
        text: cableM ? (
          <>
            всего <b>{Math.round(cableM).toLocaleString("ru")} м</b> кабеля, <b>{marks}</b> {word(marks, "марка", "марки", "марок")}
          </>
        ) : (
          "кабельные линии актов"
        ),
        count: n("КабельныйЖурнал"),
        level: "ok",
      },
      {
        id: "kits",
        text: (
          <>
            в реестре <b>{n("РеестрИД")}</b> {word(n("РеестрИД"), "документ", "документа", "документов")}
          </>
        ),
        count: new Set((book.tables["Комплекты"] ?? []).map((r) => t(r.v.number)).filter(Boolean)).size,
        level: "ok",
      },
      { id: "ojr", text: "разделы 3 и 5 собираются из актов", count: n("ОЖР3"), level: "ok" },
    ];
    const sheetRows = (name: string) => SHEETS.find((s) => s.name === name)!.tables.reduce((s, x) => s + (book.tables[x]?.length ?? 0), 0);
    const toggleSheet = (name: string, show: boolean) => void run(async () => port.setSheetsVisible(show ? [name] : [], show ? [] : [name]));
    return (
      <div className="bk-toc-grid">
        <section className="bk-toc">
          <ol>
            {items.map((x, i) => (
              <li key={x.id}>
                <button onClick={() => (x.id === "acts" ? onScreen("acts") : setTab(x.id))}>
                  <span className="bk-toc-n mono">{String(i + 1).padStart(2, "0")}</span>
                  <span className="bk-toc-title">
                    {x.id === "acts" ? "Акты ↗" : x.id === "ojr" ? "Общий журнал работ" : TABS.find((y) => y.id === x.id)!.label}
                  </span>
                  <span className="bk-toc-lead" />
                  <span className="bk-toc-text">{x.text}</span>
                  <span className="bk-toc-count mono">{x.count ?? ""}</span>
                  <IssueIcon level={x.level} />
                </button>
              </li>
            ))}
          </ol>
          <footer className="bk-toc-foot">
            <button className="btn" onClick={() => onScreen("wizard")}>
              Мастер первого акта
            </button>
            <button className="btn" onClick={() => setCheckAll((v) => v + 1)}>
              Проверить книгу целиком
            </button>
            <span className="muted">Щелчок по разделу открывает его карточки. Число справа — строк на листе.</span>
          </footer>
          {checkAll > 0 && (
            <div className="bk-pad">
              <BookHygiene port={port} state={state} trigger={checkAll} />
              <PreDelivery port={port} state={state} acts={overview.map((a) => a.number)} what="все акты" trigger={checkAll} />
            </div>
          )}
        </section>
        <aside className="bk-side">
          <section className="bk-side-card bk-sheets">
            <header>
              <h3>
                Листы Excel{" "}
                <span className="mono muted">
                  {plan.visible.length} из {SHEETS.length}
                </span>
              </h3>
              <label className="switch" title="Только нужные листы: служебные и не нужные шаблону — скрыты">
                <input type="checkbox" checked={needed.on} disabled={busy} onChange={(e) => void run(() => needed.set(e.target.checked))} />
                <span />
              </label>
            </header>
            <ul>
              {SHEETS.map((s) => {
                const on = plan.visible.includes(s.name);
                return (
                  <li key={s.name} className={on ? undefined : "bk-sheet-off"}>
                    <span className={`bk-swatch bk-sw-${TABS.find((x) => x.tables.some((tb) => s.tables.includes(tb)))?.id ?? "other"}`} />
                    <button className="bk-sheet-name" onClick={() => void inExcel(port.activateSheet(s.name))} title="Открыть лист в Excel">
                      {s.name}
                    </button>
                    <span className="mono muted">{sheetRows(s.name) || ""}</span>
                    <button
                      className="btn btn-ghost btn-icon"
                      onClick={() => toggleSheet(s.name, !on)}
                      title={on ? "Скрыть лист в Excel" : "Показать лист в Excel"}
                    >
                      {on ? "◉" : "◌"}
                    </button>
                  </li>
                );
              })}
            </ul>
            <p className="muted">«Только нужные листы» прячет служебные и не нужные шаблону листы; показать любой — кнопкой справа.</p>
          </section>
          <section className="bk-side-card">
            <h3>
              <span className="bk-pink" /> Важные столбцы
            </h3>
            <p className="muted">Пустая важная ячейка подсвечена розовым и в Excel, и в карточке. Пока она пуста, акт не собирается.</p>
          </section>
        </aside>
      </div>
    );
  };

  // ---------- 0.47: таблица (кабельный журнал, материалы) ----------
  const gridTab = !!current && !["requisites", "kits", "ojr"].includes(current.id) && !extra;
  const modeKey = `idk.bookMode.${current?.id ?? ""}`;
  // Акты, представители и схемы — по умолчанию карточками (там проверки и дополнения), остальное — таблицей.
  const defaultMode: "table" | "cards" = current && ["acts", "reps", "schemes"].includes(current.id) ? "cards" : "table";
  const [mode, setModeState] = useState<"table" | "cards">("table");
  useEffect(() => {
    try {
      const v = localStorage.getItem(modeKey);
      setModeState(v === "cards" || v === "table" ? v : defaultMode);
    } catch {
      setModeState(defaultMode);
    }
  }, [modeKey]);
  const setMode = (m: "table" | "cards") => {
    setModeState(m);
    try {
      localStorage.setItem(modeKey, m);
    } catch {
      /* без памяти */
    }
  };
  const modeSwitch = gridTab ? (
    <span className="bk-mode" role="group" aria-label="Вид раздела">
      <button className={mode === "table" ? "bk-mode-on" : undefined} onClick={() => setMode("table")}>
        Таблица
      </button>
      <button className={mode === "cards" ? "bk-mode-on" : undefined} onClick={() => setMode("cards")}>
        Карточки
      </button>
    </span>
  ) : null;
  const [kjAct, setKjAct] = useState<string>("");
  /** Таблица вкладки с несколькими таблицами («Объёмы», «Испытания») и фильтр по акту. */
  const [gridTable, setGridTable] = useState<Partial<Record<TabId, TableName>>>({});
  const pickedTable = current && gridTable[current.id];
  const curSheet = (pickedTable && SHEETS.find((x) => x.tables.includes(pickedTable))?.name) || current?.sheet || "Реквизиты";
  const [gridAct, setGridAct] = useState<Partial<Record<TableName, string>>>({});
  const gridView = () => {
    if (current?.id === "cables") {
      const acts = (book.tables["Акты"] ?? []).map((r) => t(r.v.baseNumber)).filter(Boolean);
      const withCables = new Set(rowsOf("КабельныйЖурнал").map((r) => t(r.v.act)));
      const act = kjAct === "*" ? "*" : kjAct && acts.includes(kjAct) ? kjAct : (acts.find((a) => withCables.has(a)) ?? acts[0] ?? "*");
      const rows = rowsOf("КабельныйЖурнал").filter((r) => act === "*" || t(r.v.act) === act);
      const cols = TABLES["КабельныйЖурнал"].columns.filter((c) => !c.service && (act === "*" || c.key !== "act"));
      const set = printOptions?.formSet ?? "sbd";
      const KAM = ["group", "designation", "zku", "cabinet", "panel", "port", "outlet", "cableMark", "projectLength", "cableLength"];
      const TI = ["group", "designation", "from", "to", "cableMark", "projectLength", "cableLength", "tray", "smoothPipe", "corrugatedPipe"];
      const SBD = ["group", "designation", "from", "to", "direction", "cableMark", "cableLength", "pipeMark", "pipeLength", "note"];
      const base = set === "kam" ? KAM : set === "ti" ? TI : SBD;
      const last = rows[rows.length - 1];
      return (
        <div className="bk-grid">
          <header className="bk-grid-head">
            <label>
              Акт{" "}
              <select value={act} onChange={(e) => setKjAct(e.target.value)}>
                {acts.map((a) => (
                  <option key={a} value={a}>
                    {short.get(a) ?? a}
                    {withCables.has(a) ? ` — ${rowsOf("КабельныйЖурнал").filter((r) => t(r.v.act) === a).length} каб.` : ""}
                  </option>
                ))}
                <option value="*">Все кабели</option>
              </select>
            </label>
            <span className="muted">
              {rows.length} {word(rows.length, "кабель", "кабеля", "кабелей")}
              {act !== "*" && " · новые строки — в этот акт, с группой последней строки"}
            </span>
            {set === "ti" && <span className="muted">кф запаса — по марке кабеля: «Испытания» → «Измерения марок»</span>}
            {modeSwitch}
          </header>
          <TableGrid
            key={`kj:${act}`}
            port={port}
            state={state}
            table="КабельныйЖурнал"
            rows={rows}
            columns={cols}
            defaultVisible={act === "*" ? ["act", ...base] : base}
            storageKey={`kj.${set}.${act === "*" ? "all" : "act"}`}
            newRow={() => ({
              ...(act !== "*" ? { [column("КабельныйЖурнал", "act").header]: act } : {}),
              ...(last && t(last.v.group) ? { [column("КабельныйЖурнал", "group").header]: t(last.v.group) } : {}),
            })}
            onRowsAdded={onRowsAdded}
            onOpenRow={(row) => {
              setMode("cards");
              setSel({ table: "КабельныйЖурнал", row });
            }}
          />
          {/* 0.52.7: итог по акту — что и сколько (кабель по маркам, лоток, трубы). */}
          {act !== "*" && <KjSummary book={book} act={act} />}
        </div>
      );
    }
    if (current && current.id !== "materials") return genericGrid(current);
    const rows = rowsOf("Материалы");
    // 0.52.7: «Док.N: скан» — тоже в таблице (по кнопке «Столбцы»): прикрепить прямо в ячейке.
    const cols = TABLES["Материалы"].columns.filter((c) => !c.service || c.type === "formula" || c.type === "file");
    return (
      <div className="bk-grid">
        <header className="bk-grid-head">
          <strong>
            {rows.length} {word(rows.length, "материал", "материала", "материалов")}
          </strong>
          <span className="muted">документы качества — столбцы «Док.N»; сканы — «Док.N: скан» (кнопка «Столбцы»), в карточке строки или пачкой ниже</span>
          {modeSwitch}
        </header>
        {/* 0.52.7: распознавание пачки сканов — на виду, а не в свёрнутых «Инструментах раздела». */}
        <ScanImport port={port} state={state} />
        <TableGrid
          port={port}
          state={state}
          table="Материалы"
          rows={rows}
          columns={cols}
          defaultVisible={["name", "mark", "manufacturer", "unit", "quantity", "rest", "d1type", "d1number", "d1date", "d1valid", "d1sheets"]}
          storageKey="materials"
          onRowsAdded={onRowsAdded}
          onOpenRow={(row) => {
            setMode("cards");
            setSel({ table: "Материалы", row });
          }}
        />
        <details className="bk-grid-tools">
          <summary>Инструменты раздела: спецификация, сверка</summary>
          <SpecExtras port={port} state={state} />
          <SpecMatchTool port={port} state={state} />
        </details>
      </div>
    );
  };
  // Любая таблица вкладки: выбор таблицы (если их несколько) и акта (если у таблицы есть столбец «Акт»).
  const genericGrid = (tabDef: Tab) => {
    const many = tabDef.tables.length > 1;
    const table = many ? (gridTable[tabDef.id] && tabDef.tables.includes(gridTable[tabDef.id]!) ? gridTable[tabDef.id]! : tabDef.tables[0]) : tabDef.tables[0];
    const all = rowsOf(table);
    const actCol = TABLES[table].columns.find((c) => c.type === "ref" && c.ref === "Акты" && c.key === "act");
    const acts = (book.tables["Акты"] ?? []).map((r) => t(r.v.baseNumber)).filter(Boolean);
    const act = actCol ? (gridAct[table] && (gridAct[table] === "*" || acts.includes(gridAct[table]!)) ? gridAct[table]! : "*") : "*";
    const rows = all.filter((r) => act === "*" || t(r.v.act) === act);
    // 0.52.7: «Скан» (не служебный) — в таблице: прикрепить прямо в ячейке.
    const cols = TABLES[table].columns.filter((c) => (c.type !== "file" || !c.service) && !(act !== "*" && c === actCol));
    const sheetOf = (tb: TableName) => SHEETS.find((x) => x.tables.includes(tb))?.name ?? "";
    const label = (tb: TableName) => GROUP[tb] ?? TABLE_LABEL[tb] ?? tb;
    return (
      <div className="bk-grid">
        {many && (
          <nav className="bk-grid-tables" aria-label="Таблица">
            {[...new Set(tabDef.tables.map(sheetOf))].map((sh) => (
              <span key={sh} className="bk-grid-sheet">
                <span className="wn-cap">{sh}</span>
                {tabDef.tables
                  .filter((tb) => sheetOf(tb) === sh)
                  .map((tb) => (
                    <button key={tb} className={`chip${tb === table ? " chip-active" : ""}`} onClick={() => setGridTable((m) => ({ ...m, [tabDef.id]: tb }))}>
                      {label(tb)} <span className="mono muted">{rowsOf(tb).length || ""}</span>
                    </button>
                  ))}
              </span>
            ))}
          </nav>
        )}
        <header className="bk-grid-head">
          {actCol && (
            <label>
              Акт{" "}
              <select value={act} onChange={(e) => setGridAct((m) => ({ ...m, [table]: e.target.value }))}>
                <option value="*">Все акты</option>
                {acts.map((a) => (
                  <option key={a} value={a}>
                    {short.get(a) ?? a}
                  </option>
                ))}
              </select>
            </label>
          )}
          <strong>
            {rows.length} {word(rows.length, "строка", "строки", "строк")}
          </strong>
          <span className="muted">
            {many ? `${label(table)} · ` : ""}лист «{sheetOf(table)}»{act !== "*" ? " · новые строки — в этот акт" : ""}
          </span>
          {modeSwitch}
        </header>
        <TableGrid
          key={`${table}:${act}`}
          port={port}
          state={state}
          table={table}
          rows={rows}
          columns={cols}
          storageKey={`${table}.${act === "*" ? "all" : "act"}`}
          newRow={() => (act !== "*" && actCol ? { [actCol.header]: act } : {})}
          onRowsAdded={onRowsAdded}
          onOpenRow={(row) => {
            setMode("cards");
            setSel({ table, row });
          }}
        />
      </div>
    );
  };

  // ---------- Вкладка раздела ----------
  const editor = () => {
    if (!current) return null;
    if (gridTab && mode === "table") return gridView();
    const groups = tabTables;
    const view = selected && selected.table !== "Объект" ? rowsOf(selected.table).find((r) => r.row === selected.row) : null;
    const head = view ? rowView(selected!.table, view, short) : null;
    const level = view ? levelOf(selected!.table, view) : null;
    const a = selected?.table === "Акты" && view ? actStatus.get(t(view.v.baseNumber)) : undefined;
    const list = selected ? rowsOf(selected.table) : [];
    const pos = view ? list.findIndex((r) => r.row === view.row) : -1;
    const go = (d: -1 | 1) => {
      const r = list[pos + d];
      if (r && selected) setSel({ table: selected.table, row: r.row });
    };
    return (
      <div className="bk-ed">
        <section className="bk-list">
          <header>
            <strong>
              {total} {current.id === "acts" && !extra ? word(total, "акт", "акта", "актов") : word(total, "строка", "строки", "строк")}
            </strong>
            <span className="muted"> · {current.sheet}</span>
            <input type="search" placeholder="Поиск…" value={query} onChange={(e) => setQuery(e.target.value)} aria-label="Поиск по строкам" />
            {modeSwitch}
          </header>
          <div className="bk-rows">
            {groups.map((table) => (
              <div key={table}>
                {groups.length > 1 && (
                  <div className="bk-group">
                    <span className="wn-cap">{GROUP[table] ?? TABLE_LABEL[table] ?? table}</span>
                    <span className="mono muted">{table === "Объект" ? `${(book.tables["Объект"] ?? []).length} полей` : rowsOf(table).length}</span>
                  </div>
                )}
                {table === "Объект" ? (
                  <button className={`bk-row${selected?.table === "Объект" ? " bk-row-on" : ""}`} onClick={() => setSel({ table: "Объект", row: 0 })}>
                    <IssueIcon level={t(book.object.name) ? "ok" : "critical"} />
                    <span className="bk-row-body">
                      <b>Объект</b>
                      <span>наименование, адрес, договор, участники</span>
                    </span>
                  </button>
                ) : (
                  visibleRows(table).map((r) => {
                    const v = rowView(table, r, short);
                    const on = selected?.table === table && selected.row === r.row;
                    return (
                      <button key={r.row} className={`bk-row${on ? " bk-row-on" : ""}`} onClick={() => setSel({ table, row: r.row })}>
                        <IssueIcon level={levelOf(table, r)} />
                        <span className="bk-row-body">
                          <span className="bk-row-top">
                            <b className={v.mono ? "mono" : undefined}>{v.title || <span className="muted">(пусто)</span>}</b>
                            {v.right && <span className="mono muted">{v.right}</span>}
                          </span>
                          {v.sub && <span className="bk-row-sub">{v.sub}</span>}
                        </span>
                      </button>
                    );
                  })
                )}
              </div>
            ))}
          </div>
          <footer className="bk-list-tools">
            <button className="btn" disabled={busy} onClick={() => void add(1)} title="Добавить строку">
              + 1
            </button>
            <button className="btn" disabled={busy} onClick={() => void add(10)} title="Добавить 10 строк">
              + 10
            </button>
            <button
              className="btn btn-icon"
              disabled={busy || !canEdit}
              onClick={() => void run(async () => setSel({ table: selected!.table, row: await duplicateRow(target(selected!.table), selected!.row) }))}
              title="Копия строки"
            >
              ⧉
            </button>
            <button
              className="btn btn-icon"
              disabled={busy || !canEdit}
              onClick={() => void run(async () => setSel({ table: selected!.table, row: await moveRow(target(selected!.table), selected!.row, -1) }))}
              title="Вверх"
            >
              ↑
            </button>
            <button
              className="btn btn-icon"
              disabled={busy || !canEdit}
              onClick={() => void run(async () => setSel({ table: selected!.table, row: await moveRow(target(selected!.table), selected!.row, 1) }))}
              title="Вниз"
            >
              ↓
            </button>
            <button className="btn btn-icon bk-del" disabled={busy || !canEdit} onClick={() => setAskDelete(true)} title="Удалить строку">
              🗑
            </button>
          </footer>
        </section>

        <section className="bk-card">
          {rename && (
            <div className="confirm confirm-float" role="alertdialog" aria-label="Обновление ссылок">
              <p>
                «{rename.from}» → «{rename.to}». Обновить ссылки: {rename.hits.length} строк на {new Set(rename.hits.map((h) => h.table)).size} листах?
              </p>
              <div className="row-actions">
                <button className="btn btn-primary" onClick={() => void confirmRename()}>
                  Обновить
                </button>
                <button className="btn" onClick={() => setRename(null)}>
                  Не обновлять
                </button>
              </div>
            </div>
          )}
          {askDelete && selected && (
            <div className="confirm confirm-float" role="alertdialog" aria-label="Подтверждение удаления">
              <p>
                Удалить строку «{head?.title}»?
                {(() => {
                  const k = TABLES[selected.table].columns.find((c) => c.isKey);
                  const hits = k && view ? findReferences(book, selected.table, t(view.v[k.key])).length : 0;
                  return hits ? ` На неё ссылаются ${hits} строк — ссылки останутся без пары.` : "";
                })()}
              </p>
              <div className="row-actions">
                <button
                  className="btn btn-danger"
                  onClick={() => {
                    setAskDelete(false);
                    void run(async () => {
                      await deleteRows(target(selected.table), [selected.row]);
                      setSel(null);
                    });
                  }}
                >
                  Удалить
                </button>
                <button className="btn" onClick={() => setAskDelete(false)}>
                  Отмена
                </button>
              </div>
            </div>
          )}
          {current.id === "ojr" && (
            <OjrCalendar rows={rowsOf("ОЖР3")} picked={selected?.table === "ОЖР3" ? selected.row : null} onPick={(row) => setSel({ table: "ОЖР3", row })} />
          )}
          {selected?.table === "Объект" ? (
            <>
              <header className="bk-card-head">
                <h2>Объект</h2>
                <span className={`acts-badge ${t(book.object.name) ? "acts-ready" : "acts-blocked"}`}>
                  {t(book.object.name) ? "заполнено" : "не заполнено"}
                </span>
                <span className="muted mono bk-pos">{(book.tables["Объект"] ?? []).length} полей · таблица «Объект»</span>
              </header>
              {selData && <ObjectCard port={port} state={state} data={selData} origin={org} />}
            </>
          ) : view && selData ? (
            <>
              <header className="bk-card-head">
                <h2 title={head?.title}>
                  {selected!.table === "Акты"
                    ? `Акт ${head?.title}`
                    : selected!.table === "Схемы"
                      ? `${t(view.v.kind) || "Схема"} № ${t(view.v.number) || "—"}`
                      : head?.title || "Новая строка"}
                </h2>
                {a && a.status !== "ready" && <span className={`acts-badge acts-${a.status}`}>{statusText(a)}</span>}
                {!a && level === "critical" && <span className="acts-badge acts-blocked">пустые важные ячейки</span>}
                <span className="muted mono bk-pos">
                  строка {pos + 1} из {list.length}
                  <button className="btn btn-ghost btn-icon" disabled={pos <= 0} onClick={() => go(-1)} aria-label="Предыдущая строка">
                    ⌃
                  </button>
                  <button className="btn btn-ghost btn-icon" disabled={pos >= list.length - 1} onClick={() => go(1)} aria-label="Следующая строка">
                    ⌄
                  </button>
                </span>
              </header>
              {selected!.table === "Материалы" && <MaterialQuantity book={book} material={view} short={short} />}
              {selected!.table === "Представители" && <RepTimeline book={book} rep={view} />}
              <RowCard
                port={port}
                state={state}
                at={{ data: selData, row: selected!.row }}
                onRename={setRename}
                title={false}
                layout={{ groups: true, origin: org }}
              />
              {selected!.table === "Схемы" && <Point4 state={state} row={view} short={short} />}
            </>
          ) : (
            <p className="notice bk-pad">{total ? "Выберите строку слева." : "На листе пока нет строк — «+ 1» добавит первую."}</p>
          )}
          {error && (
            <p className="error bk-pad" role="alert">
              {error}
            </p>
          )}
          <footer className="bk-card-foot">
            <span className="muted">
              {selected && selected.table !== "Объект"
                ? `Поля карточки — ячейки строки ${selected.row + 1} таблицы «${GROUP[selected.table] ?? selected.table}» в Excel`
                : "Поля карточки — ячейки листа «Реквизиты» в Excel"}
            </span>
            {selected && selected.table !== "Объект" && (
              <button
                className="btn btn-link"
                onClick={() => void inExcel(port.selectCell(selected.table, selected.row, TABLES[selected.table].columns[0].header))}
              >
                Строка в Excel ↗
              </button>
            )}
          </footer>
        </section>

        <aside className="bk-side">
          {current.id === "acts" && view && <ActPreview state={state} act={t(view.v.baseNumber)} marks={rowMarks("Акты", view)} />}
          {current.id === "requisites" && headerAct && (
            <ActPreview
              state={state}
              act={headerAct}
              title="Шапка каждого акта"
              marks={[
                ...(book.tables["Объект"] ?? []).map((r) => t(r.v.value)),
                ...(view && selected?.table !== "Объект" ? rowMarks(selected!.table, view) : []),
              ]}
              note="Синим — значения реквизитов: объект, организации, шифры. Организации подтягиваются из «Организаций»."
            />
          )}
          {selected && view && libKindOf(selected.table) && <LibCard book={book} table={selected.table} row={view.row} />}
          {current.id === "requisites" && <WherePrinted book={book} />}
          {current.id === "schemes" && view && (
            <>
              <ScanCard row={view} title="Скан схемы" port={port} state={state} />
              <SchemesSide book={book} row={view} short={short} onPick={(row) => setSel({ table: "Схемы", row })} />
            </>
          )}
          {current.id === "materials" && (
            <section className="bk-side-card bk-tools">
              <h3>Инструменты раздела</h3>
              <ScanImport port={port} state={state} />
              <SpecExtras port={port} state={state} />
              <SpecMatchTool port={port} state={state} />
            </section>
          )}
          {current.id === "ojr" && (
            <section className="bk-side-card">
              <OjrExtras port={port} state={state} card />
            </section>
          )}
          <section className="bk-side-card">
            <h3>Важные столбцы</h3>
            <p className="muted">Пустая важная ячейка подсвечена и в Excel, и в карточке; пока она пуста, документ не собирается.</p>
            <button
              className="btn"
              onClick={() => setImportant(selected && selected.table !== "Объект" ? selected.table : (groups.find((x) => x !== "Объект") ?? null))}
            >
              ✳ Выбрать важные столбцы
            </button>
            {important && <ImportantDialog port={port} state={state} table={important} onClose={() => setImportant(null)} />}
          </section>
        </aside>
      </div>
    );
  };

  return (
    <div className="bk">
      <header className="bk-head">
        <span className="wn-cap">Книга объекта{current ? ` · лист «${curSheet}»` : ""}</span>
        <span className="bk-head-actions">
          <label className="switch-label">
            <span className="switch">
              <input type="checkbox" checked={needed.on} disabled={busy} onChange={(e) => void run(() => needed.set(e.target.checked))} />
              <span />
            </span>
            Только нужные листы
          </label>
          {current && (
            <button className="btn" onClick={() => setImportant(current.tables.find((x) => x !== "Объект") ?? null)}>
              ✳ Важные столбцы
            </button>
          )}
          <button className="btn" onClick={() => void inExcel(port.activateSheet(curSheet))}>
            Лист в Excel ↗
          </button>
        </span>
      </header>
      <nav className="bk-tabs" role="tablist" aria-label="Разделы книги">
        <button role="tab" aria-selected={tab === "toc"} className={tab === "toc" ? "bk-tab-on" : undefined} onClick={() => setTab("toc")}>
          Оглавление
        </button>
        {TABS.map((x) => {
          const lv = tabLevel(x);
          return (
            <button key={x.id} role="tab" aria-selected={tab === x.id} className={tab === x.id ? "bk-tab-on" : undefined} onClick={() => setTab(x.id)}>
              {x.label}
              {lv && lv !== "ok" && <i className={`bk-dot bk-dot-${lv}`} aria-label={lv === "critical" ? "есть ошибки" : "есть замечания"} />}
            </button>
          );
        })}
      </nav>
      {tab !== "toc" && current?.tables.includes("Схемы") && (
        <div className="row-actions sff-bar">
          <SchemesFromFolder port={port} book={book} onDone={() => state.refresh()} />
        </div>
      )}
      {tab === "toc" ? toc() : editor()}
      {tab === "toc" && error && (
        <p className="error" role="alert">
          {error}
        </p>
      )}
    </div>
  );
}

/** «В библиотеку» для строки в карточке (как «Функционал таблицы» панели). */
