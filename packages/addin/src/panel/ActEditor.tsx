// 0.52.7: правка акта на экране «Акты» — один раздел вместо двух (раньше поля акта правились на вкладке «Акты» «Книги»).
// Вкладки: поля акта карточкой рядом с «Так акт будет напечатан», материалы, схемы, ВОР и кабельный журнал акта таблицами.
import { useContext, useEffect, useState } from "react";
import { TABLES, column, type TableName } from "@idk/shared/workbook/schema";
import type { TableData } from "@idk/shared/workbook/store";
import { tableRows } from "@idk/shared/workbook/store";
import { deleteRowIfSame } from "@idk/shared/workbook/rowOps";
import { renameKey } from "@idk/shared/workbook/refs";
import { cellText } from "@idk/shared/workbook/values";
import type { BookPort } from "../book/bookPort.ts";
import type { BookState } from "./useBook.ts";
import { RowCard, type PendingRename } from "./card/RowCard.tsx";
import { TableGrid } from "./grid/TableGrid.tsx";
import { KjSummary } from "./extras/KjSummary.tsx";
import { ActPreview, rowMarks } from "./BookScreen.tsx";
import { PrintOptionsContext } from "./templateContext.ts";

/** Столбцы кабельного журнала по набору форм (как в «Книге»). */
const KJ_COLS: Record<string, string[]> = {
  kam: ["group", "designation", "zku", "cabinet", "panel", "port", "outlet", "cableMark", "projectLength", "cableLength"],
  ti: ["group", "designation", "from", "to", "cableMark", "projectLength", "cableLength", "tray", "smoothPipe", "corrugatedPipe"],
  sbd: ["group", "designation", "from", "to", "direction", "cableMark", "cableLength", "pipeMark", "pipeLength", "note"],
};

export type ActEditTab = "fields" | "МатериалыАктов" | "Схемы" | "ВОР" | "КабельныйЖурнал";

const TAB_LABEL: Record<ActEditTab, string> = {
  fields: "Поля акта",
  МатериалыАктов: "Материалы",
  Схемы: "Схемы",
  ВОР: "ВОР",
  КабельныйЖурнал: "Кабельный журнал",
};

export function ActEditor({
  port,
  state,
  act,
  tab,
  onTab,
  onClose,
  flash,
  onRowsAdded,
}: {
  port: BookPort;
  state: BookState;
  act: string;
  tab: ActEditTab;
  onTab: (t: ActEditTab) => void;
  onClose: () => void;
  /** Подсветить поле карточки (переход к месту исправления). */
  flash?: { column: string; n: number } | null;
  onRowsAdded?: (t: TableName, first: number, n: number) => Promise<void>;
}) {
  const book = state.book!;
  const set = useContext(PrintOptionsContext).formSet;
  const [data, setData] = useState<TableData | null>(null);
  const [rename, setRename] = useState<PendingRename | null>(null);
  const [askDelete, setAskDelete] = useState(false);
  const [error, setError] = useState("");

  // «Акты» — с гиперссылками и порядком столбцов листа (как в «Книге»).
  useEffect(() => {
    let alive = true;
    void port
      .read("Акты")
      .then((d) => alive && setData(d))
      .catch((e: Error) => alive && setError(e.message));
    return () => {
      alive = false;
    };
  }, [port, book]);
  useEffect(() => {
    setAskDelete(false);
    setError("");
  }, [act]);

  // Подсветить поле с ошибкой (после отрисовки карточки).
  useEffect(() => {
    if (!flash || tab !== "fields") return;
    const timer = setTimeout(() => {
      const fields = [...document.querySelectorAll<HTMLElement>(".ae-card .field")];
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
  }, [flash?.n, tab, data]);

  const actRow = (book.tables["Акты"] ?? []).find((r) => cellText(r.v.baseNumber) === act);
  const ofAct = (t: TableName) => (book.tables[t] ?? []).filter((r) => cellText(r.v.act) === act);
  const tabs: ActEditTab[] = ["fields", "МатериалыАктов", "Схемы", "ВОР", "КабельныйЖурнал"];

  const confirmRename = async () => {
    if (!rename) return;
    const r = await renameKey(port, book, rename.table, rename.from, rename.to);
    setRename(null);
    setError(r.ok ? "" : r.message);
    state.refresh();
  };
  const remove = async () => {
    if (!actRow) return;
    setAskDelete(false);
    try {
      // 0.52.14: перед удалением строка перечитывается — книга могла измениться, и по старому номеру удалился бы другой акт.
      const at = TABLES["Акты"].columns.indexOf(column("Акты", "baseNumber"));
      const ok = await deleteRowIfSame(tableRows(port, "Акты"), actRow.row, (d) => cellText(d.values[at] ?? null) === act);
      state.refresh();
      if (!ok) {
        setError(`Книга изменилась: акт «${act}» сдвинулся или переименован — ничего не удалено. Откройте акт заново и повторите.`);
        return;
      }
      onClose();
    } catch (e) {
      setError((e as Error).message);
    }
  };

  const grid = (table: Exclude<ActEditTab, "fields">) => {
    const rows = ofAct(table);
    const actCol = column(table, "act");
    const cols = TABLES[table].columns.filter((c) => c !== actCol && (c.type !== "file" || !c.service) && (table !== "КабельныйЖурнал" || !c.service));
    const last = rows[rows.length - 1];
    return (
      <>
        <TableGrid
          key={`${table}:${act}`}
          port={port}
          state={state}
          table={table}
          rows={rows}
          columns={cols}
          storageKey={table === "КабельныйЖурнал" ? `act.kj.${set}` : `act.${table}`}
          {...(table === "КабельныйЖурнал" ? { defaultVisible: KJ_COLS[set] ?? KJ_COLS.sbd } : {})}
          newRow={() => ({
            [actCol.header]: act,
            ...(table === "КабельныйЖурнал" && last && cellText(last.v.group) ? { [column(table, "group").header]: cellText(last.v.group) } : {}),
          })}
          onRowsAdded={onRowsAdded}
        />
        {table === "КабельныйЖурнал" && <KjSummary book={book} act={act} />}
      </>
    );
  };

  return (
    <section className="ae" aria-label={`Правка акта ${act}`}>
      <header className="ae-head">
        <button className="btn btn-ghost" onClick={onClose} title="К карточке акта: документы, замечания, печать">
          ← Акт
        </button>
        <nav className="ae-tabs" role="tablist" aria-label="Что править">
          {tabs.map((x) => (
            <button key={x} role="tab" aria-selected={tab === x} className={tab === x ? "chip chip-active" : "chip"} onClick={() => onTab(x)}>
              {TAB_LABEL[x]}
              {x !== "fields" && <span className="mono muted"> {ofAct(x).length || ""}</span>}
            </button>
          ))}
        </nav>
      </header>
      {error && (
        <p className="error" role="alert">
          {error}
        </p>
      )}
      {tab === "fields" ? (
        actRow && data ? (
          <div className="ae-fields">
            <div className="ae-card bk-card">
              {rename && (
                <div className="confirm" role="alertdialog" aria-label="Обновление ссылок">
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
              <RowCard port={port} state={state} at={{ data, row: actRow.row }} onRename={setRename} title={false} layout={{ groups: true, origin: null }} />
              <footer className="ae-foot">
                {askDelete ? (
                  <span className="confirm" role="alertdialog" aria-label="Удаление акта">
                    Удалить строку акта «{act}» из «Базы актов»? Материалы, схемы и кабели акта останутся на своих листах.{" "}
                    <button className="btn btn-danger" onClick={() => void remove()}>
                      Удалить
                    </button>{" "}
                    <button className="btn" onClick={() => setAskDelete(false)}>
                      Отмена
                    </button>
                  </span>
                ) : (
                  <button className="btn btn-link" onClick={() => setAskDelete(true)}>
                    Удалить акт…
                  </button>
                )}
              </footer>
            </div>
            <aside className="ae-preview">
              <ActPreview state={state} act={act} marks={rowMarks("Акты", actRow)} />
            </aside>
          </div>
        ) : (
          <p className="notice">{actRow ? "Читаю акт…" : `Акта «${act}» нет в «Базе актов».`}</p>
        )
      ) : (
        grid(tab)
      )}
    </section>
  );
}
