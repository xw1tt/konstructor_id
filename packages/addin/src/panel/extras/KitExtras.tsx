// Дополнение карточки комплекта (строки «Комплектов», «Актов комплектов», «Реестра ИД»):
// реестр из актов (0.32 — сверяется сам при сборке), переходы к строкам комплекта, сборка комплекта в один PDF.
import { inExcel } from "../excelFront.ts";
import { useContext, useEffect, useState } from "react";
import { useRelink, RelinkNote } from "../relinkScans.tsx";
import type { Issue } from "@idk/shared/workbook/bundle";
import { cellText } from "@idk/shared/workbook/values";
import { kitActs, missingRegistryDocs, syncRegistry } from "@idk/shared/kit/registry";
import { readBook, type Book } from "@idk/shared/workbook/records";
import type { BookPort } from "../../book/bookPort.ts";
import { useGuard } from "../../server.tsx";
import type { BookState } from "../useBook.ts";
import { TemplateContext, PrintOptionsContext, UserTemplateContext } from "../templateContext.ts";
import { sheetIssueLines, printAct, printForm, openPreview, type IssueLine } from "../print.ts";
import { templateButtons, type TemplateButton } from "../templatesApi.ts";
import type { PrintKind } from "@idk/shared/acts/schemas";
import { assembleKit, assembleCommonRegistry, kitIssueLines, kitRegistryCount, previewUrl } from "../kit.ts";
import { IssueList } from "./IssueList.tsx";
import { PreDelivery } from "./PreDelivery.tsx";
import { kitShortage, type Status } from "@idk/shared/catalog/need";
import { CatalogContext, shortageText, statusText } from "../catalogApi.ts";

/** 0.41: действия комплекта (сверка реестра, сборка, общий реестр, документы «на комплект») — для панели и окна. */
export function useKit(port: BookPort, state: BookState, kit: string) {
  const guard = useGuard();
  const template = useContext(TemplateContext);
  const tplState = useContext(UserTemplateContext);
  const tpl = tplState.template;
  const options = useContext(PrintOptionsContext);
  const catalog = useContext(CatalogContext);
  const [busy, setBusy] = useState<string | null>(null);
  const [checked, setChecked] = useState(0);
  /** 0.44: точные листы комплекта после сборки или «Посчитать листы» (по строкам реестра). */
  const [layout, setLayout] = useState<{ kit: string; front: number; docs: number[] } | null>(null);
  const [lines, setLines] = useState<IssueLine[]>([]);
  const [note, setNote] = useState<{ text: string; error?: boolean } | null>(null);
  useEffect(() => {
    setLines([]);
    setNote(null);
  }, [kit]);
  const count = state.book && kit ? kitRegistryCount(state.book, kit) : 0;
  // Сводка «не хватает документов» — предупреждение, сборку не блокирует.
  const shortage: { act: string | null; label: string; status: Status }[] = catalog && state.book && kit ? kitShortage(tpl, catalog, state.book, kit) : [];

  const showIssues = async (issues: Issue[]) => {
    setLines(await sheetIssueLines(port, issues));
  };

  /** 0.32: реестр комплекта сверяется с актами сам; перестраивается, только если документы изменились
   *  (ручные «Листов», «Экз.» и сканы — на те же документы). Возвращает книгу после сверки. */
  const sync = async (k: string, book: Book): Promise<{ book: Book; text: string; issues: Issue[] }> => {
    if (!tplState.ready) return { book, text: "", issues: [] };
    // В отфильтрованной таблице вставка задела бы скрытые строки других комплектов.
    if (await port.isFiltered("РеестрИД")) await port.clearFilters("РеестрИД");
    const r = await syncRegistry(port, book, k, tpl);
    // 0.46.2: в реестр идут только документы шаблона книги — о недостающих АОСР, РИМ, РП, ВД говорим прямо.
    const missing = missingRegistryDocs(tpl);
    const warn = missing.length
      ? ` В шаблоне книги «${tpl.name}» нет ${missing.join(", ")} — в реестр они не попадают. Выберите для книги шаблон с ними («Шаблоны» → «Выбрать для книги», например «Камчатка») или добавьте их в свой шаблон.`
      : "";
    if (!r.changed && r.linked) return { book: await readBook(port), text: `В реестр комплекта ${k} перенесены сканы: ${r.linked}.${warn}`, issues: [] };
    if (!r.changed) return { book, text: warn.trim(), issues: r.issues };
    const parts = [r.added && `добавлено ${r.added}`, r.removed && `убрано ${r.removed}`].filter(Boolean).join(", ");
    return { book: await readBook(port), text: `Реестр комплекта ${k} обновлён из актов${parts ? ` (${parts})` : ""}.${warn}`, issues: [] };
  };

  const fill = async () => {
    if (!tplState.ready) {
      setNote({ text: "Шаблоны ещё не загружены с сервера — попробуйте через несколько секунд.", error: true });
      return;
    }
    setBusy("fill");
    setLines([]);
    setNote(null);
    try {
      // 0.50.3: книга читается заново — в state.book могут быть ещё не все последние правки.
      const r = await sync(kit, await readBook(port));
      if (r.issues.length) await showIssues(r.issues);
      else setNote({ text: r.text || `Реестр комплекта ${kit} уже совпадает с актами: строк ${kitRegistryCount(state.book!, kit)}.` });
      if (r.text) state.refresh();
    } catch (e) {
      setNote({ text: (e as Error).message, error: true });
    } finally {
      setBusy(null);
    }
  };

  // Протоколы и акты плана 13 «на комплект»: печать по шапке комплекта в «Протоколах».
  const print = async (b: TemplateButton) => {
    setBusy(b.key);
    setLines([]);
    setNote(null);
    const where = { kit };
    if (b.form) {
      const r = await guard(printForm(state.book!, "", state.important, tpl.id, b.key, b.doc, where, options), (m) => setNote({ text: m, error: true }));
      if (r?.issues.length) await showIssues(r.issues);
      if (r?.job?.warnings.length) setNote({ text: `${r.job.name}: ${r.job.warnings.join(". ")}`, error: true });
    } else {
      const issues = await guard(printAct(state.book!, "", state.important, b.doc as PrintKind, template, options, where), (m) =>
        setNote({ text: m, error: true }),
      );
      if (issues?.length) await showIssues(issues);
    }
    setBusy(null);
  };
  const kitButtons = templateButtons(tpl, "kit");

  const build = async (measureOnly = false) => {
    setBusy(measureOnly ? "measure" : "build");
    if (!measureOnly) setChecked((n) => n + 1);
    setLines([]);
    setNote(null);
    let synced: Awaited<ReturnType<typeof sync>>;
    try {
      synced = await sync(kit, await readBook(port));
    } catch (e) {
      setNote({ text: (e as Error).message, error: true });
      setBusy(null);
      return;
    }
    if (synced.text) state.refresh();
    const r = await guard(assembleKit(synced.book, kit, state.important, template, options, tpl), (m) => setNote({ text: m, error: true }));
    if (r?.kind === "issues") await showIssues(r.issues);
    if (r?.kind === "files") setLines(kitIssueLines(r.issues, await port.tableSheetOffset("РеестрИД").catch(() => undefined)));
    if (r?.kind === "ok") {
      if (r.layout) setLayout({ kit, ...r.layout });
      if (measureOnly) setNote({ text: `${synced.text ? synced.text + " " : ""}Листы посчитаны по документам: всего ${r.pages}.` });
      else {
        setNote({ text: `${synced.text ? synced.text + " " : ""}Комплект собран: ${r.name}, страниц ${r.pages}.` });
        openPreview(previewUrl(`/api/kit-jobs/${r.id}`, location.origin));
      }
    }
    setBusy(null);
  };

  // Общий реестр ИД: все комплекты книги одним реестром (после подписания всей ИД).
  const common = async () => {
    setBusy("common");
    setLines([]);
    setNote(null);
    let book: Book;
    let updated = 0;
    try {
      book = await readBook(port);
      // Реестр собирается сам — сверяются все комплекты книги, в том числе ещё без строк реестра.
      for (const k of new Set((book.tables["Комплекты"] ?? []).map((r) => cellText(r.v.number)).filter(Boolean))) {
        const x = await sync(k, book);
        if (x.text) updated++;
        book = x.book;
      }
    } catch (e) {
      setNote({ text: (e as Error).message, error: true });
      setBusy(null);
      return;
    }
    if (updated) state.refresh();
    const r = await guard(assembleCommonRegistry(book, state.important, template, options, tpl), (m) => setNote({ text: m, error: true }));
    if (r?.kind === "empty") setNote({ text: "Ни у одного комплекта нет строк в «Реестре ИД» — добавьте акты в «Акты комплектов».", error: true });
    if (r?.kind === "issues") await showIssues(r.issues);
    if (r?.kind === "ok") {
      setNote({
        text:
          (updated ? `Реестры комплектов обновлены из актов: ${updated}. ` : "") +
          `Общий реестр: комплектов ${r.kits}, документов ${r.docs}, листов ${r.sheets}.` +
          (r.warnings.length ? ` Листы не посчитаны (взяты из графы «Листов» или пусто): ${r.warnings.join("; ")}` : ""),
        error: r.warnings.length > 0,
      });
      openPreview(previewUrl(`/api/common-registry-jobs/${r.id}`, location.origin));
    }
    setBusy(null);
  };
  const allKits = [...new Set((state.book?.tables["Комплекты"] ?? []).map((r) => cellText(r.v.number)).filter(Boolean))];

  const check = () => setChecked((n) => n + 1);
  const measure = () => build(true);
  return {
    busy,
    checked,
    lines,
    note,
    count,
    shortage,
    kitButtons,
    fill,
    build: () => build(false),
    common,
    print,
    allKits,
    check,
    measure,
    layout: layout?.kit === kit ? layout : null,
  };
}

export function KitExtras({ port, state, kit }: { port: BookPort; state: BookState; kit: string }) {
  const { busy, checked, lines, note, count, shortage, kitButtons, fill, build, common, print, allKits } = useKit(port, state, kit);
  const relink = useRelink(port, state, () => fill());
  if (!kit || !state.book) return null;
  return (
    <div className="extras">
      <h3 className="tools-title">Комплект {kit}</h3>
      <div className="row-actions">
        <button className="btn" onClick={() => void inExcel(port.filterBy("АктыКомплектов", "Комплект", kit))}>
          Акты комплекта
        </button>
        <button className="btn" onClick={() => void inExcel(port.filterBy("РеестрИД", "Комплект", kit))}>
          Реестр: {count}
        </button>
      </div>
      <div className="row-actions">
        <button className="btn" disabled={busy !== null} onClick={() => void fill()} title="Реестр собирается из актов сам — при сборке комплекта">
          {busy === "fill" ? "Сверяю…" : "Обновить из актов"}
        </button>
        <button
          className="btn"
          disabled={busy !== null || relink.busy}
          onClick={() => void relink.run()}
          title="Книга с другого компьютера: найти сканы на этом компьютере (в «Папке сканов» с подпапками) и переписать ссылки"
        >
          {relink.busy ? "Ищу сканы…" : "Привязать сканы"}
        </button>
        <button
          className="btn btn-primary"
          disabled={busy !== null}
          onClick={() => void build()}
          title="Реестр сверяется с актами, проверка перед сдачей, документы актов и реестр — одним PDF"
        >
          {busy === "build" ? "Собираю…" : "Сдать: собрать комплект"}
        </button>
      </div>
      <RelinkNote port={port} relink={relink} />
      <div className="row-actions">
        <button
          className="btn"
          disabled={busy !== null || !allKits.length}
          onClick={() => void common()}
          title="Все комплекты книги одним реестром: документы подряд по комплектам, сквозная нумерация, PDF и Excel"
        >
          {busy === "common" ? "Собираю общий реестр…" : `Общий реестр (комплектов: ${allKits.length})`}
        </button>
      </div>
      {kitButtons.length > 0 && (
        <>
          <h3 className="tools-title">Документы комплекта</h3>
          <div className="row-actions" aria-label="Печать документов комплекта">
            {kitButtons.map((b) => (
              <button key={b.key} className="btn" disabled={busy !== null} onClick={() => void print(b)} title={b.form ? "По своей форме шаблона" : undefined}>
                {busy === b.key ? "Готовлю…" : b.label}
                {b.form ? " ✎" : ""}
              </button>
            ))}
          </div>
        </>
      )}
      {shortage.length > 0 && (
        <div className="warn" role="status" style={{ display: "block", padding: "6px 8px" }}>
          <b>{shortageText(shortage.length)}</b> — сборку это не блокирует.
          <ul className="list">
            {shortage.map((s, i) => (
              <li key={i}>
                {s.act ? (
                  <button className="btn btn-link" onClick={() => void inExcel(port.filterBy("РеестрИД", "Акт", s.act!))}>
                    акт {s.act}
                  </button>
                ) : (
                  <span>комплект</span>
                )}
                <span>{statusText(s.status, s.label)}</span>
              </li>
            ))}
          </ul>
        </div>
      )}
      <PreDelivery port={port} state={state} acts={kitActs(state.book!, kit).acts} what="комплект" trigger={checked} />
      {busy === "build" && <p className="notice">Печатаю документы и склеиваю комплект — это может занять минуту.</p>}
      <IssueList port={port} lines={lines} title="Перед сборкой исправьте:" />
      {note && (
        <p className={note.error ? "error" : "notice"} role="status">
          {note.text}
        </p>
      )}
    </div>
  );
}
