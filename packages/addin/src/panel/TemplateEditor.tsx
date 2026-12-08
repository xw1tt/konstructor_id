// Редактор шаблонов: имя, документы (встроенные и свои), форма каждого документа — встроенная или своя .docx/.xlsx,
// загрузка формы, разметка по заполненному образцу, выгрузка/загрузка шаблона. Шаблоны хранятся на компьютере (сервер).
import { SharedTemplates } from "./SharedTemplates.tsx";
import { DOC_TEXTS } from "@idk/shared/docs/texts";
import { useContext, useState } from "react";
import {
  BUILTIN_SBD,
  BUILTIN_DOC_LABELS,
  SBD_ID,
  docLabel,
  docKey,
  validateTemplate,
  isBuiltinTemplate,
  docOrderOf,
  orderLabel,
  EMPTY_OVERRIDE,
  isEmptyOverride,
  ORDER_SCHEMES,
  type BookTemplateOverride,
  type TemplateDoc,
  type UserTemplate,
} from "@idk/shared/forms/template";
import { FORM_SETS, FORM_SET_LABELS, type FormDoc, type FormSet } from "@idk/shared/templates";
import { PRINT_KINDS, type PrintKind } from "@idk/shared/acts/schemas";
import { isProtoKind } from "@idk/shared/protocols/defs";
import { cellText } from "@idk/shared/workbook/values";
import { apiSend } from "../api.ts";
import { useGuard } from "../server.tsx";
import type { BookState } from "./useBook.ts";
import { TemplateContext, UserTemplateContext } from "./templateContext.ts";
import {
  createTemplate,
  deleteTemplate,
  saveTemplateDocs,
  uploadForm,
  importTemplate,
  applyChange,
  withFormSet,
  withDocForm,
  withReserve,
  withDecimals,
  withBlank,
  withStyle,
} from "./templatesApi.ts";
import { BlankEditor } from "./BlankEditor.tsx";
import { StyleEditor } from "./StyleEditor.tsx";
import { FormUpload } from "./FormUpload.tsx";
import { base64File, FORM_ACCEPT, readFormFile } from "./formFile.ts";
import { kamWordKind, styleKeyFor } from "@idk/shared/docStyle";
import { formStyleKey } from "@idk/shared/forms/template";
import { blankKeyFor } from "@idk/shared/blanks";
import { bundleFor } from "./print.ts";
import { CatalogContext } from "./catalogApi.ts";
import { CatalogPicker } from "./CatalogPicker.tsx";

interface Markup {
  token: string;
  found: number;
  ambiguous: { id: number; text: string; context: string; options: string[]; chosen: string }[];
  doc: number;
  name: string;
}

export function TemplateEditor({ state, onChoose }: { state: BookState; onChoose(id: string): void }) {
  const ctx = useContext(UserTemplateContext);
  const template = useContext(TemplateContext);
  const catalog = useContext(CatalogContext);
  const [picker, setPicker] = useState(false);
  const guard = useGuard();
  const [editId, setEditId] = useState(ctx.template.id);
  const [note, setNote] = useState<{ text: string; error?: boolean } | null>(null);
  const [newName, setNewName] = useState("");
  const [custom, setCustom] = useState({ name: "", code: "" });
  const [markupAct, setMarkupAct] = useState("");
  const [markup, setMarkup] = useState<Markup | null>(null);
  /** Подтверждение необратимого: удаление шаблона (со всеми формами) или документа шаблона. */
  const [confirm, setConfirm] = useState<{ text: string; run(): void } | null>(null);
  const t = ctx.list.find((x) => x.id === editId) ?? BUILTIN_SBD;
  const readOnly = isBuiltinTemplate(t.id);
  const acts = (state.book?.tables["Акты"] ?? []).map((r) => cellText(r.v.baseNumber)).filter(Boolean);
  const fail = (text: string) => setNote({ text, error: true });
  const ok = (text: string) => setNote({ text });

  const save = async (docs: TemplateDoc[], name = t.name, print = t.print, docOrder = t.docOrder) => {
    const next: UserTemplate = { ...t, name, docs, print, ...(docOrder?.length ? { docOrder } : {}) };
    const errors = validateTemplate(next);
    if (errors.length) {
      fail(errors[0]);
      return false;
    }
    const r = await guard(saveTemplateDocs(next), fail);
    if (r) {
      ctx.reload();
      ok("Сохранено");
    }
    return !!r;
  };

  const create = async (from?: string) => {
    const name = newName.trim() || (from ? `${t.name} (копия)` : "Новый шаблон");
    const r = await guard(createTemplate(name, from), fail);
    if (r) {
      setNewName("");
      ctx.reload();
      setEditId(r.id);
      ok(`Шаблон «${r.name}» создан`);
    }
  };

  /** Изменение набора и форм: у встроенного шаблона — копия с изменением (план 14). */
  const change = async (fn: (x: UserTemplate) => UserTemplate) => {
    const r = await guard(applyChange(t, fn), fail);
    if (!r) return;
    ctx.reload();
    if (r.id !== t.id) {
      setEditId(r.id);
      ok(`«${t.name}» не меняется — создана копия «${r.name}» с этой настройкой`);
    } else ok("Сохранено");
  };
  /** Выбор формы документа: «по набору» или конкретный набор. */
  const formSelect = (doc: FormDoc, label: string) => (
    <label className="tpl-field">
      {label}
      <select value={t.print.forms?.[doc] ?? ""} onChange={(e) => void change((x) => withDocForm(x, doc, (e.target.value || null) as FormSet | null))}>
        <option value="">по набору ({FORM_SET_LABELS[t.print.formSet ?? "sbd"]})</option>
        {FORM_SETS.map((s) => (
          <option key={s} value={s}>
            {FORM_SET_LABELS[s]}
          </option>
        ))}
      </select>
    </label>
  );
  const FORM_DOC_OF: Partial<Record<PrintKind, FormDoc>> = { vd: "vd", rim: "rim", kj: "kj" };

  const remove = async () => {
    if (readOnly) return;
    if (
      await guard(
        deleteTemplate(t.id).then(() => true),
        fail,
      )
    ) {
      ctx.reload();
      setEditId(SBD_ID);
      ok("Шаблон удалён");
    }
  };

  /** Названия видов работ документа (по кодам справочника). */
  const workNames = (codes: string[] | undefined) => (codes ?? []).map((c) => catalog?.sections.flatMap((s) => s.works).find((w) => w.code === c)?.name ?? c);
  const patch = (i: number, p: Partial<Extract<TemplateDoc, { kind: "custom" }>>) =>
    void save(t.docs.map((d, k) => (k === i && d.kind === "custom" ? { ...d, ...p } : d)));

  // 0.52.10: состав, порядок и п.4 — одним списком. Встроенный шаблон книги — правки хранятся в книге (без копии),
  // свой шаблон — в самом шаблоне.
  const forBook = ctx.template.id === t.id;
  const viaBook = readOnly && forBook && !!ctx.saveBookOverride;
  const canList = !readOnly || viaBook;
  const o: BookTemplateOverride = ctx.bookOverride ?? EMPTY_OVERRIDE;
  const saveO = (next: BookTemplateOverride, text = "Сохранено в книге") =>
    ctx.saveBookOverride!(isEmptyOverride(next) ? null : next).then(
      () => ok(text),
      (e: Error) => fail(e.message),
    );
  const view = viaBook ? ctx.template : t;
  const order = docOrderOf(view);
  const docOf = (k: string) => view.docs.find((d) => docKey(d) === k);
  const indexOf = (k: string) => t.docs.findIndex((d) => docKey(d) === k);
  const builtinMissing = PRINT_KINDS.filter((k) => !view.docs.some((d) => d.kind === "builtin" && d.doc === k));
  const moveKey = (i: number, dir: -1 | 1) => {
    const j = i + dir;
    if (j < 0 || j >= order.length) return;
    const next = [...order];
    [next[i], next[j]] = [next[j]!, next[i]!];
    if (viaBook) return void saveO({ ...o, order: next });
    const rank = new Map(next.map((k, n) => [k, n]));
    void save(
      [...t.docs].sort((a, b) => (rank.get(docKey(a)) ?? 999) - (rank.get(docKey(b)) ?? 999)),
      t.name,
      t.print,
      next,
    );
  };
  const removeKey = (k: string) => {
    if (!viaBook) return void save(t.docs.filter((d) => docKey(d) !== k));
    if (t.docs.some((d) => docKey(d) === k)) return void saveO({ ...o, off: [...o.off, k] });
    void saveO({ ...o, add: o.add.filter((x) => x !== k) });
  };
  const addBuiltin = (k: PrintKind) => {
    if (!viaBook) return void save([...t.docs, { kind: "builtin", doc: k, form: null }]);
    if (o.off.includes(k)) return void saveO({ ...o, off: o.off.filter((x) => x !== k) });
    void saveO({ ...o, add: [...o.add, k] });
  };
  const setSchemeEach = (each: boolean) => {
    if (!viaBook) return void save(t.docs, t.name, { ...t.print, schemeEach: each });
    void saveO({ ...o, schemeEach: each === (t.print.schemeEach ?? false) ? null : each });
  };
  const setForm = async (i: number, file: File | undefined) => {
    if (!file) return;
    // 0.35: .doc/.xls — сначала перевод в .docx/.xlsx.
    const ready = await guard(
      readFormFile(file).then((x) => (x.converted ? base64File(x.base64, x.name) : file)),
      fail,
    );
    if (!ready) return;
    const f = await guard(uploadForm(t.id, ready), fail);
    if (f) await save(t.docs.map((d, k) => (k === i ? { ...d, form: f } : d)));
  };

  const startMarkup = async (i: number, file: File | undefined) => {
    if (!file || !state.book) return;
    if (!markupAct) {
      fail("Выберите акт, по которому заполнен образец");
      return;
    }
    const d = t.docs[i];
    const { bundle, issues } = bundleFor(state.book, markupAct, state.important, d.kind === "builtin" ? d.doc : null);
    if (!bundle) {
      fail(`Акт «${markupAct}» не готов к печати: ${issues[0]?.message ?? ""}`);
      return;
    }
    const code = d.kind === "custom" ? d.code : undefined;
    const ff = await guard(readFormFile(file), fail);
    if (!ff) return;
    const r = await guard(
      apiSend<Omit<Markup, "doc" | "name">>("POST", `/api/templates/${t.id}/markup`, { bundle, file: ff.base64, name: ff.name, code }),
      fail,
    );
    if (r) setMarkup({ ...r, doc: i, name: ff.name });
  };
  const finishMarkup = async () => {
    if (!markup) return;
    const choices = Object.fromEntries(markup.ambiguous.map((a) => [a.id, a.chosen]));
    const f = await guard(apiSend<TemplateDoc["form"]>("POST", `/api/templates/${t.id}/markup/${markup.token}`, { choices }), fail);
    if (f && (await save(t.docs.map((d, k) => (k === markup.doc ? { ...d, form: f } : d))))) {
      setMarkup(null);
      ok(`Форма по образцу сохранена: меток ${markup.found}. Проверьте её — «Скачать форму».`);
    }
  };

  /** Действия своего документа шаблона (форма, образец), по номеру в шаблоне; у добавленного книгой — нет. */
  const docMenu = (d: TemplateDoc, i: number) =>
    i < 0 || readOnly ? null : (
      <details className="tpl-more">
        <summary className="btn" aria-label={`Ещё для «${docLabel(d)}»`}>
          Форма…
        </summary>
        <div className="tpl-more-menu">
          <label className="btn">
            Загрузить форму
            <input
              type="file"
              accept={FORM_ACCEPT}
              hidden
              onChange={(e) => {
                void setForm(i, e.target.files?.[0]);
                e.target.value = "";
              }}
            />
          </label>
          <label className="btn" title="Заполненный документ заказчика по акту — программа сама расставит метки">
            По образцу
            <input
              type="file"
              accept={FORM_ACCEPT}
              hidden
              onChange={(e) => {
                void startMarkup(i, e.target.files?.[0]);
                e.target.value = "";
              }}
            />
          </label>
          {d.form && (
            <a className="btn" href={`/api/templates/${t.id}/forms/${d.form.file}`} download={d.form.original || undefined}>
              Скачать форму
            </a>
          )}
          {d.kind === "builtin" && isProtoKind(d.doc) && (
            <a
              className="btn"
              href={`/api/forms/sample/${d.doc}`}
              download
              title="Форма с метками — откройте в Word, поправьте и загрузите кнопкой «Загрузить форму»"
            >
              Образец .docx
            </a>
          )}
          {d.form && d.kind === "builtin" && (
            <button className="btn" onClick={() => void save(t.docs.map((x, k) => (k === i ? { ...x, form: null } : x)))}>
              Встроенная форма
            </button>
          )}
        </div>
      </details>
    );

  return (
    <main className="content settings tpl-ed">
      <header className="tpl-head">
        <h2 className="app-title">Шаблоны документов</h2>
        <p className="muted">Шаблоны хранятся на этом компьютере и доступны в любой книге. В книге запоминается выбранный шаблон и её настройки.</p>
      </header>

      <section className="tpl-card" aria-label="Шаблон">
        <h3>Шаблон</h3>
        <div className="tpl-line">
          <select
            className="tpl-select"
            value={t.id}
            onChange={(e) => {
              setEditId(e.target.value);
              setMarkup(null);
              setNote(null);
            }}
            aria-label="Шаблон"
          >
            {ctx.list.map((x) => (
              <option key={x.id} value={x.id}>
                {x.name}
                {x.id === ctx.template.id ? " — книга" : ""}
              </option>
            ))}
          </select>
          <button className={forBook ? "btn" : "btn btn-primary"} onClick={() => onChoose(t.id)} disabled={forBook}>
            {forBook ? "Выбран для книги" : "Выбрать для книги"}
          </button>
          {!readOnly && (
            <>
              <input
                className="tpl-input"
                aria-label="Имя шаблона"
                defaultValue={t.name}
                key={t.id}
                onBlur={(e) => e.target.value.trim() !== t.name && void save(t.docs, e.target.value.trim())}
              />
              <button
                className="btn btn-danger"
                onClick={() =>
                  setConfirm({
                    text: `Удалить шаблон «${t.name}» вместе с его формами? Это не отменить — сначала можно «Выгрузить».`,
                    run: () => void remove(),
                  })
                }
              >
                Удалить
              </button>
            </>
          )}
        </div>
        <div className="tpl-line">
          <input className="tpl-input" placeholder="Имя нового шаблона" value={newName} onChange={(e) => setNewName(e.target.value)} />
          <button className="btn" onClick={() => void create()}>
            Новый
          </button>
          <button className="btn" onClick={() => void create(t.id)}>
            Копия
          </button>
          <span className="tpl-gap" />
          {/* 0.46: выгрузить можно любой шаблон, и встроенный, — файл для других инженеров (у них он загрузится копией). */}
          <a className="btn" href={`/api/templates/${t.id}/export`} download title="Файл .idk-template с формами — передать другому инженеру">
            Выгрузить
          </a>
          <label className="btn">
            Загрузить .idk-template
            <input
              type="file"
              accept=".idk-template"
              hidden
              onChange={async (e) => {
                const f = e.target.files?.[0];
                e.target.value = "";
                if (!f) return;
                const r = await guard(importTemplate(f), fail);
                if (r) {
                  ctx.reload();
                  setEditId(r.id);
                  ok(`Загружен шаблон «${r.name}»`);
                }
              }}
            />
          </label>
        </div>
        {readOnly && (
          <p className="muted tpl-hint">
            «{t.name}» — встроенный: обновляется с программой.{" "}
            {viaBook
              ? "Состав и порядок документов, п.4 и тексты ниже сохраняются в этой книге, копия не нужна. Форма, бланк и оформление документа создадут копию шаблона."
              : forBook
                ? ""
                : "Выберите его для книги, чтобы настроить состав документов этой книги."}
          </p>
        )}
      </section>

      <section className="tpl-card" aria-label="Общие шаблоны">
        <h3>Общие шаблоны</h3>
        <SharedTemplates
          current={t}
          list={ctx.list}
          onInstalled={(r) => {
            ctx.reload();
            setEditId(r.id);
          }}
        />
      </section>

      <section className="tpl-card" aria-label="Набор форм и нумерация">
        <h3>Набор форм и нумерация</h3>
        <div className="tpl-line">
          <label className="tpl-field">
            Набор
            <select aria-label="Набор форм" value={t.print.formSet ?? "sbd"} onChange={(e) => void change((x) => withFormSet(x, e.target.value as FormSet))}>
              {FORM_SETS.map((s) => (
                <option key={s} value={s}>
                  {FORM_SET_LABELS[s]}
                </option>
              ))}
            </select>
          </label>
          {formSelect("registry", "Реестр ИД")}
        </div>
        <p className="muted tpl-hint">«СБД» — номера «акт.АОСР», «акт.РИМ»… «ТИ» — АОСР без суффикса, «акт.РМ», «акт.РП», «акт.ВД», «акт.КЖ», «акт.П».</p>
      </section>

      <section className="tpl-card" aria-label="Документы акта">
        <h3>Документы акта</h3>
        <p className="muted tpl-hint">
          Сверху вниз — порядок в реестре ИД, в собранном комплекте и кнопок в карточке акта. Исполнительные схемы и документы качества тоже двигаются.
          {viaBook && " Изменения — для этой книги."}
        </p>
        {!readOnly && (
          <div className="tpl-line">
            <button
              className="btn"
              aria-expanded={picker}
              onClick={() => setPicker(!picker)}
              disabled={!catalog}
              title={catalog ? undefined : "Справочник не загружен — запустите сервер"}
            >
              Из справочника{picker ? " ▴" : " ▾"}
            </button>
          </div>
        )}
        {picker && catalog && !readOnly && <CatalogPicker catalog={catalog} template={t} onApply={(next) => void save(next.docs)} />}
        <ol className="tpl-docs">
          {order.map((k, n) => {
            const d = docOf(k);
            const i = indexOf(k);
            const arrows = canList && (
              <div className="tpl-move">
                <button className="btn btn-icon" onClick={() => moveKey(n, -1)} disabled={n === 0} aria-label={`${orderLabel(view, k)} — выше`}>
                  ↑
                </button>
                <button className="btn btn-icon" onClick={() => moveKey(n, 1)} disabled={n === order.length - 1} aria-label={`${orderLabel(view, k)} — ниже`}>
                  ↓
                </button>
              </div>
            );
            if (!d)
              return (
                <li key={k} className="tpl-doc tpl-doc-pseudo">
                  {arrows}
                  <div className="tpl-doc-main">
                    <div className="tpl-doc-title">
                      <b>{orderLabel(view, k)}</b>
                      <span className="tpl-tag">{k === ORDER_SCHEMES ? "строки «Схемы» акта" : "паспорта и сертификаты материалов акта"}</span>
                    </div>
                  </div>
                </li>
              );
            const blankKey = d.kind === "builtin" && !d.form ? blankKeyFor(d.doc, t.print) : null;
            const styleKey = d.kind === "builtin" && !d.form ? styleKeyFor(d.doc, t.print) : null;
            return (
              <li key={k} className="tpl-doc">
                {arrows}
                <div className="tpl-doc-main">
                  <div className="tpl-doc-title">
                    <b>{docLabel(d)}</b>
                    <span className="tpl-tag">
                      {d.kind === "custom" && d.scan
                        ? "скан"
                        : `форма: ${d.form ? `своя (${d.form.original || d.form.type})` : d.kind === "builtin" ? "встроенная" : "не загружена"}`}
                    </span>
                    {d.kind === "custom" && <span className="tpl-tag">код {d.code}</span>}
                    {d.kind === "custom" && <span className="tpl-tag">{d.scope === "kit" ? "на комплект" : "на акт"}</span>}
                    {i < 0 && <span className="tpl-tag tpl-tag-book">добавлен в книге</span>}
                  </div>
                  {(d.works?.length ?? 0) > 0 && <div className="muted tpl-doc-works">Виды работ: {workNames(d.works).join("; ")}</div>}
                  <div className="tpl-opts">
                    {d.kind === "custom" && !readOnly && (
                      <>
                        <label className="tpl-field">
                          <input type="checkbox" checked={!!d.scan} onChange={(e) => patch(i, { scan: e.target.checked })} /> скан (без формы)
                        </label>
                        <select
                          aria-label="На акт или на комплект"
                          value={d.scope ?? "act"}
                          onChange={(e) => patch(i, { scope: e.target.value as "act" | "kit" })}
                        >
                          <option value="act">на акт</option>
                          <option value="kit">на комплект</option>
                        </select>
                      </>
                    )}
                    {d.kind === "builtin" && FORM_DOC_OF[d.doc] && !d.form && formSelect(FORM_DOC_OF[d.doc]!, "Форма")}
                    {d.kind === "builtin" && d.doc === "kj" && !d.form && (t.print.forms?.kj ?? t.print.formSet) === "ti" && (
                      <label className="tpl-field">
                        Запас, %
                        <input
                          type="number"
                          min={0}
                          max={100}
                          step={0.5}
                          className="tpl-num"
                          defaultValue={t.print.kjReserve ?? 2}
                          key={`${t.id}-res`}
                          onBlur={(e) => {
                            const v = Number(e.target.value);
                            if (Number.isFinite(v) && v !== (t.print.kjReserve ?? 2)) void change((x) => withReserve(x, v));
                          }}
                        />
                      </label>
                    )}
                    {d.kind === "builtin" && d.doc === "kj" && !d.form && (t.print.forms?.kj ?? t.print.formSet) !== "sbd" && (
                      <label className="tpl-field" title="Итоги и строки «в т.ч. <марка>»; длины кабелей в строках — как в книге">
                        Знаков в итогах
                        <select
                          value={t.print.kjDecimals ?? ""}
                          onChange={(e) => void change((x) => withDecimals(x, e.target.value === "" ? null : Number(e.target.value)))}
                        >
                          <option value="">как посчитано</option>
                          <option value="0">0 — целые</option>
                          <option value="1">1 — 0,0</option>
                          <option value="2">2 — 0,00</option>
                          <option value="3">3 — 0,000</option>
                        </select>
                      </label>
                    )}
                    {d.kind === "builtin" && d.doc === "aosr" && (
                      <div className="tpl-seg" role="radiogroup" aria-label="П.4: «Исполнительная схема» перед номером схемы">
                        <span className="tpl-seg-label">П.4 «Исполнительная схема»</span>
                        {[
                          { each: false, label: "перед первой", note: "Как в образце СБД: «Исполнительная схема №1. …; №2. …»" },
                          { each: true, label: "перед каждой", note: "«Исполнительная схема №1. …; Исполнительная схема №2. …»" },
                        ].map((x) => (
                          <label key={String(x.each)} className={(view.print?.schemeEach ?? false) === x.each ? "tpl-seg-on" : undefined} title={x.note}>
                            <input
                              type="radio"
                              name={`schemeEach-${t.id}`}
                              checked={(view.print?.schemeEach ?? false) === x.each}
                              disabled={!canList}
                              onChange={() => setSchemeEach(x.each)}
                            />
                            {x.label}
                          </label>
                        ))}
                      </div>
                    )}
                  </div>
                  <div className="tpl-actions">
                    {blankKey && (
                      <BlankEditor
                        blankKey={blankKey}
                        value={t.print.blanks?.[blankKey] ?? null}
                        onChange={(v) => void change((x) => withBlank(x, blankKey, v))}
                      />
                    )}
                    {d.kind === "builtin" && styleKey && (
                      <StyleEditor
                        styleKey={styleKey}
                        doc={d.doc}
                        value={t.print.styles?.[styleKey] ?? null}
                        state={state}
                        template={template}
                        options={t.print}
                        mode={kamWordKind(d.doc, t.print) ? "word" : "html"}
                        label={kamWordKind(d.doc, t.print) ? `${BUILTIN_DOC_LABELS[d.doc]} («Камчатка», Word)` : undefined}
                        onSave={(v) => change((x) => withStyle(x, styleKey, v))}
                      />
                    )}
                    {d.form &&
                      (() => {
                        // 0.50: своя форма Word/Excel — шрифт, размер, значения, поля и ориентация поверх файла формы.
                        const key = formStyleKey(d);
                        return (
                          <StyleEditor
                            styleKey={key}
                            doc={d.kind === "builtin" ? d.doc : null}
                            value={t.print.styles?.[key] ?? null}
                            state={state}
                            template={template}
                            options={t.print}
                            mode={d.form.type === "docx" ? "word" : "excel"}
                            form={{ templateId: t.id, key: d.kind === "builtin" ? d.doc : d.code }}
                            onSave={(v) => change((x) => withStyle(x, key, v))}
                          />
                        );
                      })()}
                    {docMenu(d, i)}
                    {canList && (
                      <button
                        className="btn btn-link tpl-remove"
                        onClick={() =>
                          setConfirm({
                            text: `Убрать «${docLabel(d)}»${viaBook ? " из документов этой книги" : ` из шаблона${d.form ? " вместе с его формой" : ""}`}?`,
                            run: () => removeKey(k),
                          })
                        }
                      >
                        Убрать
                      </button>
                    )}
                  </div>
                </div>
              </li>
            );
          })}
        </ol>
        {canList && builtinMissing.length > 0 && (
          <div className="tpl-add">
            <span className="muted">Добавить:</span>
            {builtinMissing.map((k: PrintKind) => (
              <button key={k} className="chip" onClick={() => addBuiltin(k)} title={BUILTIN_DOC_LABELS[k]}>
                + {BUILTIN_DOC_LABELS[k]}
              </button>
            ))}
          </div>
        )}
        {viaBook && !isEmptyOverride({ ...o, texts: {} }) && (
          <button className="btn btn-link" onClick={() => void saveO({ ...EMPTY_OVERRIDE, texts: o.texts }, "Документы — как в шаблоне")}>
            Документы как в шаблоне «{t.name}»
          </button>
        )}
        {!readOnly && (
          <div className="tpl-line tpl-custom">
            <input
              className="tpl-input"
              placeholder="Свой документ: название"
              value={custom.name}
              onChange={(e) => setCustom({ ...custom, name: e.target.value })}
            />
            <input
              className="tpl-input tpl-input-s"
              placeholder="Код (АГИ)"
              value={custom.code}
              onChange={(e) => setCustom({ ...custom, code: e.target.value })}
            />
            <button
              className="btn"
              onClick={async () => {
                if (await save([...t.docs, { kind: "custom", code: custom.code.trim(), name: custom.name.trim(), form: null }]))
                  setCustom({ name: "", code: "" });
              }}
            >
              Добавить свой документ
            </button>
            <label className="tpl-field">
              Образец заполнен по акту
              <select value={markupAct} onChange={(e) => setMarkupAct(e.target.value)}>
                <option value="">— выберите акт —</option>
                {acts.map((a) => (
                  <option key={a} value={a}>
                    {a}
                  </option>
                ))}
              </select>
            </label>
          </div>
        )}
      </section>

      {forBook && ctx.saveBookOverride && (
        <TextsEditor
          set={view.print.formSet ?? "sbd"}
          template={t.print.texts ?? {}}
          texts={o.texts}
          onSave={(texts) => void saveO({ ...o, texts }, "Текст сохранён в книге")}
        />
      )}

      <section className="tpl-card" aria-label="Формы заказчика">
        <FormUpload
          t={t}
          state={state}
          onTemplate={(id) => {
            ctx.reload();
            setEditId(id);
          }}
          onDone={(text, error) => setNote({ text, error })}
        />
      </section>

      {markup && (
        <div className="confirm" role="alertdialog" aria-label="Разметка по образцу">
          <p>
            «{markup.name}»: меток {markup.found}, неоднозначных мест {markup.ambiguous.length}.
          </p>
          {markup.ambiguous.map((a) => (
            <label key={a.id} className="setting-option">
              <span className="muted">…{a.context}…</span>
              <select
                value={a.chosen}
                onChange={(e) => setMarkup({ ...markup, ambiguous: markup.ambiguous.map((x) => (x.id === a.id ? { ...x, chosen: e.target.value } : x)) })}
              >
                {a.options.map((x) => (
                  <option key={x} value={x}>{`{${x}}`}</option>
                ))}
              </select>
            </label>
          ))}
          <div className="row-actions">
            <button className="btn btn-primary" onClick={() => void finishMarkup()}>
              Сохранить форму
            </button>
            <a className="btn" href={`/api/templates/${t.id}/markup/${markup.token}`} download>
              Скачать для проверки
            </a>
            <button className="btn" onClick={() => setMarkup(null)}>
              Отмена
            </button>
          </div>
        </div>
      )}
      {confirm && (
        // 0.35.1: редактор стал длинным — подтверждение показывается вверху панели, а не в самом низу.
        <div className="confirm confirm-float" role="alertdialog" aria-label="Подтверждение">
          <p>{confirm.text}</p>
          <div className="row-actions">
            <button
              className="btn btn-danger"
              onClick={() => {
                confirm.run();
                setConfirm(null);
              }}
            >
              Да
            </button>
            <button className="btn" onClick={() => setConfirm(null)}>
              Отмена
            </button>
          </div>
        </div>
      )}
      {note && (
        <p className={note.error ? "error tpl-note" : "notice tpl-note"} role="status">
          {note.text}
        </p>
      )}
    </main>
  );
}

/**
 * 0.52.10: «Тексты документов» — постоянные тексты (п.3 и п.4 АОСР ссылкой на реестры, наименование ВД) для этой книги.
 * Пусто — текст шаблона или по умолчанию набора форм.
 */
function TextsEditor({
  set,
  template,
  texts,
  onSave,
}: {
  set: FormSet;
  template: Record<string, string>;
  texts: Record<string, string>;
  onSave(texts: Record<string, string>): void;
}) {
  return (
    <section className="tpl-card" aria-label="Тексты документов">
      <h3>Тексты документов</h3>
      <p className="muted tpl-hint">
        Постоянные тексты для этой книги. Пусто — по умолчанию набора форм. Подстановки в фигурных скобках программа заменит номерами документов акта. Их можно
        поменять и в «Помощнике»: «в п.3 пиши “…”».
      </p>
      <div className="tpl-texts">
        {DOC_TEXTS.map((d) => {
          const own = texts[d.key] ?? "";
          const base = template[d.key]?.trim() || d.def(set);
          return (
            <label key={d.key} className="tpl-text">
              <span className="tpl-text-label">{d.label}</span>
              <textarea
                key={`${d.key}:${own}`}
                rows={2}
                defaultValue={own}
                placeholder={base}
                onBlur={(e) => {
                  const v = e.target.value.trim();
                  if (v === own.trim()) return;
                  const next = { ...texts };
                  if (v && v !== base) next[d.key] = v;
                  else delete next[d.key];
                  onSave(next);
                }}
              />
              <span className="muted tpl-text-foot">
                {d.vars.length > 0 && <>Подстановки: {d.vars.join(", ")}. </>}
                {own ? "Свой текст книги — очистите поле, чтобы вернуть текст по умолчанию." : "Сейчас — по умолчанию (серым в поле)."}
              </span>
            </label>
          );
        })}
      </div>
    </section>
  );
}
