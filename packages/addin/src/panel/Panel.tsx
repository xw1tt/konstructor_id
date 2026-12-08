// Панель «Конструктор ИД»: разделы (листы книги), «Функционал листа», «Функционал таблицы», карточка строки.
import { inExcel } from "./excelFront.ts";
import {
  applyBookOverride,
  parseBookOverride,
  BOOK_TEMPLATE_SETTING,
  EMPTY_OVERRIDE,
  isEmptyOverride,
  type BookTemplateOverride,
} from "@idk/shared/forms/template";
import { docIssues } from "./docCheck.ts";
import { CellNavContext, type CellTarget } from "./cellNav.ts";
import { useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { cellText } from "@idk/shared/workbook/values";
import { SectionIcon } from "./icons.tsx";
import { catalogKit, catalogApi, FormKit, templateKit } from "./kits.ts";
import { FormAttach } from "./FormAttach.tsx";
import { NEEDED_SHEETS_SETTING, neededSheetsOn, sheetPlan } from "@idk/shared/workbook/sheets";
import { loadTemplate, saveTemplate, DEFAULT_TEMPLATE, PrintOptions, type TemplateCode } from "@idk/shared/templates";
import { TABLE_NAMES, type TableName } from "@idk/shared/workbook/schema";
import type { BookPort } from "../book/bookPort.ts";
import { ServerDownContext } from "../server.tsx";
import { SECTIONS, sectionForSheet } from "./sections.ts";
import { useBook, type BookState } from "./useBook.ts";
import { SheetTools } from "./SheetTools.tsx";
import { MergeNote } from "./CreateBook.tsx";
import { TableTools } from "./TableTools.tsx";
import { TopBar } from "./TopBar.tsx";
import { WindowNav, WindowStatus } from "./WindowNav.tsx";
import { actsOverview } from "@idk/shared/acts/overview";
import { todayIso } from "./today.ts";
import { PANEL_SCREENS, readCompact, writeCompact } from "./compact.ts";
import type { BridgeStatus } from "@idk/shared/bridge";
import { NormativScreen } from "./NormativScreen.tsx";
import { AssistantScreen } from "./AssistantScreen.tsx";
import { SettingsScreen } from "./SettingsScreen.tsx";
import { TemplateContext, PrintOptionsContext, UserTemplateContext, type TemplatesState } from "./templateContext.ts";
import { TemplateEditor } from "./TemplateEditor.tsx";
import { FieldsScreen } from "./FieldsScreen.tsx";
import { LibraryScreen } from "./LibraryScreen.tsx";
import { DeliveryScreen } from "./DeliveryScreen.tsx";
import { ActsScreen } from "./ActsScreen.tsx";
import { OverviewScreen } from "./OverviewScreen.tsx";
import { BookScreen } from "./BookScreen.tsx";
import { WizardScreen } from "./WizardScreen.tsx";
import { AssistantSession } from "./assistant.ts";
import { actionsKit } from "./actionsKit.ts";
import { useHubSync } from "./hubSync.tsx";
import { maxSteps } from "./aiSteps.ts";
import { aiApi } from "./aiApi.ts";
import { listTemplates, resolveTemplate, saveTemplateDocs, createTemplate, deleteTemplate } from "./templatesApi.ts";
import { BUILTIN_SBD, type UserTemplate } from "@idk/shared/forms/template";
import type { ScreenId } from "./screens.ts";
import type { Catalog } from "@idk/shared/catalog/model";
import { CatalogContext, loadCatalog, workListNames } from "./catalogApi.ts";
import { dailyBookBackup } from "../book/bookBackup.ts";
import { withUndo } from "../book/undo.ts";
import { UndoBar } from "./UndoBar.tsx";

/** Создание книги идёт в несколько шагов; пока оно идёт, панель не переключается на разделы,
 *  хотя таблицы уже появились (иначе экран с предложением переноса пропал бы). */
export interface CreateFlow {
  start(): void;
  finish(): void;
}

export interface PanelSlots {
  /** Экран создания книги (нет ни одной таблицы программы) и восстановления разметки. */
  create?: (state: BookState, missing: TableName[], flow: CreateFlow) => ReactNode;
  /** Карточка текущей строки. */
  card?: (state: BookState) => ReactNode;
  onRowsAdded?: (state: BookState, table: TableName, first: number, n: number) => Promise<void>;
}

/** 0.36: где показаны экраны — в панели Excel (верхняя строка) или в окне программы (боковая панель). */
export interface PanelShell {
  layout?: "panel" | "window";
  initialScreen?: ScreenId;
  /** Панель: «Открыть в окне» с текущим экраном. */
  onOpenWindow?: (screen: ScreenId) => Promise<void>;
  /** Окно: книги, открытые в Excel, и выбор книги. */
  link?: BridgeStatus | null;
  onBook?: (panel: string) => void;
  /** 0.39: книга из сохранённого файла (без Excel) — только просмотр и печать. */
  file?: { name: string; close(): void } | null;
}

export function Panel({ port: raw, slots = {}, shell = {} }: { port: BookPort; slots?: PanelSlots; shell?: PanelShell }) {
  // 0.52.17: в окне правки книги можно отменить («Отменить» внизу окна, Ctrl+Z).
  const port = useMemo(() => (shell.layout === "window" ? withUndo(raw) : raw), [raw, shell.layout]);
  const host = port.host();
  if (host !== "ok") {
    return (
      <div className="app">
        <Header />
        <p className="banner" role="alert">
          {host === "old"
            ? "Нужен Excel 2019, 2021 или Microsoft 365. В этой версии Excel панель работать не может."
            : "Панель открыта вне Excel или не загрузилась библиотека Office.js (нужно подключение к интернету). Откройте панель в Excel."}
        </p>
      </div>
    );
  }
  return <Supported port={port} slots={slots} shell={shell} />;
}

function Header() {
  return (
    <header className="app-head">
      <h1 className="app-title">Конструктор ИД</h1>
    </header>
  );
}

function Supported({ port, slots, shell }: { port: BookPort; slots: PanelSlots; shell: PanelShell }) {
  const win = shell.layout === "window";
  const state = useBook(port);
  // Итог переноса книги до 0.27 (план 31) — пока пользователь не закроет. 0.31: состояние было объявлено в Panel,
  // а использовалось здесь — закрытие заметки падало с ReferenceError.
  const [, setMergeShown] = useState(0);
  const [serverDown, setServerDown] = useState(false);
  const [creating, setCreating] = useState(false);
  const [screen, setScreen] = useState<ScreenId>(shell.initialScreen ?? "home");
  const [windowNote, setWindowNote] = useState("");
  const [focusAct, setFocusAct] = useState<string | null>(null);
  const [bookFocus, setBookFocus] = useState<(CellTarget & { n: number }) | null>(null);
  const [actField, setActField] = useState<{ column: string; n: number } | null>(null);
  // В окне (не для файла без Excel): замечание открывает «Книгу» на месте исправления.
  const cellNav =
    win && !shell.file
      ? (t: CellTarget) => {
          // 0.52.7: поля акта правятся на экране «Акты» (вкладки «Акты» в «Книге» нет).
          const act = t.table === "Акты" && t.row !== null ? cellText(state.book?.tables["Акты"]?.find((r) => r.row === t.row)?.v.baseNumber ?? null) : "";
          if (act) {
            setFocusAct(act);
            setActField((f) => ({ column: t.column, n: (f?.n ?? 0) + 1 }));
            setScreen("acts");
            return;
          }
          setBookFocus((f) => ({ ...t, n: (f?.n ?? 0) + 1 }));
          setScreen("home");
        }
      : null;
  const openWindowAt = (s: ScreenId) => {
    setWindowNote("");
    shell.onOpenWindow?.(s).catch((e: Error) => setWindowNote(e.message));
  };
  const openWindow = shell.onOpenWindow ? () => openWindowAt(screen) : undefined;
  // 0.38: компактная панель — в панели «Книга» и «Настройки», остальные экраны открываются в окне программы.
  const [compact, setCompactState] = useState(() => !win && !!shell.onOpenWindow && readCompact());
  const setCompact = (v: boolean) => {
    setCompactState(v);
    writeCompact(v);
    if (v && !PANEL_SCREENS.includes(screen)) setScreen("home");
  };
  const goScreen = (s: ScreenId) => (compact && !PANEL_SCREENS.includes(s) ? openWindowAt(s) : setScreen(s));
  const [template, setTemplate] = useState<TemplateCode>(DEFAULT_TEMPLATE);
  useEffect(() => {
    void loadTemplate(port)
      .then(setTemplate)
      .catch(() => undefined);
  }, [port]);
  const [list, setList] = useState<UserTemplate[]>([BUILTIN_SBD]);
  const [listTick, setListTick] = useState(0);
  const [loaded, setLoaded] = useState(false);
  // Шаблоны компьютера — с сервера; пока не загружены (сервер не запущен) — повтор каждые 15 с.
  useEffect(() => {
    let alive = true;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const load = () =>
      listTemplates()
        .then((l) => {
          if (alive) {
            setList(l);
            setLoaded(true);
          }
        })
        .catch(() => {
          if (alive) {
            setLoaded(false);
            timer = setTimeout(load, 15_000);
          }
        });
    void load();
    return () => {
      alive = false;
      clearTimeout(timer);
    };
  }, [listTick]);
  // Справочник документов — с сервера, повтор каждые 15 с, пока сервер не ответит.
  const [catalog, setCatalog] = useState<Catalog | null>(null);
  useEffect(() => {
    let alive = true;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const load = () =>
      loadCatalog()
        .then((r) => {
          if (alive) setCatalog(r.catalog);
        })
        .catch(() => {
          if (alive) timer = setTimeout(load, 15_000);
        });
    void load();
    return () => {
      alive = false;
      clearTimeout(timer);
    };
  }, [listTick]);
  const base = resolveTemplate(list, template, loaded);
  // 0.52.7: состав документов и «Исполнительная схема» — настройки книги поверх шаблона (без копии шаблона).
  const [bookOverride, setBookOverride] = useState<BookTemplateOverride | null>(null);
  useEffect(() => {
    void port
      .setting(BOOK_TEMPLATE_SETTING)
      .then((v) => setBookOverride(parseBookOverride(v)))
      .catch(() => undefined);
  }, [port]);
  const resolved = { ...base, template: applyBookOverride(base.template, bookOverride) };
  const templates: TemplatesState = {
    ...resolved,
    list,
    reload: () => setListTick((n) => n + 1),
    bookOverride,
    saveBookOverride: async (o) => {
      await port.setSetting(BOOK_TEMPLATE_SETTING, o ? JSON.stringify(o) : "");
      setBookOverride(o);
    },
  };
  // Настройки печати встроенных документов (п.4 АОСР) — у шаблона книги.
  const options: PrintOptions = resolved.template.print ?? PrintOptions.parse({});
  const chooseTemplate = (t: TemplateCode) => {
    setTemplate(t);
    saveTemplate(port, t).catch(() => undefined);
  };
  // План 17: «Только нужные листы» — настройка книги; пересчёт при включении и при смене шаблона книги.
  // План 19: разговор с помощником переживает переход между экранами.
  // План 20: помощник дополняет справочник — после применения и отмены справочник перечитывается.
  // План 20: формы заказчика — разметка помощником по акту под курсором, в шаблоне книги.
  const tplRef = useRef(resolved.template.id);
  tplRef.current = resolved.template.id;
  const actRef = useRef<string | null>(null);
  actRef.current = state.lastAct;
  const [formKit] = useState(() => new FormKit({ templateId: () => tplRef.current, act: () => actRef.current }));
  // Бланки и настройки печати шаблона: применение сохраняет шаблон (встроенный — копией, выбранной для книги).
  const chooseRef = useRef(chooseTemplate);
  chooseRef.current = chooseTemplate;
  const [tplKit] = useState(() =>
    templateKit(
      {
        list: listTemplates,
        save: saveTemplateDocs,
        create: createTemplate,
        remove: deleteTemplate,
        choose: async (id) => {
          chooseRef.current(id);
        },
      },
      () => setListTick((n) => n + 1),
    ),
  );
  // 0.49: действия программы для помощника — с текущими шаблоном, настройками печати и навигацией.
  useHubSync(state.book);
  const liveNow = {
    important: state.important,
    code: template,
    options,
    tpl: resolved.template,
    nav: cellNav,
    go: goScreen,
    refresh: state.refresh,
    override: bookOverride,
    saveOverride: templates.saveBookOverride,
  };
  const live = useRef(liveNow);
  live.current = liveNow;
  const sessionRef = useRef<AssistantSession | null>(null);
  const [assistant] = useState(() => {
    const actions = actionsKit({
      port,
      important: () => live.current.important,
      code: () => live.current.code,
      options: () => live.current.options,
      template: () => live.current.tpl,
      open: (screen, at) => {
        if (at && live.current.nav) return live.current.nav(at);
        if (at) void port.selectCell(at.table, at.row, at.column).catch(() => undefined);
        else live.current.go(screen);
      },
      report: (text) => sessionRef.current?.report(text),
      refresh: () => live.current.refresh(),
      docTexts: () => live.current.override?.texts ?? {},
      saveDocTexts: async (texts) => {
        const o: BookTemplateOverride = { ...(live.current.override ?? EMPTY_OVERRIDE), texts };
        await live.current.saveOverride?.(isEmptyOverride(o) ? null : o);
      },
    });
    const s = new AssistantSession({
      store: port,
      chat: aiApi.chat,
      chatStream: aiApi.chatStream,
      kits: [catalogKit(catalogApi, () => setListTick((n) => n + 1)), formKit, tplKit, actions],
      maxSteps,
    });
    sessionRef.current = s;
    return s;
  });
  // «Только нужные листы» включено по умолчанию: листы — по документам шаблона книги.
  const [neededOn, setNeededOn] = useState(false);
  useEffect(() => {
    void port
      .setting(NEEDED_SHEETS_SETTING)
      .then((v) => setNeededOn(neededSheetsOn(v)))
      .catch(() => undefined);
  }, [port]);
  const applySheets = async (on: boolean) => {
    if (!state.book) return;
    const p = sheetPlan(resolved.template, state.book, on);
    await port.setSheetsVisible(p.visible, p.hidden);
  };
  const needed = {
    on: neededOn,
    set: async (v: boolean) => {
      await port.setSetting(NEEDED_SHEETS_SETTING, v ? "1" : "0");
      setNeededOn(v);
      await applySheets(v);
    },
  };
  // Пересчёт листов при смене шаблона или его документов.
  const tplKey = `${resolved.template.id}:${resolved.template.docs.map((d) => (d.kind === "builtin" ? d.doc : d.code)).join(",")}`;
  useEffect(() => {
    if (neededOn && state.book) void applySheets(true).catch(() => undefined);
  }, [tplKey, neededOn, !!state.book]);
  // 0.52.16: копия книги раз в день — только панель Excel (у окна книги-файла нет), когда книга размечена.
  const backedUp = useRef(false);
  useEffect(() => {
    if (backedUp.current || !port.autoSync || !state.book || state.book.missing.includes("Акты")) return;
    backedUp.current = true;
    void dailyBookBackup();
  }, [!!state.book]);
  const flow: CreateFlow = {
    start: () => setCreating(true),
    finish: () => {
      setCreating(false);
      state.refresh();
    },
  };
  const { book, selection } = state;
  // 0.40: сводка для боковой панели и строки состояния окна (готовность актов, комплекты, объект, шифр).
  const navSummary = useMemo(() => {
    if (!win || !book) return null;
    const kits = new Set((book.tables["Комплекты"] ?? []).map((r) => cellText(r.v.number)).filter(Boolean)).size;
    return { acts: actsOverview(book, state.important, todayIso(), docIssues(book, state.important, resolved.template, options)), kits };
  }, [win, book, state.important, resolved.template, options]);
  const active = selection ? sectionForSheet(selection.sheet) : null;
  const allMissing = !!book && book.missing.length === TABLE_NAMES.length;
  // Список «ВидыРабот» на листе «Списки»: при загрузке справочника, смене шаблона и после «Обновить разметку».
  const hasActs = !!book && !book.missing.includes("Акты");
  const names = catalog ? workListNames(catalog, resolved.template) : null;
  const listKey = names && hasActs && !state.outdated ? names.join("\n") : null;
  useEffect(() => {
    if (listKey === null) return;
    void port.writeWorkList(listKey.split("\n").filter(Boolean)).catch(() => undefined);
  }, [port, listKey]);

  return (
    <CellNavContext.Provider value={cellNav}>
      <ServerDownContext.Provider value={() => setServerDown(true)}>
        <TemplateContext.Provider value={template}>
          <UserTemplateContext.Provider value={templates}>
            <PrintOptionsContext.Provider value={options}>
              <CatalogContext.Provider value={catalog}>
                <div className={win ? "app app-window" : "app"}>
                  {win ? (
                    <WindowNav screen={screen} onScreen={setScreen} link={shell.link} onBook={shell.onBook} file={shell.file} summary={navSummary} />
                  ) : (
                    <TopBar
                      screen={screen}
                      onScreen={goScreen}
                      template={template}
                      templates={list}
                      onTemplate={chooseTemplate}
                      onWindow={openWindow}
                      compact={compact}
                      onCompact={shell.onOpenWindow ? setCompact : undefined}
                    />
                  )}
                  <div className={win ? "win-main" : "app-main"}>
                    {windowNote && (
                      <div className="banner" role="alert">
                        <p>{windowNote}</p>
                        <button className="btn" onClick={() => setWindowNote("")}>
                          Скрыть
                        </button>
                      </div>
                    )}
                    {serverDown && (
                      <div className="banner" role="alert">
                        <p>Сервер не запущен: листы работают, печать и сканы недоступны. Запустите «Конструктор ИД» на компьютере.</p>
                        <button className="btn" onClick={() => setServerDown(false)}>
                          Скрыть
                        </button>
                      </div>
                    )}
                    {state.error && (
                      <p className="error" role="alert">
                        {state.error}
                      </p>
                    )}
                    {screen === "templates" ? (
                      <TemplateEditor state={state} onChoose={chooseTemplate} />
                    ) : screen === "fields" ? (
                      <FieldsScreen state={state} />
                    ) : screen === "library" ? (
                      <LibraryScreen port={port} state={state} />
                    ) : screen === "wizard" ? (
                      <WizardScreen port={port} state={state} onClose={() => setScreen("home")} />
                    ) : screen === "settings" ? (
                      <SettingsScreen state={state} assistant={assistant} port={port} />
                    ) : screen === "assistant" ? (
                      <AssistantScreen
                        port={port}
                        state={state}
                        session={assistant}
                        onSettings={() => setScreen("settings")}
                        extra={<FormAttach kit={formKit} onChoose={chooseTemplate} />}
                      />
                    ) : screen === "overview" ? (
                      <OverviewScreen
                        port={port}
                        state={state}
                        bookName={shell.link?.books.find((b) => b.panel === shell.link?.active)?.name}
                        onScreen={setScreen}
                        onAct={(a) => {
                          setFocusAct(a);
                          setScreen("acts");
                        }}
                      />
                    ) : screen === "acts" ? (
                      <ActsScreen
                        port={port}
                        state={state}
                        focus={focusAct}
                        focusField={actField}
                        onScreen={setScreen}
                        onRowsAdded={slots.onRowsAdded && ((t, f, n) => slots.onRowsAdded!(state, t, f, n))}
                      />
                    ) : screen === "delivery" ? (
                      <DeliveryScreen port={port} state={state} wide={win} />
                    ) : screen === "normativ" ? (
                      <NormativScreen port={port} />
                    ) : win && screen === "home" && book && !allMissing && !creating && !state.outdated && !book.missing.length ? (
                      <BookScreen
                        port={port}
                        state={state}
                        template={resolved.template}
                        needed={needed}
                        focus={bookFocus}
                        onScreen={setScreen}
                        onRowsAdded={slots.onRowsAdded && ((t, f, n) => slots.onRowsAdded!(state, t, f, n))}
                      />
                    ) : !book ? (
                      <p className="notice">Читаю книгу…</p>
                    ) : allMissing || creating ? (
                      slots.create?.(state, book.missing, flow)
                    ) : (
                      <>
                        <nav className="stamp" role="tablist" aria-label="Разделы">
                          {SECTIONS.map((s) => (
                            <button
                              key={s.id}
                              role="tab"
                              aria-selected={s.id === active}
                              title={s.label}
                              aria-label={s.label}
                              onClick={() => void inExcel(port.activateSheet(s.sheets[0]))}
                            >
                              <SectionIcon id={s.id} />
                              <span className="st-label">{s.label}</span>
                            </button>
                          ))}
                        </nav>
                        {(book.missing.length > 0 || state.outdated) && slots.create?.(state, book.missing, flow)}
                        {port.lastMerge && (
                          <MergeNote
                            merge={port.lastMerge}
                            onClose={() => {
                              port.lastMerge = null;
                              setMergeShown((n) => n + 1);
                            }}
                          />
                        )}
                        <main className="content">
                          {/* Мастер первого акта (план 17): в книге без актов и на листе «База актов». */}
                          {((book.tables["Акты"]?.length ?? 0) === 0 || selection?.sheet === "База актов") && !book.missing.includes("Акты") && (
                            <div className={(book.tables["Акты"]?.length ?? 0) === 0 ? "banner wiz-banner" : "row-actions"}>
                              {(book.tables["Акты"]?.length ?? 0) === 0 && <p>В книге ещё нет актов. Мастер проведёт от объекта до печати АОСР за 5 шагов.</p>}
                              <button className="btn btn-primary" onClick={() => setScreen("wizard")}>
                                Мастер первого акта
                              </button>
                            </div>
                          )}
                          <SheetTools
                            port={port}
                            state={state}
                            needed={needed}
                            onRowsAdded={slots.onRowsAdded && ((t, f, n) => slots.onRowsAdded!(state, t, f, n))}
                          />
                          <TableTools port={port} state={state} />
                          {slots.card?.(state)}
                        </main>
                      </>
                    )}
                  </div>
                  {win && <UndoBar port={port} onDone={() => state.refresh()} />}
                  {win && (
                    <WindowStatus
                      book={shell.link?.books.find((b) => b.panel === shell.link?.active)?.name ?? ""}
                      object={book ? cellText(book.object.name) : ""}
                      code={book ? cellText((book.tables["Шифры"] ?? [])[0]?.v.code ?? null) : ""}
                      template={template}
                      templates={list}
                      onTemplate={chooseTemplate}
                      serverDown={serverDown}
                    />
                  )}
                </div>
              </CatalogContext.Provider>
            </PrintOptionsContext.Provider>
          </UserTemplateContext.Provider>
        </TemplateContext.Provider>
      </ServerDownContext.Provider>
    </CellNavContext.Provider>
  );
}
