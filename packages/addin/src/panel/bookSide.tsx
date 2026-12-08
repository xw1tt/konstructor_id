// 0.52.18: боковые карточки и помощники экрана «Книга» (вынесены из BookScreen.tsx).
import { useRelink, RelinkNote } from "./relinkScans.tsx";
import { useContext, useEffect, useState } from "react";
import { TABLES, isObjectFieldRequired, type TableName } from "@idk/shared/workbook/schema";
import type { TableData } from "@idk/shared/workbook/store";
import { hasUploadedScan, type BookRow } from "@idk/shared/workbook/records";
import { cellText, parseDateCell, parseNumberCell } from "@idk/shared/workbook/values";
import type { BookPort } from "../book/bookPort.ts";
import type { BookState } from "./useBook.ts";
import { colLetter, effectiveColumn, keysOf } from "./card/RowCard.tsx";
import { Field } from "./card/fields.tsx";
import { toCellFor } from "./card/editValue.ts";
import { IssueIcon } from "./IssueTable.tsx";
import { PrintOptionsContext, TemplateContext } from "./templateContext.ts";
import { bundleFor, previewJob } from "./print.ts";
import { point4Lines } from "@idk/shared/acts/rows";
import type { Book } from "@idk/shared/workbook/records";
import { libraryApi } from "./libraryApi.ts";
import { sendToLibrary } from "./library.ts";

export const word = (n: number, one: string, few: string, many: string) => {
  const m10 = n % 10,
    m100 = n % 100;
  return m10 === 1 && m100 !== 11 ? one : m10 >= 2 && m10 <= 4 && (m100 < 12 || m100 > 14) ? few : many;
};
export const t = (v: BookRow["v"][string]) => cellText(v ?? null);
export const dm = (v: BookRow["v"][string]) => {
  const p = parseDateCell(v ?? null);
  return p.ok && p.value ? `${p.value.slice(8, 10)}.${p.value.slice(5, 7)}` : "";
};

export function emptyImportant(state: BookState, table: TableName, r: BookRow): number {
  const imp = state.important[table] ?? [];
  if (!imp.length || table === "Объект") return 0;
  return TABLES[table].columns.filter((c) => imp.includes(c.header) && !t(r.v[c.key])).length;
}

/** Заголовок, подзаголовок и дата строки в списке. */
export function rowView(table: TableName, r: BookRow, short: Map<string, string>): { title: string; sub: string; right: string; mono?: boolean } {
  const v = r.v;
  switch (table) {
    case "Организации":
      return { title: t(v.shortName) || t(v.fullName), sub: [t(v.inn) && `ИНН ${t(v.inn)}`, t(v.address)].filter(Boolean).join(" · "), right: "" };
    case "Шифры":
      return { title: t(v.code), sub: t(v.name), right: "", mono: true };
    case "Представители":
      return { title: t(v.fullName), sub: t(v.role), right: [dm(v.validFrom), dm(v.validTo)].filter(Boolean).join(" – ") };
    case "Акты":
      return {
        title: `№ ${short.get(t(v.baseNumber)) ?? t(v.baseNumber)}`,
        sub: t(v.works),
        right: [dm(v.dateStart), dm(v.dateEnd)].filter(Boolean).join(" – "),
        mono: true,
      };
    case "Материалы":
      return { title: t(v.name), sub: [t(v.mark), t(v.unit)].filter(Boolean).join(" · "), right: "" };
    case "Схемы":
      return { title: `Акт № ${short.get(t(v.act)) ?? t(v.act)} · ${t(v.kind) || "схема"} ${t(v.number)}`, sub: t(v.name), right: dm(v.date), mono: true };
    case "КабельныйЖурнал":
      return {
        title: t(v.designation) || t(v.cableMark),
        sub: [t(v.cableMark), t(v.cableLength) && `${t(v.cableLength)} м`].filter(Boolean).join(" · "),
        right: short.get(t(v.act)) ?? t(v.act),
      };
    case "Комплекты":
      return { title: `Комплект ${t(v.number)}${t(v.volume) ? ` · том ${t(v.volume)}` : ""}`, sub: t(v.works), right: "" };
    case "АктыКомплектов":
      return { title: `Акт № ${short.get(t(v.act)) ?? t(v.act)}`, sub: `комплект ${t(v.kit)}`, right: "", mono: true };
    case "МатериалыАктов":
      return {
        title: t(v.material),
        sub: [`акт № ${short.get(t(v.act)) ?? t(v.act)}`, t(v.quantity) && `кол-во ${t(v.quantity)}`].filter(Boolean).join(" · "),
        right: "",
      };
    case "ВОР":
      return {
        title: t(v.material),
        sub: [`акт № ${short.get(t(v.act)) ?? t(v.act)}`, t(v.group), t(v.quantity) && `объём ${t(v.quantity)}`].filter(Boolean).join(" · "),
        right: "",
      };
    case "РеестрИД":
      return {
        title: t(v.name),
        sub: [t(v.number) && `№ ${t(v.number).replace(/^№\s*/, "")}`, `комплект ${t(v.kit)}`].filter(Boolean).join(" · "),
        right: dm(v.date),
      };
    case "ОЖР3":
      return {
        title: (() => {
          const p = parseDateCell(v.date ?? null);
          return p.ok && p.value ? `${p.value.slice(8, 10)}.${p.value.slice(5, 7)}.${p.value.slice(0, 4)}` : "—";
        })(),
        sub: t(v.works),
        right: "",
        mono: true,
      };
    case "ОЖР5":
      return { title: t(v.name), sub: t(v.signed), right: "" };
    default: {
      const cols = TABLES[table].columns;
      return { title: t(v[cols[0].key]), sub: t(v[cols[1]?.key ?? ""]), right: "" };
    }
  }
}

/** Карточка «Объект»: таблица «Поле — Значение» одной формой. */
export function ObjectCard({ port, state, data, origin }: { port: BookPort; state: BookState; data: TableData; origin?: { col: number; row: number } | null }) {
  const [errors, setErrors] = useState<Record<number, string>>({});
  const col = TABLES["Объект"].columns.find((c) => c.key === "value")!;
  const iField = data.headers.indexOf("Поле");
  const iValue = data.headers.indexOf(col.header);
  return (
    <div className="form bk-object">
      {data.rows.map((row, i) => {
        const label = cellText(row[iField] ?? null);
        if (!label) return null;
        const c = effectiveColumn("Объект", col, row, data.headers);
        return (
          <Field
            key={i}
            col={{
              ...c,
              header: label,
              important: isObjectFieldRequired(label),
            }}
            value={row[iValue] ?? null}
            link={null}
            address={origin ? colLetter(origin.col + iValue) + (origin.row + i) : undefined}
            options={c.ref ? keysOf(state.book, c.ref) : []}
            error={errors[i] ?? ""}
            onCommit={(v) => {
              const parsed = toCellFor("Объект", c, v);
              if (!parsed.ok) return setErrors((e) => ({ ...e, [i]: parsed.message }));
              setErrors((e) => ({ ...e, [i]: "" }));
              void port.write("Объект", i, { [col.header]: parsed.value }).then(() => state.refresh());
            }}
          />
        );
      })}
    </div>
  );
}

/** Подсветка значений карточки в предпросмотре (iframe того же сервера): текст значений — синим. */
export function highlight(doc: Document, marks: string[]) {
  const list = [...new Set(marks.map((m) => m.trim()).filter((m) => m.length >= 3))].sort((a, b) => b.length - a.length);
  if (!list.length || !doc.body) return;
  if (!doc.getElementById("idk-hl")) {
    const st = doc.createElement("style");
    st.id = "idk-hl";
    st.textContent = "mark.idk-hl{background:#e3e9fb;color:#2747a8;padding:0 1px;border-radius:2px}";
    doc.head.appendChild(st);
  }
  const walker = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode()) nodes.push(n as Text);
  for (const node of nodes) {
    const text = node.data;
    const m = list.find((x) => text.includes(x));
    if (!m || node.parentElement?.closest("mark")) continue;
    const at = text.indexOf(m);
    const mid = node.splitText(at);
    mid.splitText(m.length);
    const mark = doc.createElement("mark");
    mark.className = "idk-hl";
    mid.parentNode!.replaceChild(mark, mid);
    mark.appendChild(mid);
  }
}

/** Предпросмотр первой страницы АОСР акта из книги; значения карточки подсвечены. */
export function ActPreview({
  state,
  act,
  title = "Так акт будет напечатан",
  marks = [],
  note: foot,
}: {
  state: BookState;
  act: string;
  title?: string;
  marks?: string[];
  note?: string;
}) {
  const template = useContext(TemplateContext);
  const options = useContext(PrintOptionsContext);
  const [src, setSrc] = useState<string | null>(null);
  const [note, setNote] = useState("");
  useEffect(() => {
    if (!state.book || !act) return;
    let alive = true;
    setNote("");
    const timer = setTimeout(() => {
      void previewJob(state.book!, act, state.important, "aosr", template, options)
        .then((r) => {
          if (!alive) return;
          if (r.id) setSrc(`/api/print-jobs/${r.id}/aosr?format=html`);
          else setNote(r.issues[0]?.message ?? "Акт пока не собирается");
        })
        .catch(() => alive && setNote("Предпросмотр недоступен — сервер не отвечает"));
    }, 400);
    return () => {
      alive = false;
      clearTimeout(timer);
    };
  }, [state.book, act, template, options, state.important]);
  const key = marks.join("\u0001");
  return (
    <section className="bk-side-card">
      <header>
        <h3>{title}</h3>
        <span className="muted">АОСР · л. 1</span>
      </header>
      <div className="bk-sheet">
        {src ? (
          <iframe
            key={src + key}
            title="Предпросмотр АОСР"
            src={src}
            onLoad={(e) => {
              try {
                const d = (e.target as HTMLIFrameElement).contentDocument;
                if (d) highlight(d, marks);
              } catch {
                /* предпросмотр с другого адреса — без подсветки */
              }
            }}
          />
        ) : (
          <p className="muted">{note || "Готовлю предпросмотр…"}</p>
        )}
      </div>
      <p className="muted">{foot ?? "Синим — значения этой карточки; пустая важная ячейка подсвечена розовым и в Excel, и здесь."}</p>
    </section>
  );
}

const num = (v: BookRow["v"][string]) => {
  const p = parseNumberCell(v ?? null);
  return p.ok && p.value ? p.value : 0;
};
const fmt = (n: number) => (Math.round(n * 100) / 100).toLocaleString("ru");

/** 0.43: количество материала — по проекту, закрыто актами (по актам), остаток. */
export function MaterialQuantity({ book, material, short }: { book: BookState["book"]; material: BookRow; short: Map<string, string> }) {
  const name = t(material.v.name);
  const unit = t(material.v.unit);
  const plan = num(material.v.quantity);
  const parts = (book?.tables["МатериалыАктов"] ?? [])
    .filter((r) => t(r.v.material) === name)
    .map((r) => ({ act: t(r.v.act), q: num(r.v.quantity) || num(r.v.vorSum) }))
    .filter((x) => x.q > 0);
  const closed = parts.reduce((x, p) => x + p.q, 0);
  if (!plan && !closed) return null;
  const scale = Math.max(plan, closed) || 1;
  const rest = plan - closed;
  return (
    <section className="bk-qty">
      <span className="wn-cap">Количество</span>
      <div className="bk-qty-nums">
        <div>
          <span className="wn-cap">По проекту</span>
          <strong>
            {plan ? fmt(plan) : "—"} <small>{unit}</small>
          </strong>
        </div>
        <div>
          <span className="wn-cap">Закрыто актами</span>
          <strong>
            {fmt(closed)} <small>{unit}</small>
          </strong>
        </div>
        {plan > 0 && (
          <div>
            <span className="wn-cap">{rest < 0 ? "Перерасход" : "Остаток"}</span>
            <strong className={rest < 0 ? "bk-over" : undefined}>
              {fmt(Math.abs(rest))} <small>{unit}</small>
            </strong>
          </div>
        )}
        {t(material.v.section) && (
          <div className="bk-qty-sec">
            <span className="wn-cap">Раздел РКЦ</span>
            <b>{t(material.v.section)}</b>
          </div>
        )}
      </div>
      <div className="bk-qty-bar" aria-label="Закрыто по актам">
        {parts.map((p, i) => (
          <span key={i} style={{ width: `${(p.q / scale) * 100}%` }} title={`Акт № ${p.act}: ${fmt(p.q)} ${unit}`}>
            № {short.get(p.act) ?? p.act} · {fmt(p.q)} {unit}
          </span>
        ))}
        {rest > 0 && (
          <span className="bk-qty-rest" style={{ width: `${(rest / scale) * 100}%` }}>
            остаток {fmt(rest)} {unit}
          </span>
        )}
      </div>
    </section>
  );
}

/** 0.43: дни работ ОЖР календарём — оттенок по числу актов в работе; щелчок — запись дня. */
export function OjrCalendar({ rows, onPick, picked }: { rows: BookRow[]; onPick(row: number): void; picked: number | null }) {
  const days = new Map<string, { row: number; acts: number }>();
  for (const r of rows) {
    const p = parseDateCell(r.v.date ?? null);
    if (p.ok && p.value)
      days.set(p.value, {
        row: r.row,
        acts:
          t(r.v.acts)
            .split(/[;,]/)
            .filter((x) => x.trim()).length || 1,
      });
  }
  const keys = [...days.keys()].sort();
  if (!keys.length) return <p className="muted bk-pad">Дней в разделе 3 пока нет — «Обновить из актов» соберёт их по датам работ.</p>;
  const d0 = new Date(keys[0] + "T00:00:00Z");
  d0.setUTCDate(d0.getUTCDate() - ((d0.getUTCDay() + 6) % 7));
  const end = new Date(keys[keys.length - 1] + "T00:00:00Z");
  const weeks: Date[][] = [];
  for (const d = new Date(d0); d <= end;) {
    const w: Date[] = [];
    for (let i = 0; i < 7; i++) {
      w.push(new Date(d));
      d.setUTCDate(d.getUTCDate() + 1);
    }
    weeks.push(w);
  }
  const MON = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"];
  const DOW = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"];
  return (
    <section className="ojr-cal">
      <header>
        <span className="wn-cap">
          Дни работ · {keys[0].split("-").reverse().join(".")} — {keys[keys.length - 1].split("-").reverse().join(".")}
        </span>
        <span className="ojr-legend">
          актов в работе: <i className="oc-1">1</i>
          <i className="oc-2">2</i>
          <i className="oc-3">3</i>
          <i className="oc-4">4</i>
          <i className="oc-5">5+</i> <i className="oc-0" /> в журнал не попадает
        </span>
      </header>
      <div className="ojr-grid">
        <div className="ojr-dow">
          <span />
          {DOW.map((x) => (
            <span key={x}>{x}</span>
          ))}
        </div>
        {weeks.map((w, i) => {
          const m = w[0].getUTCMonth();
          const newMonth = i === 0 || weeks[i - 1][0].getUTCMonth() !== m;
          return (
            <div key={i} className="ojr-week">
              <span className="ojr-mon">{newMonth ? MON[m] : ""}</span>
              {w.map((d) => {
                const k = d.toISOString().slice(0, 10);
                const x = days.get(k);
                const n = x ? Math.min(x.acts, 5) : 0;
                return (
                  <button
                    key={k}
                    className={`oc-${n}${x && x.row === picked ? " oc-on" : ""}`}
                    disabled={!x}
                    onClick={() => x && onPick(x.row)}
                    title={x ? `${k.split("-").reverse().join(".")}: актов в работе ${x.acts}` : undefined}
                  >
                    {d.getUTCDate()}
                  </button>
                );
              })}
            </div>
          );
        })}
      </div>
    </section>
  );
}

/** 0.43: срок полномочий представителя и даты актов — попадают ли акты в срок. */
export function RepTimeline({ book, rep }: { book: BookState["book"]; rep: BookRow }) {
  const iso = (v: BookRow["v"][string]) => {
    const p = parseDateCell(v ?? null);
    return p.ok ? (p.value ?? "") : "";
  };
  const from = iso(rep.v.validFrom),
    to = iso(rep.v.validTo);
  const dates = (book?.tables["Акты"] ?? [])
    .map((r) => iso(r.v.date))
    .filter(Boolean)
    .sort();
  if (!dates.length) return null;
  const year = Number((dates[0] || from || "2026").slice(0, 4));
  const y0 = Date.UTC(year, 0, 1),
    y1 = Date.UTC(year + 1, 0, 1);
  const pos = (d: string) => Math.min(100, Math.max(0, ((Date.parse(d + "T00:00:00Z") - y0) / (y1 - y0)) * 100));
  const inside = dates.filter((d) => (!from || from <= d) && (!to || d <= to)).length;
  const MON = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"];
  return (
    <section className="rep-tl">
      <p className={inside === dates.length ? "rep-ok" : "rep-bad"}>
        <IssueIcon level={inside === dates.length ? "ok" : "warn"} />{" "}
        {inside === dates.length
          ? `все ${dates.length} ${word(dates.length, "акт попадает", "акта попадают", "актов попадают")} в срок`
          : `в срок ${inside} из ${dates.length} актов — для остальных нужна строка с другими датами`}
      </p>
      <div className="rep-track">
        <i className="rep-span" style={{ left: `${from ? pos(from) : 0}%`, right: `${100 - (to ? pos(to) : 100)}%` }} />
        {dates.map((d, i) => (
          <b
            key={i}
            style={{ left: `${pos(d)}%` }}
            className={(!from || from <= d) && (!to || d <= to) ? undefined : "rep-out"}
            title={d.split("-").reverse().join(".")}
          />
        ))}
      </div>
      <div className="rep-months">
        {MON.map((m) => (
          <span key={m}>{m}</span>
        ))}
      </div>
    </section>
  );
}

/** Значения строки для подсветки в предпросмотре: даты — ДД.ММ.ГГГГ, остальное — текстом. */
export function rowMarks(table: TableName, r: BookRow): string[] {
  return TABLES[table].columns.flatMap((c) => {
    const v = r.v[c.key];
    if (c.type === "date") {
      const p = parseDateCell(v ?? null);
      if (!p.ok || !p.value) return [];
      const [y, m, d] = p.value.split("-");
      const GEN = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября", "декабря"];
      return [`${d}.${m}.${y}`, `${Number(d)} ${GEN[Number(m) - 1]} ${y}`, `«${d}» ${GEN[Number(m) - 1]} ${y}`];
    }
    return cellText(v ?? null)
      .split(/\s*;\s*/)
      .filter((x) => x.length >= 3);
  });
}

/** 0.44: скан схемы — PDF или картинка из «Скана» строки. */
/** Есть ли скан по ссылке книги на этом компьютере (заодно скачивает его с сервера сканов). Ссылка не на программу — не проверяется. */
function useScanHere(url: string | null) {
  const [state, setState] = useState<{ url: string; ok: boolean; message: string } | null>(null);
  useEffect(() => {
    if (!url) return;
    let u: URL;
    try {
      u = new URL(url, location.origin);
    } catch {
      return;
    }
    const m = u.pathname.match(/^\/api\/files\/(\d+)$/);
    if (!m) return;
    let live = true;
    // Ссылка книги — на адрес программы, на каком бы компьютере её ни сделали: проверяем у своего сервера.
    fetch(`/api/files/${m[1]}/pages${u.search}`)
      .then(async (r) => {
        if (!live) return;
        const message = r.ok ? "" : (((await r.json().catch(() => null)) as { error?: string } | null)?.error ?? `Сервер ответил ${r.status}`);
        setState({ url, ok: r.ok, message });
      })
      .catch(() => live && setState({ url, ok: true, message: "" }));
    return () => {
      live = false;
    };
  }, [url]);
  return state && state.url === url ? state : null;
}

export function ScanCard({ row, title, port, state }: { row: BookRow; title: string; port: BookPort; state: BookState }) {
  const url = row.link.file;
  const name = t(row.v.file);
  const isImg = /\.(png|jpe?g|gif|webp|bmp)$/i.test(name);
  const here = useScanHere(url ?? null);
  const relink = useRelink(port, state, async () => undefined);
  const missing = here && !here.ok;
  return (
    <section className="bk-side-card">
      <header>
        <h3>{title}</h3>
        <span className="muted">{name || "нет скана"}</span>
      </header>
      <div className="bk-scan">
        {/* 0.52.19: скана нет на этом компьютере — понятное сообщение и «Привязать сканы», а не текст ошибки сервера в окне просмотра. */}
        {missing ? (
          <div className="bk-scan-missing">
            <p className="warn">
              Скан «{name}» есть в книге, но файла нет на этом компьютере (книгу перенесли с другого?). {here.message.includes("Привязать") ? "" : here.message}
            </p>
            <p className="muted">«Привязать сканы» найдёт файлы в «Папке сканов» объекта (экран «Объект») и перепишет ссылки книги на этот компьютер.</p>
            <button className="btn" disabled={relink.busy} onClick={() => void relink.run()}>
              {relink.busy ? "Ищу сканы…" : "Привязать сканы"}
            </button>
            <RelinkNote port={port} relink={relink} />
          </div>
        ) : url ? (
          isImg ? (
            <img src={url} alt={name} />
          ) : (
            <iframe title={name} src={`${url}#toolbar=0&navpanes=0&view=Fit`} />
          )
        ) : (
          <p className="muted">Скан не приложен — загрузите его в поле «Скан» карточки.</p>
        )}
      </div>
    </section>
  );
}

/** 0.44: схемы акта листами и проверка схем книги. */
export function SchemesSide({ book, row, onPick, short }: { book: BookState["book"]; row: BookRow; onPick(r: number): void; short: Map<string, string> }) {
  const all = book?.tables["Схемы"] ?? [];
  const act = t(row.v.act);
  const same = all.filter((r) => t(r.v.act) === act);
  const actRow = (book?.tables["Акты"] ?? []).find((r) => t(r.v.baseNumber) === act);
  const iso = (v: BookRow["v"][string]) => {
    const p = parseDateCell(v ?? null);
    return p.ok ? (p.value ?? "") : "";
  };
  const late = (r: BookRow) => {
    const a = (book?.tables["Акты"] ?? []).find((x) => t(x.v.baseNumber) === t(r.v.act));
    const d = iso(r.v.date),
      ad = a ? iso(a.v.date) : "";
    return !!d && !!ad && d > ad;
  };
  const noScan = all.filter((r) => !hasUploadedScan(r)).length;
  const lateN = all.filter(late).length;
  return (
    <>
      <section className="bk-side-card">
        <header>
          <span className="wn-cap">Схемы акта № {short.get(act) ?? act}</span>
          {actRow && <span className="muted">{same.length}</span>}
        </header>
        <div className="ac-docs">
          {same.map((r) => {
            const st = !hasUploadedScan(r) ? "warn" : late(r) ? "warn" : "ok";
            return (
              <button key={r.row} className={`ac-doc ac-doc-${st}${r.row === row.row ? " ac-doc-on" : ""}`} onClick={() => onPick(r.row)} title={t(r.v.name)}>
                <span className="ac-page ac-page-wide" aria-hidden="true">
                  <i />
                  <i />
                  <i />
                  <b>{st === "ok" ? "✓" : "!"}</b>
                </span>
                <span className="ac-doc-label">№ {t(r.v.number) || "—"}</span>
              </button>
            );
          })}
        </div>
      </section>
      <section className="bk-side-card">
        <span className="wn-cap">Проверка схем книги</span>
        <p className="bk-check">
          <IssueIcon level={noScan ? "warn" : "ok"} />
          {noScan ? `Без скана: ${noScan} из ${all.length}` : `Сканы приложены ко всем ${all.length} схемам`}
        </p>
        <p className="bk-check">
          <IssueIcon level={lateN ? "warn" : "ok"} />
          {lateN
            ? `${lateN} ${word(lateN, "схема датирована", "схемы датированы", "схем датированы")} позже своего акта`
            : "Все схемы датированы не позже своих актов"}
        </p>
      </section>
    </>
  );
}

/** 0.44: как схема попадёт в п. 4 АОСР её акта — строки п. 4, текущая выделена. */
export function Point4({ state, row, short }: { state: BookState; row: BookRow; short: Map<string, string> }) {
  const options = useContext(PrintOptionsContext);
  const act = t(row.v.act);
  if (!state.book || !act) return null;
  const { bundle } = bundleFor(state.book, act, {}, "aosr", options);
  // Акт пока не собирается — п. 4 по строкам «Схем» этого акта (как его соберёт печать).
  const docs =
    bundle?.documents ??
    (state.book.tables["Схемы"] ?? [])
      .filter((r) => t(r.v.act) === act)
      .map((r, i) => {
        const p = parseDateCell(r.v.date ?? null);
        return {
          kind: /схем/i.test(t(r.v.kind) || "схема") ? ("scheme" as const) : ("other" as const),
          number: t(r.v.number),
          name: t(r.v.name),
          date: p.ok && p.value ? p.value : null,
          fileId: null,
          sortOrder: i,
        };
      });
  const lines = point4Lines(docs as never, { schemeEach: options?.schemeEach });
  const num = t(row.v.number);
  const name = t(row.v.name);
  return (
    <section className="bk-p4">
      <span className="wn-cap">Так в п. 4 акта № {short.get(act) ?? act}</span>
      <p>
        Предъявлены документы, подтверждающие соответствие работ предъявляемым к ним требованиям:{" "}
        {lines.map((l, i) => {
          const mine = (!!num && l.includes(num)) || (!!name && l.includes(name));
          return (
            <span key={i} className={mine ? "bk-p4-mine" : undefined}>
              {l}{" "}
            </span>
          );
        })}
      </p>
    </section>
  );
}

/** 0.44: где печатаются реквизиты объекта. */
export function WherePrinted({ book }: { book: BookState["book"] }) {
  const acts = (book?.tables["Акты"] ?? []).length;
  return (
    <section className="bk-side-card">
      <span className="wn-cap">Где печатаются реквизиты</span>
      <div className="ac-chips bk-where">
        <span className="chip">
          АОСР <span className="mono">{acts}</span>
        </span>
        <span className="chip">ВОР</span>
        <span className="chip">Реестр ИД</span>
        <span className="chip">Титул комплекта</span>
        <span className="chip">ОЖР</span>
      </div>
    </section>
  );
}

export function LibCard({ book, table, row }: { book: Book; table: TableName; row: number }) {
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState("");
  const [error, setError] = useState("");
  useEffect(() => {
    setNote("");
    setError("");
  }, [table, row]);
  const send = async () => {
    setBusy(true);
    setError("");
    try {
      const r = await sendToLibrary(book, table, [row], libraryApi);
      setNote(r.added ? "Добавлено в библиотеку компании." : r.updated ? "Обновлено в библиотеке компании." : "Пустая строка — нечего сохранять.");
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };
  return (
    <section className="bk-side-card">
      <h3>Библиотека компании</h3>
      <p className="muted">Сохранить строку, чтобы подставлять её в другие книги.</p>
      <button className="btn" disabled={busy} onClick={() => void send()}>
        {busy ? "Сохраняю…" : "В библиотеку"}
      </button>
      {note && <p className="muted">{note}</p>}
      {error && <p className="error">{error}</p>}
    </section>
  );
}
