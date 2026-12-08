// «Сообщить о проблеме»: отчёт для разработчика — описание, сведения о панели и книге (без данных — только счётчики),
// по выбору — разговор с помощником. Сервер добавляет свои сведения и последние ошибки и сохраняет архив.
import { useContext, useState } from "react";
import { TABLE_NAMES } from "@idk/shared/workbook/schema";
import { apiSend } from "../api.ts";
import type { BookState } from "./useBook.ts";
import type { AssistantSession } from "./assistant.ts";
import { UserTemplateContext } from "./templateContext.ts";

declare const Office: any;

interface Made {
  id: string;
  name: string;
  path: string | null;
  sent: boolean | null;
  sendError: string;
  /** 0.52.17: настроен сервер сканов — отчёт можно отправить туда. */
  hub?: boolean;
}

/** Сведения о панели и книге для отчёта: версия Excel, шаблон, сколько строк в таблицах — без самих данных. */
export function panelInfo(state: BookState | null, template: { id: string; name: string; print: unknown }) {
  const diag = typeof Office !== "undefined" ? Office?.context?.diagnostics : null;
  const book = state?.book;
  return {
    excel: diag ? { host: diag.host, version: diag.version, platform: diag.platform } : null,
    panelUrl: typeof location !== "undefined" ? location.href : "",
    userAgent: typeof navigator !== "undefined" ? navigator.userAgent : "",
    template: { id: template.id, name: template.name, print: template.print },
    book: book
      ? {
          outdated: state?.outdated ?? false,
          missing: book.missing,
          rows: Object.fromEntries(TABLE_NAMES.filter((t) => !book.missing.includes(t)).map((t) => [t, book.tables[t]?.length ?? 0])),
          sheet: state?.selection?.sheet ?? null,
        }
      : null,
  };
}

export function ReportProblem({ state, assistant }: { state: BookState | null; assistant: AssistantSession | null }) {
  const tpl = useContext(UserTemplateContext).template;
  const [text, setText] = useState("");
  const [withChat, setWithChat] = useState(true);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<Made | null>(null);
  const [error, setError] = useState("");
  const [hubSent, setHubSent] = useState<{ ok: boolean; text: string } | null>(null);
  const toHub = async () => {
    if (!done) return;
    setBusy(true);
    setHubSent(null);
    try {
      const r = await apiSend<{ where: string }>("POST", `/api/report/${done.id}/send`, {});
      setHubSent({ ok: true, text: `Отчёт отправлен ${r.where}.` });
    } catch (e) {
      setHubSent({ ok: false, text: `Отправить не удалось: ${(e as Error).message}` });
    } finally {
      setBusy(false);
    }
  };
  const send = async () => {
    setBusy(true);
    setError("");
    setDone(null);
    setHubSent(null);
    try {
      const r = await apiSend<Made>("POST", "/api/report", {
        description: text,
        panel: panelInfo(state, tpl),
        ...(withChat && assistant?.items.length ? { assistant: assistant.items.map((m) => ({ kind: m.kind, text: m.text })) } : {}),
      });
      setDone(r);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };
  return (
    <>
      <h3 className="tools-title">Сообщить о проблеме</h3>
      <p className="muted">
        Опишите, что делали и что пошло не так. Программа соберёт отчёт (версия, настройки, шаблон, сколько строк в таблицах книги — без самих данных, последние
        ошибки сервера) и сохранит архив у вас в «Документах». Если отправка разработчику не настроена — перешлите этот файл ему сами.
      </p>
      <textarea rows={4} placeholder="Например: печатаю КЖ по акту 19 — окно предпросмотра пустое" value={text} onChange={(e) => setText(e.target.value)} />
      <label className="setting-option">
        <input type="checkbox" checked={withChat} onChange={(e) => setWithChat(e.target.checked)} disabled={!assistant?.items.length} />
        Приложить разговор с помощником{assistant?.items.length ? "" : " (разговора нет)"}
      </label>
      <div className="row-actions">
        <button className="btn btn-primary" disabled={busy} onClick={() => void send()}>
          {busy ? "Собираю…" : "Собрать отчёт"}
        </button>
      </div>
      {done && done.sent === true && (
        <p className="notice" role="status">
          Отчёт отправлен разработчику
          {done.path ? (
            <>
              ; копия: <b>{done.path}</b>
            </>
          ) : null}
          .
        </p>
      )}
      {done && done.sent !== true && (
        <p className={done.sent === false ? "warn" : "notice"} role="status">
          {done.sent === false ? <>Отправить не удалось: {done.sendError}. </> : <></>}
          Отчёт сохранён
          {done.path ? (
            <>
              : <b>{done.path}</b>
            </>
          ) : null}{" "}
          — {done.hub ? "отправьте его на сервер сканов или перешлите файл разработчику" : "перешлите файл разработчику"}.{" "}
          <a href={`/api/report/${done.id}`} download={done.name}>
            Скачать {done.name}
          </a>
        </p>
      )}
      {done && done.sent !== true && done.hub && !hubSent?.ok && (
        <div className="row-actions">
          <button className="btn" disabled={busy} onClick={() => void toHub()} title="Отчёт уйдёт с ключом сервера сканов из «Настроек»">
            Отправить на сервер сканов
          </button>
        </div>
      )}
      {hubSent && (
        <p className={hubSent.ok ? "notice" : "error"} role="status">
          {hubSent.text}
        </p>
      )}
      {error && (
        <p className="error" role="alert">
          {error}
        </p>
      )}
    </>
  );
}
