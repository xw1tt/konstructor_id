// 0.52.17: общие шаблоны на сервере сканов (или в общей папке) — один «эталонный» набор форм для всех инженеров
// вместо пересылки файлов .idk-template. «Выложить» кладёт текущий шаблон; «Загрузить» берёт его себе, а если свой
// шаблон с тем же именем уже есть — «Обновить» заменяет его, не меняя выбор шаблона в книгах.
import { useEffect, useState } from "react";
import { isBuiltinTemplate, type UserTemplate } from "@idk/shared/forms/template";
import { apiGet, apiSend } from "../api.ts";

interface Shared {
  name: string;
  size: number;
  at: string;
}
const base = (file: string) => file.replace(/\.idk-template$/i, "");
const safe = (name: string) => name.replace(/[\\/:*?"<>|]/g, "_").trim() || "Шаблон";

export function SharedTemplates({
  current,
  list,
  onInstalled,
}: {
  current: UserTemplate;
  list: UserTemplate[];
  onInstalled(t: UserTemplate, replaced: boolean): void;
}) {
  const [state, setState] = useState<{ configured: boolean; items: Shared[] } | null>(null);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);
  const load = () =>
    apiGet<{ configured: boolean; items: Shared[] }>("/api/shared-templates")
      .then(setState)
      .catch((e: Error) => setMsg({ text: e.message, ok: false }));
  useEffect(() => {
    void load();
  }, []);
  if (!state) return msg ? <p className="error">{msg.text}</p> : null;
  if (!state.configured)
    return <p className="muted">Общие шаблоны хранятся на сервере сканов или в общей папке. Настройте их в «Настройках» → «Сканы на всех компьютерах».</p>;

  const run = async (f: () => Promise<string>) => {
    setBusy(true);
    setMsg(null);
    try {
      setMsg({ text: await f(), ok: true });
      await load();
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(false);
    }
  };
  const publish = () =>
    run(async () => {
      const r = await apiSend<{ name: string; where: string }>("POST", "/api/shared-templates/publish", { id: current.id });
      return `Шаблон «${current.name}» выложен ${r.where}. Другие инженеры увидят его здесь же.`;
    });
  const install = (s: Shared) => {
    const mine = list.find((t) => !isBuiltinTemplate(t.id) && safe(t.name) === base(s.name));
    return run(async () => {
      const t = await apiSend<UserTemplate>("POST", "/api/shared-templates/install", { name: s.name, ...(mine ? { replace: mine.id } : {}) });
      onInstalled(t, !!mine);
      return mine ? `Шаблон «${t.name}» обновлён с сервера.` : `Шаблон «${t.name}» загружен.`;
    });
  };
  const published = state.items.some((s) => base(s.name) === safe(current.name));
  return (
    <>
      <div className="tpl-line">
        <button className="btn" disabled={busy} onClick={() => void publish()} title="Положить текущий шаблон с формами на сервер сканов для других инженеров">
          {published ? `Обновить «${current.name}» на сервере` : `Выложить «${current.name}»`}
        </button>
      </div>
      {state.items.length === 0 ? (
        <p className="muted">На сервере пока нет шаблонов.</p>
      ) : (
        <ul className="shared-tpl-list">
          {state.items.map((s) => {
            const mine = list.some((t) => !isBuiltinTemplate(t.id) && safe(t.name) === base(s.name));
            return (
              <li key={s.name}>
                <b>{base(s.name)}</b> <span className="muted">от {new Date(s.at).toLocaleString("ru-RU", { dateStyle: "short", timeStyle: "short" })}</span>{" "}
                <button className="btn btn-small" disabled={busy} onClick={() => void install(s)}>
                  {mine ? "Обновить у себя" : "Загрузить"}
                </button>
              </li>
            );
          })}
        </ul>
      )}
      {msg && (
        <p className={msg.ok ? "notice" : "error"} role="status">
          {msg.text}
        </p>
      )}
    </>
  );
}
