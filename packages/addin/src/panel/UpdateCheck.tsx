// 0.52.15: «Обновление программы» — проверка последнего опубликованного релиза на GitHub, скачивание и запуск
// мастера установки. Раздача не зависит от Телеграма; черновики релизов программа не видит.
import { useState } from "react";
import { apiGet, apiSend } from "../api.ts";

interface Info {
  current: string;
  latest: string | null;
  newer: boolean;
  notes: string;
  asset: { name: string; size: number } | null;
  page: string;
}

export function UpdateCheck() {
  const [info, setInfo] = useState<Info | null>(null);
  const [busy, setBusy] = useState<"check" | "install" | null>(null);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);

  const check = async () => {
    setBusy("check");
    setMsg(null);
    try {
      setInfo(await apiGet<Info>("/api/update/check"));
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(null);
    }
  };
  const install = async () => {
    setBusy("install");
    setMsg(null);
    try {
      const r = await apiSend<{ version: string }>("POST", "/api/update/install", {});
      setMsg({ text: `Установщик версии ${r.version} скачан и запущен — пройдите мастер установки, затем перезапустите Excel.`, ok: true });
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(null);
    }
  };

  return (
    <>
      <h3 className="tools-title">Обновление программы</h3>
      <div className="row-actions">
        <button className="btn" disabled={busy !== null} onClick={() => void check()}>
          {busy === "check" ? "Проверяю…" : "Проверить обновления"}
        </button>
      </div>
      {info && !info.latest && <p className="muted">Опубликованных версий пока нет.</p>}
      {info && info.latest && !info.newer && <p className="notice">Установлена последняя версия ({info.current}).</p>}
      {info?.newer && (
        <div className="notice" role="status">
          <p>
            Доступна версия <b>{info.latest}</b> (установлена {info.current}).
          </p>
          {info.notes && <pre className="update-notes">{info.notes.slice(0, 3000)}</pre>}
          {info.asset ? (
            <button className="btn btn-primary" disabled={busy !== null} onClick={() => void install()}>
              {busy === "install" ? `Скачиваю ${Math.round(info.asset.size / 1048576)} МБ…` : "Скачать и установить"}
            </button>
          ) : (
            <p className="muted">
              Файла установщика в релизе нет —{" "}
              <a href={info.page} target="_blank" rel="noreferrer">
                откройте страницу релиза
              </a>
              .
            </p>
          )}
        </div>
      )}
      {msg && (
        <p className={msg.ok ? "notice" : "error"} role={msg.ok ? "status" : "alert"}>
          {msg.text}
        </p>
      )}
    </>
  );
}
