// 0.52.16: «Резервные копии книги» — копия файла книги Excel по кнопке; сама — раз в день при открытии книги в Excel.
import { useEffect, useState } from "react";
import type { BookPort } from "../book/bookPort.ts";
import type { BackupList } from "../book/bookBackup.ts";

const nice = (f: string) => f.replace(/^(\d{4})-(\d{2})-(\d{2}) (\d{2})-(\d{2}).*/, "$3.$2.$1 $4:$5");

export function BookBackups({ port }: { port: BookPort }) {
  const [info, setInfo] = useState<BackupList | null>(null);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);
  const load = () =>
    port
      .backupInfo()
      .then(setInfo)
      .catch(() => setInfo(null));
  useEffect(() => {
    void load();
  }, [port]);
  const run = async () => {
    setBusy(true);
    setMsg(null);
    try {
      const r = await port.backupBook();
      setMsg({ text: `Копия сохранена: ${r.path}`, ok: true });
      void load();
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(false);
    }
  };
  return (
    <>
      <h3 className="tools-title">Резервные копии книги</h3>
      <p className="muted">
        Копия файла книги Excel — сама раз в день при открытии книги и по кнопке перед большими правками. Хранятся 30 последних
        {info ? (
          <>
            {" "}
            в папке <span className="mono">{info.folder}</span>
          </>
        ) : null}
        .
      </p>
      <div className="row-actions">
        <button className="btn" disabled={busy} onClick={() => void run()}>
          {busy ? "Копирую…" : "Сделать копию сейчас"}
        </button>
      </div>
      {info && info.items.length > 0 && (
        <p className="muted">
          Последние:{" "}
          {info.items
            .slice(0, 5)
            .map((i) => `${nice(i.file)} (${Math.max(1, Math.round(i.size / 1024))} КБ)`)
            .join(", ")}
        </p>
      )}
      {msg && (
        <p className={msg.ok ? "notice" : "error"} role={msg.ok ? "status" : "alert"}>
          {msg.text}
        </p>
      )}
    </>
  );
}
