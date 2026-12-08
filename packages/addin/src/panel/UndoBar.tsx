// 0.52.17: «Отменить» в окне программы — кнопка внизу окна и Ctrl+Z (вне полей ввода: там Ctrl+Z — отмена набора).
import { useEffect, useState, useSyncExternalStore } from "react";
import type { BookPort } from "../book/bookPort.ts";
import { undoOf } from "../book/undo.ts";

const editable = (el: Element | null) =>
  !!el && (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement || el instanceof HTMLSelectElement || (el as HTMLElement).isContentEditable);

export function UndoBar({ port, onDone }: { port: BookPort; onDone(): void }) {
  const api = undoOf(port);
  const label = useSyncExternalStore(
    (cb) => api?.subscribe(cb) ?? (() => {}),
    () => api?.label() ?? null,
  );
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);
  const run = async () => {
    if (!api || busy || !api.label()) return;
    setBusy(true);
    setMsg(null);
    try {
      setMsg({ text: `Отменено: ${await api.undo()}`, ok: true });
      onDone();
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(false);
    }
  };
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && e.code === "KeyZ" && !editable(document.activeElement)) {
        e.preventDefault();
        void run();
      }
    };
    window.addEventListener("keydown", key);
    return () => window.removeEventListener("keydown", key);
  });
  useEffect(() => {
    if (!msg?.ok) return;
    const t = setTimeout(() => setMsg(null), 6000);
    return () => clearTimeout(t);
  }, [msg]);
  if (!api || (!label && !msg)) return null;
  return (
    <div className="undo-bar" role="status">
      {msg && <span className={msg.ok ? "undo-ok" : "undo-err"}>{msg.text}</span>}
      {label && (
        <button className="btn btn-small" disabled={busy} onClick={() => void run()} title={`Отменить: ${label} (Ctrl+Z)`}>
          {busy ? "Отменяю…" : `↶ Отменить: ${label}`}
        </button>
      )}
    </div>
  );
}
