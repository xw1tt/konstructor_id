// Ошибка отрисовки панели: React без перехватчика оставляет белый экран. Здесь — текст ошибки, «Перезагрузить»
// и подсказка про «Сообщить о проблеме» (в настройках), чтобы причину было видно.
import { Component, useEffect, useState, type ReactNode } from "react";

/** 0.52.11: необработанная ошибка действия (кнопка «к листу Excel», Excel занят правкой ячейки и т. п.) —
 *  сообщение внизу окна, а не тишина. */
export function UnhandledToast() {
  const [msg, setMsg] = useState("");
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const on = (e: PromiseRejectionEvent) => {
      const r = e.reason as { message?: string } | string | undefined;
      const text = (typeof r === "string" ? r : r?.message) || "Действие не выполнено";
      console.error("Действие:", e.reason);
      setMsg(text.slice(0, 300));
      clearTimeout(timer);
      timer = setTimeout(() => setMsg(""), 8000);
    };
    window.addEventListener("unhandledrejection", on);
    return () => {
      window.removeEventListener("unhandledrejection", on);
      clearTimeout(timer);
    };
  }, []);
  if (!msg) return null;
  return (
    <div className="toast-error" role="alert">
      <span>Не получилось: {msg}</span>
      <button className="btn btn-ghost btn-icon" aria-label="Закрыть" onClick={() => setMsg("")}>
        ✕
      </button>
    </div>
  );
}

export class PanelGuard extends Component<{ children: ReactNode }, { error: Error | null }> {
  state = { error: null as Error | null };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  componentDidCatch(error: Error) {
    console.error("Панель:", error);
  }
  render() {
    const e = this.state.error;
    if (!e)
      return (
        <>
          {this.props.children}
          <UnhandledToast />
        </>
      );
    return (
      <main className="content">
        <h2 className="app-title">Конструктор ИД</h2>
        <p className="error" role="alert">
          Сбой панели: {e.message}
        </p>
        <pre className="muted" style={{ whiteSpace: "pre-wrap", fontSize: 11 }}>
          {(e.stack ?? "").split("\n").slice(0, 6).join("\n")}
        </pre>
        <p>Сделайте снимок этого текста и пришлите разработчику.</p>
        <div className="row-actions">
          <button className="btn btn-primary" onClick={() => location.reload()}>
            Перезагрузить панель
          </button>
          <button className="btn" onClick={() => this.setState({ error: null })}>
            Продолжить
          </button>
        </div>
      </main>
    );
  }
}
