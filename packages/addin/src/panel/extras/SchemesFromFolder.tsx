// 0.52.16: «Схемы из папки» — исполнительные схемы (PDF/картинки из AutoCAD) пачкой: программа находит файлы
// в папке, по правилу имени определяет акт, пользователь проверяет список, отмеченные добавляются в «Схемы» со сканом.
import { useState } from "react";
import { column } from "@idk/shared/workbook/schema";
import { cellText } from "@idk/shared/workbook/values";
import type { Book } from "@idk/shared/workbook/records";
import { scanLink } from "@idk/shared/library/model";
import { matchSchemeFiles, SCHEME_RULES, type SchemeRule } from "@idk/shared/acts/schemeFiles";
import type { BookPort } from "../../book/bookPort.ts";
import { apiSend } from "../../api.ts";

type Item = { path: string; act: string; on: boolean };
/** «Папка сканов» объекта: несколько — через «;». */
const scanFolders = (s: string) =>
  s
    .split(/[;\n]/)
    .map((x) => x.trim())
    .filter(Boolean);
const FOLDER_KEY = "idk.schemeFolder",
  RULE_KEY = "idk.schemeRule";
const stored = (k: string) => {
  try {
    return localStorage.getItem(k) ?? "";
  } catch {
    return "";
  }
};
const store = (k: string, v: string) => {
  try {
    localStorage.setItem(k, v);
  } catch {
    /* без хранилища — до закрытия окна */
  }
};

export function SchemesFromFolder({ port, book, onDone }: { port: BookPort; book: Book; onDone(): void }) {
  const [open, setOpen] = useState(false);
  const [folder, setFolder] = useState(() => stored(FOLDER_KEY) || scanFolders(cellText(book.object.scanFolder ?? null))[0] || "");
  const [rule, setRule] = useState<SchemeRule>(() => (SCHEME_RULES.some((r) => r.id === stored(RULE_KEY)) ? (stored(RULE_KEY) as SchemeRule) : "auto"));
  const [items, setItems] = useState<Item[] | null>(null);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);
  const acts = (book.tables["Акты"] ?? []).map((r) => cellText(r.v.baseNumber)).filter(Boolean);
  const [root, setRoot] = useState("");

  const find = async () => {
    setBusy(true);
    setMsg(null);
    store(FOLDER_KEY, folder);
    store(RULE_KEY, rule);
    try {
      const r = await apiSend<{ folder: string; files: { path: string }[] }>("POST", "/api/files/list-folder", { folder });
      setRoot(r.folder);
      // Уже привязанные схемы (то же имя файла в «Скане») — не предлагать.
      const have = new Set((book.tables["Схемы"] ?? []).map((x) => cellText(x.v.file).toLowerCase()).filter(Boolean));
      const files = r.files.filter((f) => !have.has(f.path.split("/").pop()!.toLowerCase()));
      const m = matchSchemeFiles(files, acts, rule);
      setItems(files.map((f, i) => ({ path: f.path, act: m[i] ?? "", on: !!m[i] })));
      if (!files.length) setMsg({ text: r.files.length ? "Все файлы этой папки уже в «Схемах»." : "В папке нет PDF, JPG или PNG.", ok: true });
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(false);
    }
  };

  const add = async () => {
    const chosen = (items ?? []).filter((i) => i.on && i.act);
    if (!chosen.length) return;
    setBusy(true);
    setMsg(null);
    try {
      const { items: saved } = await apiSend<{ items: ({ ok: true; id: number; sha256: string; name: string } | { ok: false; message: string })[] }>(
        "POST",
        "/api/files/import",
        { folder: root, paths: chosen.map((c) => c.path) },
      );
      const H = (k: string) => column("Схемы", k).header;
      const ok = chosen.flatMap((c, i) => {
        const s = saved[i];
        return s && s.ok ? [{ c, s }] : [];
      });
      const failed = saved.filter((s): s is { ok: false; message: string } => !s.ok);
      if (ok.length) {
        const at = (await port.read("Схемы"))?.rows.length ?? 0;
        const first = await port.insert(
          "Схемы",
          at,
          ok.map(({ c, s }) => {
            const base = s.name.replace(/\.[^.]+$/, "");
            return { [H("act")]: c.act, [H("kind")]: "Схема", [H("number")]: base, [H("name")]: base, [H("file")]: s.name };
          }),
        );
        for (const [i, { s }] of ok.entries()) await port.write("Схемы", first + i, {}, { [H("file")]: scanLink(location.origin, s) });
      }
      setItems((prev) => (prev ?? []).filter((x) => !ok.some(({ c }) => c === x)));
      setMsg({
        text:
          `Добавлено схем: ${ok.length}.` +
          (failed.length ? ` Не добавлены: ${failed.map((f) => f.message).join("; ")}` : " Проверьте номера и наименования в «Схемах»."),
        ok: !failed.length,
      });
      onDone();
    } catch (e) {
      setMsg({ text: (e as Error).message, ok: false });
    } finally {
      setBusy(false);
    }
  };

  if (!open)
    return (
      <button className="btn" onClick={() => setOpen(true)} title="Найти схемы в папке и привязать к актам пачкой">
        Схемы из папки…
      </button>
    );
  const n = (items ?? []).filter((i) => i.on && i.act).length;
  return (
    <section className="sff">
      <header className="sff-head">
        <strong>Схемы из папки</strong>
        <button className="btn btn-ghost btn-icon" onClick={() => setOpen(false)} aria-label="Закрыть">
          ×
        </button>
      </header>
      <div className="sff-form">
        <label>
          <span className="muted">Папка со схемами (с подпапками)</span>
          <input className="mono" value={folder} placeholder="D:\Объект\Схемы" onChange={(e) => setFolder(e.target.value)} />
        </label>
        <label>
          <span className="muted">Как определить акт</span>
          <select value={rule} onChange={(e) => setRule(e.target.value as SchemeRule)}>
            {SCHEME_RULES.map((r) => (
              <option key={r.id} value={r.id}>
                {r.label}
              </option>
            ))}
          </select>
        </label>
        <button className="btn" disabled={busy || !folder.trim()} onClick={() => void find()}>
          {busy && !items ? "Ищу…" : "Найти файлы"}
        </button>
      </div>
      {items && items.length > 0 && (
        <>
          <table className="sff-table">
            <thead>
              <tr>
                <th />
                <th>Файл</th>
                <th>Акт</th>
              </tr>
            </thead>
            <tbody>
              {items.map((it, i) => (
                <tr key={it.path}>
                  <td>
                    <input
                      type="checkbox"
                      checked={it.on}
                      aria-label={`Добавить ${it.path}`}
                      onChange={(e) => setItems(items.map((x, k) => (k === i ? { ...x, on: e.target.checked } : x)))}
                    />
                  </td>
                  <td className="mono">{it.path}</td>
                  <td>
                    <select value={it.act} onChange={(e) => setItems(items.map((x, k) => (k === i ? { ...x, act: e.target.value, on: !!e.target.value } : x)))}>
                      <option value="">— не определён —</option>
                      {acts.map((a) => (
                        <option key={a} value={a}>
                          {a}
                        </option>
                      ))}
                    </select>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="row-actions">
            <button className="btn btn-primary" disabled={busy || !n} onClick={() => void add()}>
              {busy ? "Добавляю…" : `Добавить отмеченные (${n})`}
            </button>
          </div>
        </>
      )}
      {msg && (
        <p className={msg.ok ? "notice" : "error"} role={msg.ok ? "status" : "alert"}>
          {msg.text}
        </p>
      )}
    </section>
  );
}
