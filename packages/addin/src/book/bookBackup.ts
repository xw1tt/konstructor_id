// 0.52.16: резервная копия открытой книги Excel — файл книги целиком (Office.js getFileAsync, частями по 4 МБ)
// на сервер в папку копий. Сохраняется последнее сохранённое состояние книги вместе с несохранёнными правками.
import { apiGet } from "../api.ts";

declare const Office: any;
declare const Excel: any;

export interface BackupResult {
  folder: string;
  file: string;
  path: string;
  size: number;
}
export interface BackupList {
  folder: string;
  items: { file: string; size: number }[];
  today: boolean;
}

const SLICE = 4 * 1024 * 1024;

/** Имя открытой книги (Объект.xlsx). */
export async function workbookName(): Promise<string> {
  try {
    return await Excel.run(async (ctx: any) => {
      ctx.workbook.load("name");
      await ctx.sync();
      return String(ctx.workbook.name ?? "");
    });
  } catch {
    return "";
  }
}

/** Файл книги байтами. */
function bookBytes(): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    if (typeof Office === "undefined" || !Office.context?.document?.getFileAsync)
      return reject(new Error("Копия книги делается в Excel (панель «Конструктор ИД»)"));
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: SLICE }, (r: any) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(`Excel не отдал файл книги: ${r.error?.message ?? "ошибка"}`));
      const file = r.value;
      const parts: Uint8Array[] = new Array(file.sliceCount);
      let got = 0;
      const fail = (m: string) => {
        file.closeAsync();
        reject(new Error(m));
      };
      const next = (i: number) =>
        file.getSliceAsync(i, (s: any) => {
          if (s.status !== Office.AsyncResultStatus.Succeeded) return fail(`Excel не отдал часть файла книги: ${s.error?.message ?? "ошибка"}`);
          parts[i] = new Uint8Array(s.value.data);
          got++;
          if (got === file.sliceCount) {
            file.closeAsync();
            const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
            let at = 0;
            for (const p of parts) {
              out.set(p, at);
              at += p.length;
            }
            resolve(out);
          } else next(i + 1);
        });
      next(0);
    });
  });
}

/** Копия книги сейчас. */
export async function backupBook(): Promise<BackupResult> {
  const name = await workbookName();
  const bytes = await bookBytes();
  const ext = /\.xlsm$/i.test(name) ? "xlsm" : "xlsx";
  let res: Response;
  try {
    res = await fetch(`/api/book-backup?name=${encodeURIComponent(name)}&ext=${ext}`, {
      method: "POST",
      headers: { "content-type": "application/octet-stream" },
      body: bytes as BodyInit,
    });
  } catch {
    throw new Error("Сервер не запущен");
  }
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error ?? `Ошибка сервера (${res.status})`);
  return data as BackupResult;
}

export const backupList = async (name?: string) => apiGet<BackupList>(`/api/book-backup?name=${encodeURIComponent(name ?? (await workbookName()))}`);

/** Раз в день: копии за сегодня нет — делается (панель при открытии книги). Ошибки — молча, это фоновая работа. */
export async function dailyBookBackup(): Promise<BackupResult | null> {
  try {
    if ((await backupList()).today) return null;
    return await backupBook();
  } catch {
    return null;
  }
}
