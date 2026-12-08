// 0.29.3: отчёт «Сообщить о проблеме» — разработчику в Телеграм (бот).
// 0.52.14: только из переменных IDK_TG_TOKEN / IDK_TG_CHAT (сборка разработчика). В установщик токен не кладётся:
// установщик публичный, токен из него доступен любому. telegram.json больше не читается.

export interface TgConfig {
  token: string;
  chatId: string;
}

/** Настройка бота из переменных окружения; без них — отправки нет (отчёт сохраняется на компьютере). */
export function telegramConfig(): TgConfig | null {
  const env = { token: process.env.IDK_TG_TOKEN ?? "", chatId: process.env.IDK_TG_CHAT ?? "" };
  return env.token && env.chatId ? env : null;
}

const TG_TIMEOUT_MS = 30_000;

/** Сообщение (до 4096 знаков) и архив документом. Ошибка — понятным текстом (сеть, блокировка, токен). */
export async function sendTelegram(cfg: TgConfig, text: string, file: { name: string; data: Buffer }, fetchImpl: typeof fetch = fetch): Promise<void> {
  const api = (m: string) => `https://api.telegram.org/bot${cfg.token}/${m}`;
  const call = async (m: string, body: FormData | string, json = false) => {
    let res: Response;
    try {
      res = await fetchImpl(api(m), {
        method: "POST",
        body,
        signal: AbortSignal.timeout(TG_TIMEOUT_MS),
        ...(json ? { headers: { "content-type": "application/json" } } : {}),
      });
    } catch (e) {
      throw new Error(`нет связи с Телеграмом (${(e as Error).message}) — возможно, он недоступен в сети компании`, { cause: e });
    }
    const o = (await res.json().catch(() => ({}))) as { ok?: boolean; description?: string };
    if (!res.ok || !o.ok) throw new Error(`Телеграм ответил: ${o.description ?? res.status}`);
  };
  const msg = text.length > 4000 ? `${text.slice(0, 4000)}\n… (полностью — в архиве)` : text;
  await call("sendMessage", JSON.stringify({ chat_id: cfg.chatId, text: msg, disable_web_page_preview: true }), true);
  const form = new FormData();
  form.set("chat_id", cfg.chatId);
  form.set("document", new Blob([new Uint8Array(file.data)], { type: "application/zip" }), file.name);
  await call("sendDocument", form);
}
