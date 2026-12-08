// 0.52.18: ключи нейросетей (ai.json) и ключ сервера сканов (hub.json) на диске — зашифрованными средствами Windows
// (DPAPI, «для текущего пользователя»): скопированный файл на другом компьютере или под другим пользователем
// не расшифровывается. Не Windows (разработка, тесты) — как есть. Шифрование не удалось — ключ сохраняется как
// раньше, открытым текстом (лучше работающая программа, чем потерянный ключ); такой ключ зашифруется при следующем сохранении.
import { execFileSync } from "node:child_process";
import { logError } from "./diag/log.ts";

export const SEALED = "dpapi:";

export interface Sealer {
  seal(plain: Buffer): Buffer;
  open(sealed: Buffer): Buffer;
}

const PS = (op: "Protect" | "Unprotect") =>
  `Add-Type -AssemblyName System.Security;$i=[Convert]::FromBase64String([Console]::In.ReadToEnd().Trim());` +
  `[Convert]::ToBase64String([System.Security.Cryptography.ProtectedData]::${op}($i,$null,'CurrentUser'))`;

function powershellDpapi(): Sealer {
  const run = (op: "Protect" | "Unprotect", data: Buffer) =>
    Buffer.from(
      execFileSync("powershell", ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", PS(op)], {
        input: data.toString("base64"),
        windowsHide: true,
        timeout: 30_000,
      })
        .toString()
        .trim(),
      "base64",
    );
  return { seal: (b) => run("Protect", b), open: (b) => run("Unprotect", b) };
}

let current: Sealer | null | undefined;
/** Для тестов: свой «шифровальщик» (null — без шифрования). */
export function setSealer(s: Sealer | null | undefined) {
  current = s;
  cache.clear();
  sealedOf.clear();
}
const sealer = () => (current === undefined ? (current = process.platform === "win32" && !process.env.IDK_NO_DPAPI ? powershellDpapi() : null) : current);

// Расшифровка запускает PowerShell — результат запоминается (файлы перечитываются при каждом обращении).
const cache = new Map<string, string>();
/** Обратно: открытый ключ → уже зашифрованный (повторное сохранение не запускает PowerShell). */
const sealedOf = new Map<string, string>();

/** Шифрование доступно (Windows) — прежние открытые ключи стоит перезаписать зашифрованными. */
export const canSeal = () => !!sealer();
/** Отложенно, чтобы не задерживать запуск сервера. */
export function later(fn: () => void) {
  if (!canSeal()) return;
  setTimeout(() => {
    try {
      fn();
    } catch (e) {
      logError("secret:migrate", e);
    }
  }, 3000).unref();
}

/** Ключ для записи в файл: «dpapi:…» или как есть, если шифровать нечем. Пустой — пустой. */
export function sealSecret(plain: string): string {
  if (!plain || plain.startsWith(SEALED)) return plain;
  const known = sealedOf.get(plain);
  if (known) return known;
  const s = sealer();
  if (!s) return plain;
  try {
    const out = SEALED + s.seal(Buffer.from(plain, "utf8")).toString("base64");
    // Проверка: зашифрованное читается обратно — иначе храним как раньше.
    if (openSecret(out) !== plain) throw new Error("расшифровка не совпала");
    sealedOf.set(plain, out);
    return out;
  } catch (e) {
    logError("secret:seal", e);
    return plain;
  }
}

/** Ключ из файла. Зашифрованный не на этом компьютере (или другим пользователем) — "" (нужно ввести заново). */
export function openSecret(stored: string): string {
  if (!stored.startsWith(SEALED)) return stored;
  const hit = cache.get(stored);
  if (hit !== undefined) return hit;
  const s = sealer();
  if (!s) return "";
  try {
    const plain = s.open(Buffer.from(stored.slice(SEALED.length), "base64")).toString("utf8");
    cache.set(stored, plain);
    sealedOf.set(plain, stored);
    return plain;
  } catch (e) {
    // Не запоминаем: сбой мог быть случайным (PowerShell не успел) — следующее обращение попробует снова.
    logError("secret:open", e);
    return "";
  }
}
