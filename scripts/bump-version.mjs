#!/usr/bin/env node
// 0.52.18: поднять версию во всех местах сразу (CLAUDE.md, «После каждой сессии правок»).
// npm run bump            — patch: 0.52.17 → 0.52.18
// npm run bump -- 0.53.0  — указанная версия
// Меняет: manifest.xml, build-installer.mjs, README.md, «Инструкция пользователя.md» (версия и дата) и добавляет
// пустой раздел «X · дата» в начало «Изменения.md» (если его ещё нет) — его нужно заполнить.
import { readFileSync, writeFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const p = (...x) => join(root, ...x);
const read = (f) => readFileSync(f, "utf8");

const manifest = p("packages", "addin", "manifest.xml");
const cur = read(manifest).match(/<Version>(\d+)\.(\d+)\.(\d+)\.0<\/Version>/);
if (!cur) throw new Error("В manifest.xml не найдена <Version>X.Y.Z.0</Version>");
const old = `${cur[1]}.${cur[2]}.${cur[3]}`;
const next = process.argv[2] ?? `${cur[1]}.${cur[2]}.${Number(cur[3]) + 1}`;
if (!/^\d+\.\d+\.\d+$/.test(next)) throw new Error(`Версия — X.Y.Z, а не «${next}»`);
const d = new Date();
const date = `${String(d.getDate()).padStart(2, "0")}.${String(d.getMonth() + 1).padStart(2, "0")}.${d.getFullYear()}`;

const edits = [
  [manifest, /<Version>\d+\.\d+\.\d+\.0<\/Version>/, `<Version>${next}.0</Version>`],
  [p("scripts", "build-installer.mjs"), /process\.argv\[3\] \?\? "\d+\.\d+\.\d+"/, `process.argv[3] ?? "${next}"`],
  [p("README.md"), /Версия \d+\.\d+\.\d+:/, `Версия ${next}:`],
  [p("docs", "Инструкция пользователя.md"), /Версия \d+\.\d+\.\d+ · \d{2}\.\d{2}\.\d{4}/, `Версия ${next} · ${date}`],
];
for (const [file, re, to] of edits) {
  const s = read(file);
  if (!re.test(s)) throw new Error(`Не найдено место версии в ${file}`);
  writeFileSync(file, s.replace(re, to));
}
const changes = p("docs", "Изменения.md");
const log = read(changes);
if (!log.includes(`## ${next} · `)) {
  const at = log.indexOf("\n## ");
  if (at < 0) throw new Error("В «Изменения.md» нет разделов «## X · дата»");
  writeFileSync(changes, `${log.slice(0, at + 1)}## ${next} · ${date}\n\n- \n\n${log.slice(at + 1)}`);
}
console.log(`Версия: ${old} → ${next} (${date}). Заполните раздел ${next} в docs/Изменения.md.`);
