// 0.52.10: постоянные тексты документов — правятся в «Шаблоны» → «Тексты документов» (и помощником), хранятся в книге.
// Пусто — текст по умолчанию набора форм. В тексте — подстановки в фигурных скобках ({РИМ}, {ВД}).
import type { FormSet } from "../templates.ts";
import { ACT_DOC_DEFS } from "./defs.ts";

export interface DocTextDef {
  key: string;
  /** Где текст в документе. */
  label: string;
  /** Подстановки, которые можно вставить в текст. */
  vars: string[];
  def(set: FormSet): string;
}

/** «ведомости смонтированного …» в п.3 — по наименованию ВД набора (раньше у всех наборов — как у «СБД»). */
const vdGenitive = (set: FormSet) =>
  set === "ti" ? "ведомости смонтированного электрооборудования и материалов" : "ведомости смонтированного оборудования, технических средств и материалов";

export const DOC_TEXTS: DocTextDef[] = [
  {
    key: "aosr.p3",
    label: "АОСР, п.3 — материалы ссылкой на реестр (материалов больше 5)",
    vars: ["{РИМ}", "{ВД}"],
    def: (set) => (set === "kam" ? "Согласно реестра примененных материалов" : `Согласно реестру использованных материалов {РИМ}, ${vdGenitive(set)} {ВД}`),
  },
  {
    key: "aosr.p4",
    label: "АОСР, п.4 — приложения ссылкой на реестр приложений («ТИ» и «Камчатка», приложений больше 5)",
    vars: [],
    def: () => "Согласно реестру приложений",
  },
  {
    key: "name.vd",
    label: "Наименование ведомости смонтированного оборудования (строка реестра ИД и реестра приложений)",
    vars: [],
    def: (set) => ACT_DOC_DEFS.vd.name(set, { aosrNo: "", date: "", works: "" }),
  },
];

/** Текст документа: свой (из настроек) или по умолчанию набора; подстановки — значениями. */
export function docText(texts: Record<string, string> | undefined, key: string, set: FormSet, vars: Record<string, string> = {}): string {
  const def = DOC_TEXTS.find((d) => d.key === key);
  const raw = texts?.[key]?.trim() || def?.def(set) || "";
  return raw.replace(/\{([^{}]+)\}/g, (m, name: string) => (name in vars ? vars[name] : m)).replace(/\s+/g, " ").trim();
}
