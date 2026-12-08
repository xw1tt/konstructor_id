// Шаблон книги: id шаблона (встроенный «sbd» или шаблон пользователя с сервера); выбор хранится в настройках книги.
// Встроенные документы печатаются по формам СБД при любом шаблоне; свои формы — через /api/form-jobs.
import { z } from "zod";
import type { TableStore } from "./workbook/store.ts";
import { BlankSettings } from "./blanks.ts";
import { DocStyle } from "./docStyle.ts";

export type TemplateCode = string;
export const DEFAULT_TEMPLATE: TemplateCode = "sbd";
const KEY = "idk.template";

export async function loadTemplate(store: TableStore): Promise<TemplateCode> {
  const v = await store.setting(KEY);
  return v?.trim() ? v.trim() : DEFAULT_TEMPLATE;
}

export async function saveTemplate(store: TableStore, code: TemplateCode): Promise<void> {
  await store.setSetting(KEY, code);
}

/** Настройки печати книги (меню «Шаблоны ▾»). schemeEach — «Исполнительная схема» перед каждой схемой п.4 АОСР
 *  (по умолчанию — только перед первой из подряд идущих, как в образце СБД). */
export const FORM_SETS = ["sbd", "ti", "kam"] as const;
export type FormSet = (typeof FORM_SETS)[number];
export const FORM_SET_LABELS: Record<FormSet, string> = { sbd: "СБД", ti: "ТИ", kam: "Камчатка" };
/** 0.46: набор «Камчатка» — формы ООО «Техноинжиниринг» для объекта аэропорта Петропавловск-Камчатский: как «ТИ»
 *  (нумерация от номера акта, шапки ВД и КЖ, реестры с документами качества), со своими РП, РМ и КЖ. */
export const tiLike = (s: FormSet | undefined): boolean => !!s && s !== "sbd";
/** Документы, у которых есть встроенные варианты форм (план 14). */
export const FORM_DOCS = ["vd", "rim", "kj", "registry"] as const;
export type FormDoc = (typeof FORM_DOCS)[number];

/** formSet — набор форм и нумерации; forms — форма документа вопреки набору; kjReserve — запас в КЖ «ТИ», %;
 *  kjDecimals — знаков после запятой в итогах и строках марок КЖ «ТИ» (null — как посчитано, запас — до целого);
 *  styles — оформление документа (0.33); blanks — настройки бланков: скрытые графы и блоки, свои заголовки граф (ключ — «вид:набор», у протоколов — вид). */
export const PrintOptions = z.object({
  schemeEach: z.boolean().default(false),
  formSet: z.enum(FORM_SETS).default("sbd"),
  forms: z
    .object(
      Object.fromEntries(FORM_DOCS.map((d) => [d, z.enum(FORM_SETS).optional()])) as Record<
        FormDoc,
        z.ZodOptional<z.ZodEnum<{ sbd: "sbd"; ti: "ti"; kam: "kam" }>>
      >,
    )
    .prefault({}),
  kjReserve: z.number().min(0).max(100).default(2),
  kjDecimals: z.number().int().min(0).max(3).nullable().default(null),
  blanks: z.record(z.string(), BlankSettings).prefault({}),
  /** 0.33: оформление документов (шрифт, размеры, поля…), ключ — как у бланков. */
  styles: z.record(z.string(), DocStyle).prefault({}),
  /** 0.52.10: постоянные тексты документов (ключи — DOC_TEXTS), пусто — по умолчанию набора. */
  texts: z.record(z.string(), z.string()).prefault({}),
});
export type PrintOptions = z.infer<typeof PrintOptions>;
const OPTIONS_KEY = "idk.print";

export async function loadPrintOptions(store: TableStore): Promise<PrintOptions> {
  try {
    return PrintOptions.parse(JSON.parse((await store.setting(OPTIONS_KEY)) ?? "{}"));
  } catch {
    return PrintOptions.parse({});
  }
}

export async function savePrintOptions(store: TableStore, o: PrintOptions): Promise<void> {
  await store.setSetting(OPTIONS_KEY, JSON.stringify(o));
}
