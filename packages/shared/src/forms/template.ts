// Шаблон пользователя: имя и документы; у документа форма встроенная (по образцу СБД) или своя (.docx/.xlsx с метками).
import { z } from "zod";
import { ACT_DOC_DEFS, ACT_DOC_KINDS, type ActDocKind } from "../docs/defs.ts";
import { PRINT_KINDS, PROTO_KINDS, type PrintKind, type ProtoKind } from "../acts/schemas.ts";
import { PROTO_DEFS } from "../protocols/defs.ts";
import { PrintOptions } from "../templates.ts";

export const SBD_ID = "sbd";

export const BUILTIN_DOC_LABELS: Record<PrintKind, string> = {
  ...(Object.fromEntries(ACT_DOC_KINDS.map((k) => [k, ACT_DOC_DEFS[k].label])) as Record<ActDocKind, string>),
  ...(Object.fromEntries(PROTO_KINDS.map((k) => [k, PROTO_DEFS[k].code])) as Record<ProtoKind, string>),
};
/** Коды, занятые встроенными документами (номера и виды реестра). */
const RESERVED = ["АОСР", "РИМ", "ВД", "ВОР", "АВК", "КЖ", "ИП", "РП", "РМ", ...PROTO_KINDS.map((k) => PROTO_DEFS[k].code)];

export const FormRef = z.object({ file: z.string().min(1), type: z.enum(["docx", "xlsx"]), original: z.string().default("") });
export type FormRef = z.infer<typeof FormRef>;

export const TemplateDoc = z.discriminatedUnion("kind", [
  z.object({
    kind: z.literal("builtin"),
    doc: z.enum(PRINT_KINDS),
    form: FormRef.nullable().default(null),
    catalog: z.string().optional(),
    works: z.array(z.string()).optional(),
  }),
  z.object({
    kind: z.literal("custom"),
    code: z.string(),
    name: z.string().trim().min(1, "Укажите название документа"),
    form: FormRef.nullable().default(null),
    catalog: z.string().optional(),
    works: z.array(z.string()).optional(),
    scope: z.enum(["act", "kit"]).optional(),
    scan: z.boolean().optional(),
  }),
]);
export type TemplateDoc = z.infer<typeof TemplateDoc>;
/** 0.50: ключ оформления документа со своей формой Word/Excel в print.styles: «form:вид» или «form:код». */
export const formStyleKey = (d: TemplateDoc) => `form:${d.kind === "builtin" ? d.doc : d.code}`;

/** print — настройки печати встроенных документов шаблона (п.4 АОСР: «Исполнительная схема» перед каждой схемой). */
export const UserTemplate = z.object({
  id: z.string().min(1),
  name: z.string(),
  docs: z.array(TemplateDoc),
  print: PrintOptions.prefault({}),
  /** 0.52.8: порядок документов акта в реестре и комплекте (ключи docKey, «schemes», «quality»); нет — по умолчанию. */
  docOrder: z.array(z.string()).optional(),
});
export type UserTemplate = z.infer<typeof UserTemplate>;

export const BUILTIN_SBD: UserTemplate = {
  id: SBD_ID,
  name: "СБД",
  print: { schemeEach: false, formSet: "sbd", forms: {}, kjReserve: 2, kjDecimals: null, blanks: {}, styles: {}, texts: {} },
  docs: (["aosr", "rim", "vd", "vor", "avk", "kj", "ip"] as const).map((doc) => ({ kind: "builtin" as const, doc, form: null })),
};

/** Встроенный шаблон «ТИ» (план 14): формы и нумерация по образцам ООО «Техноинжиниринг». */
export const TI_ID = "ti";
export const BUILTIN_TI: UserTemplate = {
  id: TI_ID,
  name: "ТИ",
  print: { schemeEach: false, formSet: "ti", forms: {}, kjReserve: 2, kjDecimals: null, blanks: {}, styles: {}, texts: {} },
  docs: (["aosr", "rim", "rp", "vd", "kj", "ip"] as const).map((doc) => ({ kind: "builtin" as const, doc, form: null })),
};
/** 0.46: встроенный шаблон «Камчатка» — АОСР, реестр примененных материалов, реестр приложений, ВД и КЖ СКС
 *  по образцам объекта аэропорта Петропавловск-Камчатский. */
export const KAM_ID = "kam";
export const BUILTIN_KAM: UserTemplate = {
  id: KAM_ID,
  name: "Камчатка",
  print: { schemeEach: false, formSet: "kam", forms: {}, kjReserve: 0, kjDecimals: null, blanks: {}, styles: {}, texts: {} },
  docs: (["aosr", "rim", "rp", "vd", "kj"] as const).map((doc) => ({ kind: "builtin" as const, doc, form: null })),
};
/** Встроенные шаблоны (только чтение: не меняются и не удаляются, выгружаются для передачи). */
export const BUILTIN_TEMPLATES = [BUILTIN_SBD, BUILTIN_TI, BUILTIN_KAM];
export const isBuiltinTemplate = (id: string) => BUILTIN_TEMPLATES.some((t) => t.id === id);

/** Ошибки шаблона: имя, коды своих документов (формат, повтор, занятые встроенными). */
export function validateTemplate(t: UserTemplate): string[] {
  const out: string[] = [];
  if (!t.name.trim()) out.push("Укажите имя шаблона");
  const seen = new Set<string>();
  for (const d of t.docs) {
    if (d.kind !== "custom") continue;
    const up = d.code.trim().toUpperCase();
    if (!/^[A-Za-zА-Яа-яЁё0-9]{1,10}$/.test(d.code.trim())) out.push(`Код «${d.code}»: 1–10 букв или цифр`);
    else if (RESERVED.includes(up)) out.push(`Код «${d.code}» занят встроенным документом`);
    else if (seen.has(up)) out.push(`Код «${d.code}» уже есть в шаблоне`);
    seen.add(up);
  }
  return out;
}

/** Подпись документа шаблона (кнопка печати, реестр). */
export const docLabel = (d: TemplateDoc) => (d.kind === "builtin" ? BUILTIN_DOC_LABELS[d.doc] : d.name);

/**
 * Шаблон плана 12 → план 13: свой документ с кодом одного из 16 протоколов и актов (скан или своя форма) становится
 * встроенным; форма пользователя и виды работ сохраняются. Встроенный уже есть — свой удаляется.
 */
export function upgradeTemplate(t: UserTemplate): UserTemplate {
  const docs: TemplateDoc[] = [];
  for (const d of t.docs) {
    if (d.kind !== "custom") {
      docs.push(d);
      continue;
    }
    const kind = PROTO_KINDS.find((k) => PROTO_DEFS[k].code.toUpperCase() === (d.catalog ?? d.code).trim().toUpperCase());
    if (!kind) {
      docs.push(d);
      continue;
    }
    if (t.docs.some((x) => x.kind === "builtin" && x.doc === kind) || docs.some((x) => x.kind === "builtin" && x.doc === kind)) continue;
    docs.push({ kind: "builtin", doc: kind, form: d.form, ...(d.catalog ? { catalog: d.catalog } : {}), ...(d.works ? { works: d.works } : {}) });
  }
  return docs.length === t.docs.length && docs.every((d, i) => d === t.docs[i]) ? t : { ...t, docs };
}

// ---------- 0.52.7: настройки книги поверх шаблона ----------
/** Ключ документа шаблона: вид встроенного или код своего. */
export const docKey = (d: TemplateDoc) => (d.kind === "builtin" ? d.doc : d.code);

/**
 * Состав документов и «Исполнительная схема» в п.4 АОСР — у книги, без копии шаблона: встроенный шаблон («ТИ», «Камчатка»,
 * «СБД») остаётся встроенным и получает исправления новых версий. off — документы шаблона, выключенные для книги;
 * add — встроенные документы, добавленные к шаблону; schemeEach — null: как в шаблоне.
 */
export const BookTemplateOverride = z.object({
  off: z.array(z.string()).default([]),
  add: z.array(z.enum(PRINT_KINDS)).default([]),
  schemeEach: z.boolean().nullable().default(null),
  /** 0.52.8: порядок документов акта в реестре и комплекте (пусто — по умолчанию). */
  order: z.array(z.string()).default([]),
  /** 0.52.10: постоянные тексты документов книги (DOC_TEXTS) — поверх текстов шаблона. */
  texts: z.record(z.string(), z.string()).prefault({}),
});
export type BookTemplateOverride = z.infer<typeof BookTemplateOverride>;
export const BOOK_TEMPLATE_SETTING = "idk.templateBook";

/** Встроенные документы акта, которые можно добавить к любому шаблону у книги (порядок — как в комплекте). */
export const BOOK_ADDABLE: PrintKind[] = (["aosr", "rim", "rp", "vd", "vor", "avk", "kj", "ip"] as const).filter((k) =>
  (PRINT_KINDS as readonly string[]).includes(k),
) as PrintKind[];

export const EMPTY_OVERRIDE: BookTemplateOverride = { off: [], add: [], schemeEach: null, order: [], texts: {} };
export const isEmptyOverride = (o: BookTemplateOverride) =>
  !o.off.length && !o.add.length && o.schemeEach === null && !o.order.length && !Object.keys(o.texts).length;

export function parseBookOverride(raw: string | null): BookTemplateOverride | null {
  if (!raw) return null;
  try {
    return BookTemplateOverride.parse(JSON.parse(raw));
  } catch {
    return null;
  }
}

/** Шаблон, как его видит книга: без выключенных документов, с добавленными, с «Исполнительной схемой» книги. */
export function applyBookOverride(t: UserTemplate, o: BookTemplateOverride | null): UserTemplate {
  if (!o || isEmptyOverride(o)) return t;
  const has = new Set(t.docs.map(docKey));
  const docs: TemplateDoc[] = [
    ...t.docs.filter((d) => !o.off.includes(docKey(d))),
    ...o.add.filter((k) => !has.has(k)).map((doc): TemplateDoc => ({ kind: "builtin", doc, form: null })),
  ];
  const texts = Object.keys(o.texts).length ? { ...t.print.texts, ...o.texts } : t.print.texts;
  const out: UserTemplate = { ...t, docs, print: { ...t.print, texts, ...(o.schemeEach === null ? {} : { schemeEach: o.schemeEach }) } };
  if (!o.order.length) return out;
  out.docOrder = o.order;
  // Кнопки документов акта — в том же порядке, что в реестре.
  const rank = new Map(docOrderOf(out).map((k, i) => [k, i]));
  out.docs = [...docs].sort((a, b) => (rank.get(docKey(a)) ?? 999) - (rank.get(docKey(b)) ?? 999));
  return out;
}

// ---------- 0.52.8: порядок документов акта в реестре и комплекте ----------
/** Строки реестра без своего документа в шаблоне: исполнительные схемы и документы качества материалов. */
export const ORDER_SCHEMES = "schemes";
export const ORDER_QUALITY = "quality";

/** Порядок по умолчанию (как в образцах): ВОР, АОСР, РИМ, РП, ВД, свои, схемы, КЖ, протокол, акты/протоколы, АВК, качество. */
export function defaultDocOrder(t: UserTemplate): string[] {
  const keys = t.docs.filter((d) => !(d.kind === "custom" && d.scope === "kit")).map(docKey);
  const has = (k: string) => keys.includes(k);
  return [
    ...(["vor", "aosr", "rim", "rp", "vd"] as const).filter(has),
    ...t.docs.filter((d) => d.kind === "custom" && d.scope !== "kit").map(docKey),
    ORDER_SCHEMES,
    ...(["kj", "ip"] as const).filter(has),
    ...PROTO_KINDS.filter(has),
    ...(has("avk") ? ["avk"] : []),
    ORDER_QUALITY,
  ];
}

/** Порядок документов акта шаблона: заданный (docOrder) — что из него ещё есть в шаблоне; новые — на своё место по умолчанию. */
export function docOrderOf(t: UserTemplate): string[] {
  const def = defaultDocOrder(t);
  if (!t.docOrder?.length) return def;
  const out = t.docOrder.filter((k, i, a) => def.includes(k) && a.indexOf(k) === i);
  // Нового в заданном порядке нет: после ближайшего предыдущего по умолчанию, иначе перед ближайшим следующим.
  def.forEach((k, i) => {
    if (out.includes(k)) return;
    const prev = def
      .slice(0, i)
      .reverse()
      .find((x) => out.includes(x));
    const next = def.slice(i + 1).find((x) => out.includes(x));
    out.splice(prev ? out.indexOf(prev) + 1 : next ? out.indexOf(next) : out.length, 0, k);
  });
  return out;
}

/** Подпись строки порядка. */
export const orderLabel = (t: UserTemplate, k: string): string =>
  k === ORDER_SCHEMES
    ? "Исполнительные схемы"
    : k === ORDER_QUALITY
      ? "Документы качества материалов"
      : (() => {
          const d = t.docs.find((x) => docKey(x) === k);
          return d ? docLabel(d) : k;
        })();
