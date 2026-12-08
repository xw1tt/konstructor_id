// Шаблоны пользователя на диске: <dataDir>/templates/<id>/template.json и forms/<файл>. «СБД» — встроенный, не хранится.
import { randomUUID } from "node:crypto";
import { mkdirSync, readFileSync, writeFileSync, readdirSync, rmSync, existsSync, renameSync } from "node:fs";
import { join } from "node:path";
import { PrintOptions } from "@idk/shared/templates";
import { BUILTIN_TEMPLATES, isBuiltinTemplate, UserTemplate, FormRef, validateTemplate, type TemplateDoc, upgradeTemplate } from "@idk/shared/forms/template";
import { UserCatalog, type UserCatalog as UserCatalogType } from "@idk/shared/catalog/model";
import { BUILTIN_CATALOG } from "@idk/shared/catalog/builtin";
import { mergeCatalog, mergeUserCatalog, referencedUserCatalog } from "@idk/shared/catalog/merge";
import { HttpError } from "../http/router.ts";
import { openZip, writeZip, ZipError } from "../zip/zip.ts";

export const NEED_OFFICE_FILE = "Нужен файл Word (.docx, .doc) или Excel (.xlsx, .xls)";

/** Тип формы по содержимому: .docx — есть word/document.xml, .xlsx — xl/workbook.xml. */
export function formType(buf: Uint8Array): "docx" | "xlsx" | null {
  try {
    const z = openZip(buf);
    return z.has("word/document.xml") ? "docx" : z.has("xl/workbook.xml") ? "xlsx" : null;
  } catch (e) {
    if (e instanceof ZipError) return null;
    throw e;
  }
}

export class TemplateStore {
  private root: string;
  constructor(
    dataDir: string,
    private catalog?: { user(): UserCatalogType; save(u: UserCatalogType): void },
  ) {
    this.root = join(dataDir, "templates");
    mkdirSync(this.root, { recursive: true });
  }

  private dir(id: string) {
    if (!/^t-[0-9a-f-]{36}$/.test(id)) throw new HttpError(404, `Шаблон «${id}» не найден`);
    return join(this.root, id);
  }

  list(): UserTemplate[] {
    const own = readdirSync(this.root, { withFileTypes: true })
      .filter((d) => d.isDirectory() && d.name.startsWith("t-"))
      .flatMap((d) => {
        try {
          return [upgradeTemplate(UserTemplate.parse(JSON.parse(readFileSync(join(this.root, d.name, "template.json"), "utf8"))))];
        } catch {
          return [];
        }
      })
      .sort((a, b) => a.name.localeCompare(b.name, "ru"));
    return [...BUILTIN_TEMPLATES, ...own];
  }

  get(id: string): UserTemplate {
    const builtin = BUILTIN_TEMPLATES.find((t) => t.id === id);
    if (builtin) return builtin;
    const f = join(this.dir(id), "template.json");
    if (!existsSync(f)) throw new HttpError(404, `Шаблон «${id}» не найден`);
    return upgradeTemplate(UserTemplate.parse(JSON.parse(readFileSync(f, "utf8"))));
  }

  private write(t: UserTemplate) {
    const d = this.dir(t.id);
    mkdirSync(join(d, "forms"), { recursive: true });
    const tmp = join(d, "template.json.tmp");
    writeFileSync(tmp, JSON.stringify(t, null, 2));
    renameSync(tmp, join(d, "template.json"));
  }

  create(name: string, from?: string): UserTemplate {
    const src = from ? this.get(from) : null;
    const t: UserTemplate = { id: `t-${randomUUID()}`, name: name.trim(), docs: [], print: src?.print ?? PrintOptions.parse({}) };
    const errors = validateTemplate(t);
    if (errors.length) throw new HttpError(422, errors[0]);
    mkdirSync(join(this.dir(t.id), "forms"), { recursive: true });
    if (src) t.docs = src.docs.map((d) => ({ ...d, form: d.form ? this.copyForm(src.id, t.id, d.form) : null })) as TemplateDoc[];
    this.write(t);
    return t;
  }

  private copyForm(from: string, to: string, f: FormRef): FormRef {
    const file = `${randomUUID()}.${f.type}`;
    writeFileSync(join(this.dir(to), "forms", file), this.form(from, f.file));
    return { ...f, file };
  }

  save(id: string, body: { name: string; docs: TemplateDoc[]; print?: UserTemplate["print"] }): UserTemplate {
    if (isBuiltinTemplate(id)) throw new HttpError(400, `Встроенный шаблон «${this.get(id).name}» не меняется — сделайте копию`);
    this.get(id);
    const t = UserTemplate.parse({ id, ...body, print: body.print ?? this.get(id).print });
    const errors = validateTemplate(t);
    if (errors.length) throw new HttpError(422, errors[0]);
    for (const d of t.docs)
      if (d.form && !existsSync(join(this.dir(id), "forms", d.form.file))) throw new HttpError(422, `Нет файла формы «${d.form.original}»`);
    this.write(t);
    return t;
  }

  remove(id: string) {
    if (isBuiltinTemplate(id)) throw new HttpError(400, `Встроенный шаблон «${this.get(id).name}» не удаляется`);
    this.get(id);
    rmSync(this.dir(id), { recursive: true, force: true });
  }

  addForm(id: string, buf: Buffer, original: string): FormRef {
    if (isBuiltinTemplate(id)) throw new HttpError(400, `Встроенный шаблон «${this.get(id).name}» не меняется — сделайте копию`);
    this.get(id);
    const type = formType(buf);
    if (!type) throw new HttpError(422, NEED_OFFICE_FILE);
    const file = `${randomUUID()}.${type}`;
    writeFileSync(join(this.dir(id), "forms", file), buf);
    return { file, type, original };
  }

  form(id: string, file: string): Buffer {
    if (!/^[0-9a-f-]{36}\.(docx|xlsx)$/.test(file)) throw new HttpError(404, "Форма не найдена");
    const f = join(this.dir(id), "forms", file);
    if (!existsSync(f)) throw new HttpError(404, "Форма не найдена");
    return readFileSync(f);
  }

  exportZip(id: string): { name: string; buf: Buffer } {
    const t = this.get(id);
    const forms = t.docs.flatMap((d) => (d.form ? [[`forms/${d.form.file}`, this.form(id, d.form.file)] as [string, Buffer]] : []));
    const files: [string, Buffer | string][] = [["template.json", JSON.stringify(t, null, 2)], ...forms];
    if (this.catalog) {
      const ref = referencedUserCatalog(this.catalog.user(), t.docs);
      if (ref.docs.length || ref.sections.length) files.push(["catalog.json", JSON.stringify(ref, null, 2)]);
    }
    return { name: `${t.name}.idk-template`, buf: writeZip(files) };
  }

  /** replace — id своего шаблона, который заменяется загруженным (0.52.17: «эталон» с сервера сканов):
   *  id остаётся прежним (книги, выбравшие шаблон, его не теряют), имя, документы, формы и оформление — из файла. */
  importZip(buf: Buffer, replace?: string): UserTemplate {
    let files: Map<string, () => Buffer>;
    let src: UserTemplate;
    try {
      files = openZip(buf);
      src = upgradeTemplate(UserTemplate.parse(JSON.parse(files.get("template.json")?.().toString("utf8") ?? "")));
    } catch {
      throw new HttpError(422, "Это не файл шаблона (.idk-template)");
    }
    // Выгруженный встроенный шаблон («СБД», «ТИ», «Камчатка») загружается своей копией — с пометкой в имени.
    const name = BUILTIN_TEMPLATES.some((b) => b.name === src.name) ? `${src.name} (загружен)` : src.name;
    if (replace) {
      if (isBuiltinTemplate(replace)) throw new HttpError(400, "Встроенный шаблон не заменяется");
      this.get(replace);
    }
    const old = replace && existsSync(join(this.dir(replace), "forms")) ? readdirSync(join(this.dir(replace), "forms")) : [];
    const t: UserTemplate = { id: replace ?? `t-${randomUUID()}`, name, docs: [], print: src.print };
    mkdirSync(join(this.dir(t.id), "forms"), { recursive: true });
    t.docs = src.docs.map((d) => {
      if (!d.form) return d;
      const data = files.get(`forms/${d.form.file}`)?.();
      if (!data || formType(data) !== d.form.type) return { ...d, form: null };
      const file = `${randomUUID()}.${d.form.type}`;
      writeFileSync(join(this.dir(t.id), "forms", file), data);
      return { ...d, form: { ...d.form, file } };
    }) as TemplateDoc[];
    // catalog.json: свои документы справочника шаблона добавляются к дополнениям этого компьютера.
    // Битый или конфликтный файл пропускается — шаблон загружается без него.
    if (this.catalog) {
      const raw = files.get("catalog.json")?.().toString("utf8");
      if (raw) {
        try {
          const imported = UserCatalog.parse(JSON.parse(raw));
          const { errors } = mergeCatalog(BUILTIN_CATALOG, imported);
          if (!errors.length) this.catalog.save(mergeUserCatalog(this.catalog.user(), imported));
        } catch {
          /* битый catalog.json не мешает загрузке шаблона */
        }
      }
    }
    this.write(t);
    // Прежние формы заменённого шаблона — после записи нового (оборванная замена оставит лишние файлы, а не пустой шаблон).
    for (const f of old) rmSync(join(this.dir(t.id), "forms", f), { force: true });
    return t;
  }
}
