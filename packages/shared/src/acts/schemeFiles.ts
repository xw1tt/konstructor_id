// 0.52.16: исполнительные схемы из папки — к какому акту относится файл. Правило имени настраивается:
// «номер акта в имени файла», «папка = акт» или «сначала папка, потом имя». Номер ищется целым словом
// (границы — не буквы и не цифры), полный или короткий (как в окне); при нескольких совпадениях — самый длинный.
import { shortNumbers } from "./overview.ts";

export type SchemeRule = "auto" | "name" | "folder";
export const SCHEME_RULES: { id: SchemeRule; label: string }[] = [
  { id: "auto", label: "Сначала папка, потом имя файла" },
  { id: "name", label: "Номер акта в имени файла" },
  { id: "folder", label: "Папка = акт (номер акта в имени папки)" },
];

const norm = (s: string) =>
  s
    .toLowerCase()
    .replace(/ё/g, "е")
    .replace(/^№\s*/, "")
    .replace(/[\s_]+/g, " ")
    .trim();
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Номер целым словом: слева и справа не буква и не цифра. */
const contains = (text: string, num: string) => !!num && new RegExp(`(^|[^\\p{L}\\p{N}])${esc(num)}($|[^\\p{L}\\p{N}])`, "u").test(text);

export interface SchemeFile {
  /** Путь от папки схем, через «/». */
  path: string;
}

/** Акт для каждого файла (null — не определён).
 *  Полный номер надёжнее короткого: короткий («1», «12») легко совпадает со «Этаж 1» или «Секция 12».
 *  Поэтому короткий номер в имени папки засчитывается, только если папка — это сам номер («12», «Акт 12», «№ 12»),
 *  а в режиме «авто» полный номер в имени файла важнее короткого в папке. */
export function matchSchemeFiles(files: SchemeFile[], acts: string[], rule: SchemeRule): (string | null)[] {
  const short = shortNumbers(acts);
  const full = acts.map((a) => ({ act: a, f: norm(a) })).filter((x) => x.f);
  const shortForms = acts.map((a) => ({ act: a, f: norm(short.get(a) ?? a) })).filter((x) => x.f && !full.some((y) => y.f === x.f && y.act === x.act));
  const longest = (text: string, forms: { act: string; f: string }[]) => {
    let hit: { act: string; f: string } | null = null;
    for (const x of forms) if (contains(text, x.f) && (!hit || x.f.length > hit.f.length)) hit = x;
    return hit?.act ?? null;
  };
  const bareFolder = (s: string) =>
    s
      .replace(/^(акт|№)\s*/, "")
      .replace(/^№\s*/, "")
      .trim();
  return files.map(({ path }) => {
    const parts = path.split("/").map(norm);
    const name = parts.pop()!.replace(/\.[^.]+$/, "");
    const inFolders = (pick: (part: string) => string | null) => {
      for (let i = parts.length - 1; i >= 0; i--) {
        const a = pick(parts[i]!);
        if (a) return a;
      }
      return null;
    };
    const folderFull = () => inFolders((p) => longest(p, full));
    const folderShort = () => inFolders((p) => shortForms.find((x) => x.f === bareFolder(p))?.act ?? null);
    const nameFull = () => longest(name, full);
    const nameShort = () => longest(name, shortForms);
    if (rule === "folder") return folderFull() ?? folderShort();
    if (rule === "name") return nameFull() ?? nameShort();
    return folderFull() ?? nameFull() ?? folderShort() ?? nameShort();
  });
}
