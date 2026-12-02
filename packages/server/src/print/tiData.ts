// План 14: данные форм набора «ТИ» (ВД, РМ, РП и шапка КЖ) из пакета акта — по образцам ООО «Техноинжиниринг».
import { docText } from "@idk/shared/docs/texts";
import type { ActBundle } from "@idk/shared/workbook/bundle";
import type { RoleCode } from "@idk/shared/roles";
import { qualityDocLabel } from "@idk/shared/roles";
import { activeRepresentatives } from "@idk/shared/rules";
import { docNumberFor, formatNumber, MONTHS_GEN, withNo } from "@idk/shared/acts/format";
import { rimDocOrder, vorTotals, SIGN_LABELS } from "@idk/shared/acts/rows";
import type { FormSet } from "@idk/shared/templates";
import { KAM_NAMES, TI_NAMES } from "@idk/shared/docs/defs";

/** Подписи ролей в формах «ТИ» (как в образцах). */
export const TI_SIGN_LABELS: Partial<Record<RoleCode, string>> = {
  developer_control:
    "Представитель застройщика, технического заказчика, лица, ответственного за эксплуатацию здания, сооружения, или регионального оператора по вопросам строительного контроля:",
  builder: "Представитель лица, осуществляющего строительство, реконструкцию, капитальный ремонт:",
  builder_control: "Представитель лица, осуществляющего строительство, реконструкцию, капитальный ремонт, по вопросам строительного контроля:",
  designer: "Представитель лица, осуществляющего подготовку проектной документации:",
  performer: "Представитель лица, выполнившего работы, подлежащие освидетельствованию:",
};
const ROLES: RoleCode[] = ["developer_control", "builder", "builder_control", "designer", "performer"];

export interface TiHeader {
  contractor: string;
  city: string;
  sectionName: string;
  sectionCode: string;
  customer: string;
  object: string;
  day: string;
  month: string;
  year: string;
}
export interface TiSign {
  label: string;
  names: string[];
}
export interface TiData {
  header: TiHeader;
  aosrNumber: string;
  actDate: string;
  vdNumber: string;
  rmNumber: string;
  rpNumber: string;
  vd: { n: number; name: string; type: string; quantity: string; unit: string }[];
  /** Группы РМ: документы (подряд, на один и тот же набор материалов), затем эти материалы. */
  rm: { docs: { type: string; date: string; number: string }[]; items: { n: number; name: string }[] }[];
  rp: { n: number; type: string; date: string; number: string; sheets: number | null }[];
  signs: TiSign[];
}

/** «ДД.ММ.ГГГГ» без «г.». */
export const dmy = (iso: string | null | undefined) => (iso ? iso.split("-").reverse().join(".") : "");

export function tiHeader(b: ActBundle, dateIso: string | null): TiHeader {
  const org = (id: number | null | undefined) => b.organizations.find((o) => o.id === id)?.shortName ?? "";
  const section = b.sections.find((s) => s.id === b.act.sectionId);
  const [y = "", m = "", d = ""] = (dateIso ?? "").split("-");
  return {
    contractor: org(b.act.performerOrgId),
    city: b.object.city,
    sectionName: section?.name ?? "",
    sectionCode: section?.code ?? "",
    customer: org(b.object.roles.developer),
    object: b.object.name,
    day: d,
    month: m ? (MONTHS_GEN.at(Number(m) - 1) ?? "") : "",
    year: y,
  };
}

/** Схема строкой реестра приложений «Камчатка»: «Исполнительная схема …» (как в п.4 АОСР), номер — «Приложение N». */
export const kamSchemeName = (d: { kind: string; name: string }) =>
  d.kind === "scheme" && !/^исполнительн/i.test(d.name.trim()) ? `Исполнительная схема ${d.name.trim()}` : d.name.trim();

/** Листов в ВД «Камчатка» — по числу строк (≈30 строк на лист). */
const vdSheets = (rows: number) => Math.max(1, Math.ceil(rows / 30));

/** set — «ti» или «kam» (0.46): у «Камчатки» номера ВД, РМ и РП — номер акта, в РП — ВД и схемы, подписи — полные. */
export function tiDocData(b: ActBundle, set: FormSet = "ti", texts?: Record<string, string>): TiData {
  const kam = set === "kam";
  const act = b.act;
  const mats = new Map(b.materials.map((m) => [m.id, m]));
  const ordered = [...b.actMaterials].sort((a, c) => a.sortOrder - c.sortOrder);
  const totals = vorTotals(b.vor);
  const docsByMaterial = new Map(ordered.map((am) => [am.materialId, b.qualityDocs.filter((d) => d.materialIds.includes(am.materialId))]));
  const docs = rimDocOrder(ordered, docsByMaterial);
  let n = 0;
  return {
    header: tiHeader(b, act.date),
    aosrNumber: kam ? withNo(docNumberFor(act.baseNumber, "aosr", set)) : docNumberFor(act.baseNumber, "aosr", set),
    actDate: dmy(act.date),
    vdNumber: docNumberFor(act.baseNumber, "vd", set),
    rmNumber: docNumberFor(act.baseNumber, "rim", set),
    rpNumber: docNumberFor(act.baseNumber, "rp", set),
    vd: ordered.map((am, i) => {
      const m = mats.get(am.materialId);
      return {
        n: i + 1,
        name: m?.name ?? "",
        type: m?.mark || m?.article || "",
        quantity: formatNumber(am.quantity ?? totals.get(am.materialId) ?? null),
        unit: m?.unit ?? "",
      };
    }),
    rm: rmGroups(docs, ordered).map((g) => ({
      docs: g.docs.map((d) => ({
        type: qualityDocLabel(d),
        date: d.issueDate ? dmy(d.issueDate) : "б/д",
        number: d.number.replace(/^№\s*/, "") || (kam ? "б/н" : ""),
      })),
      items: g.mats.map((am) => {
        const m = mats.get(am.materialId);
        // «Камчатка»: наименование и марка (артикул) материала одной строкой, как в образце.
        const mark = kam ? (m?.mark || m?.article || "").trim() : "";
        const name = m?.name ?? "";
        return { n: ++n, name: mark && !name.includes(mark) ? `${name} ${mark}` : name };
      }),
    })),
    // 0.52.4: в реестре приложений «ТИ» — исполнительные схемы и документы акта, затем документы качества;
    // ведомость (ВД) — только у «Камчатки», как в её образце (в «ТИ» ВД в реестр приложений не попадает).
    rp: [
      ...(set !== "sbd"
        ? [
            ...(kam && ordered.length
              ? [
                  {
                    type: docText(texts, "name.vd", set),
                    date: dmy(act.date),
                    number: withNo(docNumberFor(act.baseNumber, "vd", set)),
                    sheets: vdSheets(ordered.length) as number | null,
                  },
                ]
              : []),
            ...[...b.documents]
              .sort((x, y) => x.sortOrder - y.sortOrder)
              .map((d, i) => ({
                type: kamSchemeName(d),
                date: d.date ? dmy(d.date) : dmy(act.date),
                number: d.number.trim() || `Приложение ${i + 1}`,
                sheets: d.sheets ?? null,
              })),
          ]
        : []),
      ...docs.map((d) => ({
        type: qualityDocLabel(d),
        date: d.issueDate ? dmy(d.issueDate) : "б/д",
        number: d.number.replace(/^№\s*/, "") || "б/н",
        sheets: d.sheets as number | null,
      })),
    ].map((r, i) => ({ n: i + 1, ...r })),
    signs: tiSigns(b, act.date, set),
  };
}

/**
 * Группы РМ: подряд идущие документы на один и тот же набор материалов акта объединяются —
 * сначала все документы (паспорт, сертификат…), затем материал один раз.
 */
export function rmGroups<D extends { materialIds: number[] }, M extends { materialId: number }>(docs: D[], ordered: M[]): { docs: D[]; mats: M[] }[] {
  const out: { docs: D[]; mats: M[]; key: string }[] = [];
  for (const d of docs) {
    const mats = ordered.filter((am) => d.materialIds.includes(am.materialId));
    const key = mats.map((m) => m.materialId).join(",");
    const last = out.at(-1);
    if (last && last.key === key) last.docs.push(d);
    else out.push({ docs: [d], mats, key });
  }
  return out.map(({ docs, mats }) => ({ docs, mats }));
}

/** Подписи пяти ролей АОСР: подпись роли и ФИО действующих на дату (пусто — строка для подписи). */
export function tiSigns(b: ActBundle, date: string, set: FormSet = "ti"): TiSign[] {
  return ROLES.map((role) => {
    const names = activeRepresentatives(b.representatives, role, date).map((r) => r.fullName);
    // «Камчатка»: подписи ролей полностью, как в АОСР по 344/пр.
    return { label: set === "kam" ? `${SIGN_LABELS[role]}:` : TI_SIGN_LABELS[role]!, names: names.length ? names : [""] };
  });
}
