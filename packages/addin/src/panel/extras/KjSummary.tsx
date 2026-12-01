// 0.52.7: итог кабельного журнала по акту — что и сколько: кабель по маркам (факт и с кф запаса), лоток и трубы.
// Только показ: материалы акта и их количество программа не меняет.
import { useContext } from "react";
import type { Book } from "@idk/shared/workbook/records";
import { actCableRows } from "@idk/shared/workbook/cables";
import { tiJournal } from "@idk/shared/acts/cableDocs";
import { PrintOptionsContext } from "../templateContext.ts";

export function KjSummary({ book, act }: { book: Book; act: string }) {
  const options = useContext(PrintOptionsContext);
  const rows = actCableRows(book, act);
  if (!rows.length) return null;
  // Кф запаса — у КЖ «ТИ» (как в печати); у «СБД» и «Камчатки» — только факт.
  const pct = options.formSet === "ti" ? options.kjReserve : 0;
  const j = tiJournal(rows, pct, options.formSet === "ti" ? options.kjDecimals : null);
  const reserve = pct > 0;
  const ways = (
    [
      ["Лоток", j.total.tray, j.totalReserve.tray],
      ["Труба гладкая", j.total.smooth, j.totalReserve.smooth],
      ["Труба гофрированная", j.total.corrugated, j.totalReserve.corrugated],
    ] as const
  ).filter(([, v]) => v !== "" && !/^0(,0+)?$/.test(v));
  return (
    <section className="ac-sec kj-sum" aria-label={`Итог кабельного журнала по акту ${act}`}>
      <h3>
        Кабельный журнал{" "}
        <span className="muted">
          линий {rows.length}
          {reserve ? ` · кф запаса ${j.reserve.pct}%` : ""}, м
        </span>
      </h3>
      <table className="kj-sum-t">
        <thead>
          <tr>
            <th>Что</th>
            <th>Факт</th>
            {reserve && <th>С запасом</th>}
          </tr>
        </thead>
        <tbody>
          {j.byMark.map((m) => (
            <tr key={m.mark}>
              <td>{m.mark}</td>
              <td className="num">{m.fact}</td>
              {reserve && <td className="num">{m.factReserve}</td>}
            </tr>
          ))}
          {ways.map(([label, fact, withReserve]) => (
            <tr key={label} className="kj-sum-way">
              <td>{label}</td>
              <td className="num">{fact}</td>
              {reserve && <td className="num">{withReserve}</td>}
            </tr>
          ))}
        </tbody>
      </table>
    </section>
  );
}
