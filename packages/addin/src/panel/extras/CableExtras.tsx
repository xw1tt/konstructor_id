// Дополнение карточки кабельного журнала: итог длин по акту, переход на лист «Изоляция».
// 0.52.7: марки журнала попадают в таблицу марок «Изоляции» сами (useBook) — кнопки «Собрать марки из журнала» нет.
import { inExcel } from "../excelFront.ts";
import type { BookPort } from "../../book/bookPort.ts";
import type { BookState } from "../useBook.ts";
import { cableTotal } from "./summaries.ts";

export function CableExtras({ port, state, act }: { port: BookPort; state: BookState; act: string }) {
  if (!state.book) return null;
  return (
    <div className="extras">
      {act && (
        <p className="muted">
          Длина кабеля по акту {act}: {String(cableTotal(state.book, act)).replace(".", ",")} м
        </p>
      )}
      <p className="muted">
        Новые марки журнала сами добавляются в таблицу марок на листе «Изоляция»; кабельной сборке — «В протокол: нет», «Кф запаса в расчёте: нет».
      </p>
      <div className="row-actions">
        <button className="btn" onClick={() => void inExcel(port.activateSheet("Изоляция"))}>
          Изоляция
        </button>
      </div>
    </div>
  );
}
