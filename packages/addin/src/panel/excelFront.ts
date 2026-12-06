// 0.52.11: кнопки «… в Excel ↗» в окне программы: после перехода к листу или ячейке — вывести окно Excel вперёд
// (в окне программы Excel обычно позади, и переход выглядел пустым). В панели Excel функции нет — ничего не делает.
declare global {
  interface Window {
    idkShowExcel?: () => Promise<boolean>;
  }
}

export function inExcel(action: Promise<unknown>): Promise<void> {
  return action.then(() => {
    void window.idkShowExcel?.().catch(() => undefined);
  });
}
