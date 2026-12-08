// Номер листа комплекта на странице (вынесено из assemble.ts в 0.52.15 — нужен и в потоке сборки).
import type { PDFFont, PDFPage } from "pdf-lib";
import { degrees, rgb } from "pdf-lib";

/**
 * Номер листа в правом нижнем углу страницы — как её видит читатель: у сканов с поворотом (/Rotate)
 * точка и направление текста пересчитываются в координаты страницы. Под номером — белая подложка,
 * чтобы он читался поверх скана.
 */
export function stampNumber(page: PDFPage, n: number, font: PDFFont) {
  const text = String(n);
  // В поле страницы, ниже рамки чертежа (5 мм от края): подложка — до 13 pt от нижнего края.
  const size = 9,
    padX = 2,
    padY = 1.5,
    margin = 10,
    bottom = 1;
  const box = page.getCropBox();
  const rot = ((page.getRotation().angle % 360) + 360) % 360;
  const W = rot === 90 || rot === 270 ? box.height : box.width;
  const tw = font.widthOfTextAtSize(text, size);
  // Левый нижний угол подложки в видимых координатах.
  const vx = W - margin - tw - padX * 2,
    vy = bottom;
  const toPage = (dx: number, dy: number): [number, number] => {
    switch (rot) {
      case 90:
        return [box.x + box.width - dy, box.y + dx];
      case 180:
        return [box.x + box.width - dx, box.y + box.height - dy];
      case 270:
        return [box.x + dy, box.y + box.height - dx];
      default:
        return [box.x + dx, box.y + dy];
    }
  };
  const r = degrees(rot);
  const [bx, by] = toPage(vx, vy);
  page.drawRectangle({ x: bx, y: by, width: tw + padX * 2, height: size + padY * 2, color: rgb(1, 1, 1), rotate: r });
  const [tx, ty] = toPage(vx + padX, vy + padY + 1.2);
  page.drawText(text, { x: tx, y: ty, size, font, color: rgb(0, 0, 0), rotate: r });
}
