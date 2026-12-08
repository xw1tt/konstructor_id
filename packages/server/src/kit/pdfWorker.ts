// 0.52.15: поток сборки PDF. Принимает { id, op, args }, отвечает { id, ok, value | error }.
import { parentPort } from "node:worker_threads";
import { PDF_OPS, type PdfOp } from "./pdfOps.ts";

parentPort?.on("message", async (m: { id: number; op: PdfOp; args: unknown[] }) => {
  try {
    const value = await (PDF_OPS[m.op] as (...a: unknown[]) => Promise<unknown>)(...m.args);
    parentPort!.postMessage({ id: m.id, ok: true, value });
  } catch (e) {
    parentPort!.postMessage({ id: m.id, ok: false, error: (e as Error).message });
  }
});
