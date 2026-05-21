import { describe, it, expect } from "vitest";
import { mkdir, rm, readFile } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { randomBytes } from "node:crypto";
import { XlsxBuilder, XlsxBuilderCore } from "./index.js";

describe("@hannndler/xlsx-node", () => {
  it("XlsxBuilderCore es la clase base del core", () => {
    const b = new XlsxBuilderCore();
    expect(b.workbook).toBeDefined();
    b.addWorksheet("S");
    expect(b.build().byteLength).toBeGreaterThan(0);
  });

  it("toBuffer devuelve bytes ZIP (.xlsx)", () => {
    const x = new XlsxBuilder();
    x.addWorksheet("Hoja1").getCell("A1").setString("hola");
    const buf = x.toBuffer();
    expect(buf.length).toBeGreaterThan(200);
    expect(buf.subarray(0, 2).toString("utf8")).toBe("PK");
  });

  it("toReadableStream emite el mismo payload que toBuffer", async () => {
    const x = new XlsxBuilder();
    x.addWorksheet("S1").getCell("B2").setNumber(42);
    const expected = x.toBuffer();
    const stream = x.toReadableStream();
    const chunks: Buffer[] = [];
    for await (const chunk of stream) {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as ArrayBuffer));
    }
    const got = Buffer.concat(chunks);
    expect(got.equals(expected)).toBe(true);
  });

  it("saveToPath escribe un archivo legible", async () => {
    const id = randomBytes(8).toString("hex");
    const dir = join(tmpdir(), `han-xlsx-node-${id}`);
    await mkdir(dir, { recursive: true });
    const fp = join(dir, "out.xlsx");
    try {
      const x = new XlsxBuilder();
      x.addWorksheet("Data");
      await x.saveToPath(fp);
      const data = await readFile(fp);
      expect(data.subarray(0, 2).toString("utf8")).toBe("PK");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
