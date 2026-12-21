import "regenerator-runtime/runtime";

import { expect } from "chai";
import { PassThrough } from 'stream';
import type * as ExcelJSModule from "../../exceljs";
import { createReadStream, createWriteStream } from "node:fs";

// The declaration moved from index.d.ts to exceljs.d.ts (exceljs/exceljs#2849),
// so the runtime entry index.js no longer has an adjacent declaration file.
// require() keeps the runtime import out of TS module resolution and the cast
// restores the real module type from the type-only exceljs module import.
const ExcelJS = require("../../index") as typeof ExcelJSModule;

describe("typescript", () => {
  it("can create and buffer xlsx", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("blort");
    ws.getCell("A1").value = 7;
    const buffer = await wb.xlsx.writeBuffer({
      useStyles: true,
      useSharedStrings: true,
    });

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buffer);
    const ws2 = wb2.getWorksheet("blort")!;
    expect(ws2.getCell("A1").value).to.equal(7);
  });

  it("can stream xlsx", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("blort");
    ws.getCell("A1").value = 7;

    const write = createWriteStream("test.xlsx");

    await wb.xlsx.write(write);

    const read = createReadStream("test.xlsx");

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.read(read);
    const ws2 = wb2.getWorksheet("blort")!;

    expect(ws2.getCell("A1").value).to.equal(7);
  });

  it('can create and stream xlsx', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    ws.getCell('A1').value = 7;

    const wb2 = new ExcelJS.Workbook();
    const stream = new PassThrough();
    const reading = wb2.xlsx.read(stream);
    await wb.xlsx.write(stream);
    stream.end();
    await reading;

    const ws2 = wb2.getWorksheet('blort')!;
    expect(ws2.getCell('A1').value).to.equal(7);
  });

  it('can stream xlsx through a web-native TransformStream', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    ws.getCell('A1').value = 7;

    const wb2 = new ExcelJS.Workbook();
    const transform = new TransformStream<Uint8Array, Uint8Array>();

    // type checking - code should compile due to `@ts-expect-error`
    // but will not run as function is never invoked
    void (() => {
      // @ts-expect-error
      wb.xlsx.write({});
    });

    await Promise.all([
      wb.xlsx.write(transform.writable),
      wb2.xlsx.read(transform.readable),
    ]);

    const ws2 = wb2.getWorksheet('blort')!;
    expect(ws2.getCell('A1').value).to.equal(7);
  });
});
