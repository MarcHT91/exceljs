const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('Column Page Breaks', () => {
  it('round-trips rowBreaks and colBreaks through xlsx write and read', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('sheet1');
    ws.getCell('A1').value = 'A1';
    ws.getCell('B2').value = 'B2';
    ws.rowBreaks = [{id: 2, max: 16383, min: 0, man: 1}];
    ws.colBreaks = [
      {id: 3, max: 1048575, min: 0, man: 1},
      {id: 7, max: 1048575, min: 0, man: 0},
    ];

    const buffer = await wb.xlsx.writeBuffer();

    // verify the raw worksheet XML actually contains the colBreaks element
    const zip = await JSZip.loadAsync(buffer);
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheetXml).to.contain('<colBreaks count="2" manualBreakCount="1">');
    expect(sheetXml).to.contain('<brk id="3" max="1048575" min="0" man="1"/>');
    expect(sheetXml).to.contain('<brk id="7" max="1048575" min="0" man="0"/>');
    // colBreaks must be serialized after rowBreaks per the CT_Worksheet sequence
    expect(sheetXml.indexOf('<rowBreaks')).to.be.lessThan(sheetXml.indexOf('<colBreaks'));

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buffer);
    const ws2 = wb2.getWorksheet('sheet1');

    expect(ws2.colBreaks).to.deep.equal([
      {id: 3, max: 1048575, min: 0, man: 1},
      {id: 7, max: 1048575, min: 0, man: 0},
    ]);
    expect(ws2.rowBreaks).to.deep.equal([{id: 2, max: 16383, min: 0, man: 1}]);
  });

  it('round-trips colBreaks through the streaming writer', async () => {
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({useSharedStrings: true});
    const ws = wb.addWorksheet('sheet1');
    ws.getCell('A1').value = 'A1';
    ws.colBreaks = [{id: 3, max: 1048575, min: 0, man: 1}];
    ws.commit();

    const chunks = [];
    wb.stream.on('data', chunk => chunks.push(chunk));
    await wb.commit();
    const buffer = Buffer.concat(chunks);

    const zip = await JSZip.loadAsync(buffer);
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheetXml).to.contain('<colBreaks count="1" manualBreakCount="1">');
    expect(sheetXml).to.contain('<brk id="3" max="1048575" min="0" man="1"/>');
  });
});
