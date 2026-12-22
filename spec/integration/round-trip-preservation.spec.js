const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const CHART_FIXTURE = './spec/integration/data/test-issue-2591-chart-user-shapes.xlsx';

const TEST_DATA = [
  ['A', 'B', 'C', 'D', 'E'],
  ['a1', 'b1', 'c1', 4, 5],
  ['a1', 'b2', 'c1', 4, 5],
  ['a2', 'b1', 'c2', 14, 24],
  ['a2', 'b2', 'c2', 24, 35],
];

describe('Round-trip preservation', () => {
  it('preserves charts, chart styles, drawings and media when re-saving a file', async () => {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(CHART_FIXTURE);

    const buffer = await wb.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const originalZip = await JSZip.loadAsync(require('fs').readFileSync(CHART_FIXTURE));

    // chart and drawing parts survive, byte-identical to the original
    for (const part of [
      'xl/charts/chart1.xml',
      'xl/charts/style1.xml',
      'xl/charts/colors1.xml',
      'xl/drawings/drawing1.xml',
      'xl/drawings/drawing2.xml',
    ]) {
      const roundTripped = await zip.file(part).async('string');
      const original = await originalZip.file(part).async('string');
      expect(roundTripped, part).to.equal(original);
    }

    // relationship parts are re-serialized; compare semantically
    // (line endings in the XML declaration may differ)
    for (const part of [
      'xl/charts/_rels/chart1.xml.rels',
      'xl/drawings/_rels/drawing1.xml.rels',
      'xl/drawings/_rels/drawing2.xml.rels',
    ]) {
      const roundTripped = (await zip.file(part).async('string')).replace(/\r\n/g, '\n');
      const original = (await originalZip.file(part).async('string')).replace(/\r\n/g, '\n');
      expect(roundTripped, part).to.equal(original);
    }

    // media survives
    expect(zip.file('xl/media/image1.png')).to.not.be.null();

    // content types declare the preserved parts
    const contentTypes = await zip.file('[Content_Types].xml').async('string');
    expect(contentTypes).to.contain('/xl/charts/chart1.xml');
    expect(contentTypes).to.contain('/xl/charts/style1.xml');
    expect(contentTypes).to.contain('/xl/charts/colors1.xml');
    expect(contentTypes).to.contain('/xl/drawings/drawing1.xml');
    expect(contentTypes).to.contain('/xl/drawings/drawing2.xml');

    // the worksheet still references its drawing
    const sheetRels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');
    expect(sheetRels).to.contain('../drawings/drawing1.xml');
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheetXml).to.contain('<drawing ');

    // the round-tripped file is readable again
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buffer);
    expect(wb2.worksheets[0].getCell('A1').value).to.equal('Employee ID');
  });

  it('preserves pivot tables when re-saving a file', async () => {
    // generation 1: programmatic pivot table
    const wb = new ExcelJS.Workbook();
    const source = wb.addWorksheet('Data');
    source.addRows(TEST_DATA);
    const pivotSheet = wb.addWorksheet('Pivot');
    pivotSheet.addPivotTable({
      sourceSheet: source,
      rows: ['A', 'B'],
      columns: ['C'],
      values: ['E'],
      metric: 'sum',
    });
    const buf1 = await wb.xlsx.writeBuffer();
    const zip1 = await JSZip.loadAsync(buf1);

    // generation 2: read and re-save
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf1);
    const buf2 = await wb2.xlsx.writeBuffer();
    const zip2 = await JSZip.loadAsync(buf2);

    // pivot parts survive, byte-identical to generation 1
    for (const part of [
      'xl/pivotTables/pivotTable1.xml',
      'xl/pivotTables/_rels/pivotTable1.xml.rels',
      'xl/pivotCache/pivotCacheDefinition1.xml',
      'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels',
      'xl/pivotCache/pivotCacheRecords1.xml',
    ]) {
      const roundTripped = await zip2.file(part).async('string');
      const original = await zip1.file(part).async('string');
      expect(roundTripped, part).to.equal(original);
    }

    // workbook.xml still declares the pivot cache
    const workbookXml = await zip2.file('xl/workbook.xml').async('string');
    expect(workbookXml).to.contain('<pivotCache cacheId="10"');

    // workbook rels still point at the cache definition
    const workbookRels = await zip2.file('xl/_rels/workbook.xml.rels').async('string');
    expect(workbookRels).to.contain('pivotCache/pivotCacheDefinition1.xml');

    // the pivot worksheet still references the pivot table part
    const pivotSheetRels = await zip2.file('xl/worksheets/_rels/sheet2.xml.rels').async('string');
    expect(pivotSheetRels).to.contain('../pivotTables/pivotTable1.xml');

    // content types declare the preserved parts
    const contentTypes = await zip2.file('[Content_Types].xml').async('string');
    expect(contentTypes).to.contain('/xl/pivotTables/pivotTable1.xml');
    expect(contentTypes).to.contain('/xl/pivotCache/pivotCacheDefinition1.xml');
    expect(contentTypes).to.contain('/xl/pivotCache/pivotCacheRecords1.xml');

    // the round-tripped file is readable again
    const wb3 = new ExcelJS.Workbook();
    await wb3.xlsx.load(buf2);
    expect(wb3.worksheets.length).to.equal(2);
  });

  it('preserves row dyDescent and sheetFormatPr customHeight on round-trip', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.getCell('A1').value = 'A1';
    ws.getRow(1).dyDescent = 0.5;
    ws.properties.defaultRowHeight = 14.4;

    const buf1 = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf1);
    const buf2 = await wb2.xlsx.writeBuffer();

    const zip2 = await JSZip.loadAsync(buf2);
    const sheetXml = await zip2.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheetXml).to.contain('x14ac:dyDescent="0.5"');
    expect(sheetXml).to.contain('customHeight="1"');
  });
});
