const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// Source data with case-variant duplicates ('North'/'north') and a null cell
const TEST_DATA = [
  ['Region', 'Product', 'Quarter', 'Revenue', 'Units'],
  ['North', 'Widget A', 'Q1', 10000, 100],
  ['north', 'Widget B', 'Q1', 15000, 150],
  ['South', null, 'Q2', 12000, 100],
  ['East', 'Widget C', 'Q1', 20000, 200],
];

async function buildWorkbookWithPivots() {
  const workbook = new ExcelJS.Workbook();

  const source = workbook.addWorksheet('Sales Data');
  source.addRows(TEST_DATA);

  const pivot1 = workbook.addWorksheet('Pivot 1');
  pivot1.addPivotTable({
    sourceSheet: source,
    rows: ['Region'],
    columns: ['Quarter'],
    values: ['Revenue'],
    metric: 'sum',
  });

  const pivot2 = workbook.addWorksheet('Pivot 2');
  pivot2.addPivotTable({
    sourceSheet: source,
    rows: ['Product'],
    columns: ['Region'],
    values: ['Units'],
    metric: 'sum',
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const zip = await JSZip.loadAsync(buffer);
  return {workbook, zip};
}

describe('Workbook', () => {
  describe('Pivot Tables - multiple tables, case-insensitivity, nulls, page fields', () => {
    it('supports more than one pivot table per workbook', async () => {
      const {zip} = await buildWorkbookWithPivots();

      // each pivot table gets its own set of parts
      for (const n of [1, 2]) {
        expect(zip.file(`xl/pivotTables/pivotTable${n}.xml`)).to.not.be.null();
        expect(zip.file(`xl/pivotTables/_rels/pivotTable${n}.xml.rels`)).to.not.be.null();
        expect(zip.file(`xl/pivotCache/pivotCacheDefinition${n}.xml`)).to.not.be.null();
        expect(zip.file(`xl/pivotCache/pivotCacheRecords${n}.xml`)).to.not.be.null();
        expect(zip.file(`xl/pivotCache/_rels/pivotCacheDefinition${n}.xml.rels`)).to.not.be.null();
      }
    });

    it('writes distinct content types, cache ids and relationships per pivot table', async () => {
      const {zip} = await buildWorkbookWithPivots();

      const contentTypes = await zip.file('[Content_Types].xml').async('string');
      expect(contentTypes).to.contain('/xl/pivotTables/pivotTable1.xml');
      expect(contentTypes).to.contain('/xl/pivotTables/pivotTable2.xml');
      expect(contentTypes).to.contain('/xl/pivotCache/pivotCacheDefinition1.xml');
      expect(contentTypes).to.contain('/xl/pivotCache/pivotCacheDefinition2.xml');

      const workbookXml = await zip.file('xl/workbook.xml').async('string');
      expect(workbookXml).to.contain('cacheId="10"');
      expect(workbookXml).to.contain('cacheId="11"');

      const workbookRels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
      expect(workbookRels).to.contain('pivotCache/pivotCacheDefinition1.xml');
      expect(workbookRels).to.contain('pivotCache/pivotCacheDefinition2.xml');
    });

    it('gives each pivot table its own field configuration and uid', async () => {
      const {zip} = await buildWorkbookWithPivots();

      const table1 = await zip.file('xl/pivotTables/pivotTable1.xml').async('string');
      const table2 = await zip.file('xl/pivotTables/pivotTable2.xml').async('string');

      // pivot 1 aggregates Revenue (field index 3), pivot 2 aggregates Units (field index 4)
      expect(table1).to.contain('fld="3"');
      expect(table1).to.not.contain('fld="4"');
      expect(table2).to.contain('fld="4"');
      expect(table2).to.not.contain('fld="3"');

      const uid1 = table1.match(/xr:uid="([^"]+)"/)[1];
      const uid2 = table2.match(/xr:uid="([^"]+)"/)[1];
      expect(uid1).to.not.equal(uid2);
    });

    it('points each worksheet at its own pivot table part', async () => {
      const {zip} = await buildWorkbookWithPivots();

      const relsTargets = [];
      for (const name of Object.keys(zip.files)) {
        if (/xl\/worksheets\/_rels\/.*\.rels$/.test(name)) {
          const rels = await zip.file(name).async('string');
          const match = rels.match(/pivotTables\/pivotTable(\d+)\.xml/);
          if (match) relsTargets.push(match[1]);
        }
      }
      expect(relsTargets.sort()).to.deep.equal(['1', '2']);
    });

    it('deduplicates shared items case-insensitively', async () => {
      const {zip} = await buildWorkbookWithPivots();

      for (const n of [1, 2]) {
        const definition = await zip
          .file(`xl/pivotCache/pivotCacheDefinition${n}.xml`)
          .async('string');
        // 'North' and 'north' collapse to a single shared item (first occurrence wins)
        const matches = definition.match(/v="(North|north)"/g) || [];
        expect(matches.length).to.equal(1);
      }
    });

    it('writes missing values for null cells in pivot cache records', async () => {
      const {zip} = await buildWorkbookWithPivots();

      const records = await zip.file('xl/pivotCache/pivotCacheRecords1.xml').async('string');
      expect(records).to.contain('<m />');
    });

    it('supports page fields with default selections', async () => {
      const workbook = new ExcelJS.Workbook();
      const source = workbook.addWorksheet('Sales Data');
      source.addRows(TEST_DATA);

      const pivotSheet = workbook.addWorksheet('Pivot');
      pivotSheet.addPivotTable({
        sourceSheet: source,
        rows: ['Region'],
        columns: ['Quarter'],
        values: ['Revenue'],
        pages: ['Product'],
        pageDefaults: {Product: 'Widget A'},
        metric: 'sum',
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const zip = await JSZip.loadAsync(buffer);
      const table = await zip.file('xl/pivotTables/pivotTable1.xml').async('string');

      expect(table).to.contain('<pageFields count="1">');
      expect(table).to.contain('axisPage');
      // items other than the default selection are hidden
      expect(table).to.contain('h="1"');
      expect(table).to.contain('rowPageCount="1"');
    });

    it('rejects page fields that overlap rows/columns/values', () => {
      const workbook = new ExcelJS.Workbook();
      const source = workbook.addWorksheet('Sales Data');
      source.addRows(TEST_DATA);
      const pivotSheet = workbook.addWorksheet('Pivot');

      expect(() =>
        pivotSheet.addPivotTable({
          sourceSheet: source,
          rows: ['Region'],
          columns: ['Quarter'],
          values: ['Revenue'],
          pages: ['Region'],
          metric: 'sum',
        })
      ).to.throw(/cannot also be used as a row, column, or value field/);
    });

    it('rejects pageDefaults for fields not in pages', () => {
      const workbook = new ExcelJS.Workbook();
      const source = workbook.addWorksheet('Sales Data');
      source.addRows(TEST_DATA);
      const pivotSheet = workbook.addWorksheet('Pivot');

      expect(() =>
        pivotSheet.addPivotTable({
          sourceSheet: source,
          rows: ['Region'],
          columns: ['Quarter'],
          values: ['Revenue'],
          pages: ['Product'],
          pageDefaults: {Region: 'North'},
          metric: 'sum',
        })
      ).to.throw(/is not in the pages array/);
    });
  });
});
