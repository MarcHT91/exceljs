const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('Form Control Checkboxes', () => {
  it('writes VML, ctrlProp parts, relationships and content types', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.getCell('A1').value = 'x';
    ws.addFormCheckbox('B2', {
      text: 'Accept terms',
      link: 'A2',
      checked: true,
    });

    const buffer = await wb.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);

    // VML drawing with the checkbox shape
    const vml = await zip.file('xl/drawings/vmlDrawing1.vml').async('string');
    expect(vml).to.contain('id="_x0000_t201"');
    expect(vml).to.contain('ObjectType="Checkbox"');
    expect(vml).to.contain('<x:Checked>1</x:Checked>');
    expect(vml).to.contain('<x:FmlaLink>$A$2</x:FmlaLink>');
    expect(vml).to.contain('Accept terms');

    // ctrlProp part
    const ctrlProp = await zip.file('xl/ctrlProps/ctrlProp1.xml').async('string');
    expect(ctrlProp).to.contain('<formControlPr');
    expect(ctrlProp).to.contain('objectType="CheckBox"');
    expect(ctrlProp).to.contain('checked="1"');
    expect(ctrlProp).to.contain('fmlaLink="$A$2"');

    // worksheet relationships: VML + ctrlProp
    const rels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');
    expect(rels).to.contain('../drawings/vmlDrawing1.vml');
    expect(rels).to.contain('../ctrlProps/ctrlProp1.xml');

    // worksheet XML references the VML via legacyDrawing
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheetXml).to.contain('<legacyDrawing ');

    // content types
    const contentTypes = await zip.file('[Content_Types].xml').async('string');
    expect(contentTypes).to.contain('Extension="vml"');
    expect(contentTypes).to.contain('/xl/ctrlProps/ctrlProp1.xml');
    expect(contentTypes).to.contain('application/vnd.ms-excel.controlproperties+xml');
  });

  it('combines comment shapes and checkbox shapes in a single VML part', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').note = 'a note';
    ws.addFormCheckbox('B2', {text: 'check me'});

    const buffer = await wb.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);

    const vml = await zip.file('xl/drawings/vmlDrawing1.vml').async('string');
    // both shapetypes declared
    expect(vml).to.contain('id="_x0000_t202"');
    expect(vml).to.contain('id="_x0000_t201"');
    // both shape kinds present
    expect(vml).to.contain('ObjectType="Note"');
    expect(vml).to.contain('ObjectType="Checkbox"');

    // exactly one VML relationship
    const rels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');
    const vmlRels = rels.match(/relationships\/vmlDrawing/g) || [];
    expect(vmlRels.length).to.equal(1);
  });

  it('assigns globally unique ctrlProp ids across worksheets', async () => {
    const wb = new ExcelJS.Workbook();
    const ws1 = wb.addWorksheet('Sheet1');
    ws1.addFormCheckbox('B2');
    const ws2 = wb.addWorksheet('Sheet2');
    ws2.addFormCheckbox('C3');
    ws2.addFormCheckbox('D4');

    const buffer = await wb.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);

    expect(zip.file('xl/ctrlProps/ctrlProp1.xml')).to.not.be.null();
    expect(zip.file('xl/ctrlProps/ctrlProp2.xml')).to.not.be.null();
    expect(zip.file('xl/ctrlProps/ctrlProp3.xml')).to.not.be.null();

    const rels2 = await zip.file('xl/worksheets/_rels/sheet2.xml.rels').async('string');
    expect(rels2).to.contain('../ctrlProps/ctrlProp2.xml');
    expect(rels2).to.contain('../ctrlProps/ctrlProp3.xml');
    // each sheet references its own VML part named after the worksheet id
    expect(rels2).to.contain('../drawings/vmlDrawing2.vml');
    expect(zip.file('xl/drawings/vmlDrawing2.vml')).to.not.be.null();
  });

  it('names comment VML rel targets after the worksheet id', async () => {
    // regression: the rel target used a per-workbook counter while the file
    // was written with the worksheet id, producing dangling relationships
    // whenever comments were not on the first sheet
    const wb = new ExcelJS.Workbook();
    const ws1 = wb.addWorksheet('Sheet1');
    ws1.getCell('A1').value = 'x';
    const ws2 = wb.addWorksheet('Sheet2');
    ws2.getCell('A1').value = 'y';
    ws2.getCell('A1').note = 'hello';

    const buffer = await wb.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);

    const rels = await zip.file('xl/worksheets/_rels/sheet2.xml.rels').async('string');
    expect(rels).to.contain('../drawings/vmlDrawing2.vml');
    expect(zip.file('xl/drawings/vmlDrawing2.vml')).to.not.be.null();
  });

  it('exposes checkbox state through the FormCheckbox API', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');

    const checkbox = ws.addFormCheckbox('B2:D3', {link: 'A2', checked: false});
    expect(checkbox.checked).to.be.false();
    expect(checkbox.link).to.equal('$A$2');

    checkbox.checked = true;
    expect(checkbox.checked).to.be.true();
    expect(checkbox.model.checked).to.equal('Checked');

    checkbox.link = 'C5';
    expect(checkbox.link).to.equal('$C$5');

    checkbox.text = 'label';
    expect(checkbox.text).to.equal('label');

    expect(ws.getFormCheckboxes()).to.have.length(1);
  });
});
