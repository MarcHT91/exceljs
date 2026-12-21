# ExcelJS

This is a fork of the "exceljs" package, which fixes the problem with writing a file using streams and not using RAM.
It solves the problem of writing large exel files
<a href="https://github.com/exceljs/exceljs">Original repo</a>

# Installation

```shell
npm install @zlooun/exceljs
```

# Whats new!
To use streams corractly just write:

```javascript
import * as fs from 'fs';
import { stream } from 'exceljs';

const output_file_name = "/test.xlsx";

const writeStream = fs.createWriteStream(output_file_name, { flags: 'w' });
const wb = new stream.xlsx.WorkbookWriter({ stream: writeStream });
const worksheet = wb.addWorksheet("test");

const headers = Array.from({length: 256}, (_, i) => i + 1).map((i) => 'test' + i);

for (let i = 0; i < 100000; i++) {
  const row = headers.map((header) => header + '|' + i);
  await worksheet.addRow(row).commit(); // This raw will be immediately written to disk and will not clog RAM.
}

await worksheet.commit(); // This is not necessary because await wb.commit() is used, but you can also write to disk not raw by raw, but worksheet by worksheet.
await wb.commit();
```

# Worksheet tab color

```javascript
// create a sheet with a red tab colour using the hexadecimal alpha-red-green-blue format
const sheet = workbook.addWorksheet('My Sheet', {properties:{tabColor:{argb:'FFCC0000'}}});
```

# Worksheet image editAs

The cell range can also have the property 'editAs' which will control how the image is anchored to the cell(s)
It can have one of the following values:

| Value     | Description |
| --------- | ----------- |
| undefined | It specifies the image will be moved and sized with cells |
| oneCell   | This is the default. Image will be moved with cells but not sized |
| twoCell   | Image will be moved and sized with cells |
| absolute  | Image will not be moved or sized with cells |


# Workbook first worksheet accessors

```javascript
// get the first worksheet (alternative to getWorksheet(1) when sheets may be deleted)
// This method finds and returns the first worksheet that exists, regardless of its id
const firstWorksheet = workbook.getFirstWorksheet();

// get the first visible worksheet (skips hidden and veryHidden sheets)
// This method finds and returns the first worksheet with state === 'visible'
const firstVisibleWorksheet = workbook.getFirstVisibleWorksheet();
```


# Pivot table custom column widths

By default, Excel's pivot table styles control column widths, which can override any custom widths you set on the worksheet. To preserve your custom column widths:

```javascript
const dataSheet = workbook.addWorksheet('Data');
// ... add your data ...

const pivotSheet = workbook.addWorksheet('Report');

// Set custom column widths
pivotSheet.getColumn(1).width = 30;  // Wide column for labels
pivotSheet.getColumn(2).width = 15;  // Narrower for data

// Create pivot table that preserves these widths
pivotSheet.addPivotTable({
  sourceSheet: dataSheet,
  rows: ['Region', 'Product'],
  columns: ['Quarter'],
  values: ['Amount'],
  metric: 'sum',
  applyWidthHeightFormats: '0',  // Preserve worksheet column widths
});
```

**When to use `applyWidthHeightFormats: '0'`:**
- You need specific column widths for labels or data
- You're generating reports with consistent formatting requirements
- You want text wrapping to work with your custom widths

**Default behavior (`applyWidthHeightFormats: '1'`):**
- Excel applies the pivot table style's auto-sizing
- Column widths adjust based on content
- Standard Excel pivot table behavior
