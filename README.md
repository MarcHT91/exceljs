# ExcelJS

This is a fork of the "exceljs" package, which fixes the problem with writing a file using streams and not using RAM.
It solves the problem of writing large exel files
<a href="https://github.com/exceljs/exceljs">Original repo</a>

# Installation

```shell
npm install @mito3p/exceljs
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

# Conditional formatting

Conditional formatting rules accept an optional `stopIfTrue` boolean field.
When true, no further rules are evaluated once this rule's conditions are met.

| Field      | Optional | Default | Description |
| ---------- | -------- | ------- | ----------- |
| stopIfTrue | Y        |         | stop further rule evaluations if the conditions for this rule are met |

Cell Is operators:

| Operator           | Description |
| ------------------ | ----------- |
| equal              | Apply format if cell value equals formula value |
| notEqual           | Apply format if cell value does not equal formula value |
| greaterThan        | Apply format if cell value is greater than formula value |
| greaterThanOrEqual | Apply format if cell value is greater than or equal to formula value |
| lessThan           | Apply format if cell value is less than formula value |
| lessThanOrEqual    | Apply format if cell value is less than or equal to formula value |
| between            | Apply format if cell value is between two formula values (inclusive) |
| notBetween         | Apply format if cell value is not between two formula values (inclusive) |
# Images

Using the image id from Workbook.addImage, an image can be embedded within the worksheet to cover a range.

```javascript
// insert an image over B2:D6
worksheet.addImage(imageId2, 'B2:D6');
```

Using a structure instead of a range string, it is possible to partially cover cells.

Note that the coordinate system used for this is zero based, so the top-left of A1 will be { col: 0, row: 0 }.
Fractions of cells can be specified by using floating point numbers, e.g. the midpoint of A1 is { col: 0.5, row: 0.5 }.

```javascript
// insert an image over part of B2:D6
worksheet.addImage(imageId2, {
  tl: new Anchor(worksheet, { col: 1.5, row: 1.5 }),
  br: new Anchor(worksheet, { col: 3.5, row: 5.5 }),
});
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

```javascript
ws.addImage(imageId, {
  tl: new Anchor(worksheet, { col: 0.1125, row: 0.4 }),
  br: new Anchor(worksheet, { col: 2.101046875, row: 3.4 }),
  editAs: 'oneCell'
});
```

# Quote Prefix

Individual cells now support the quote prefix style to escape cell content (es. formula that starts with '=' will treat as simple string)

```javascript
// fill A1 with red darkVertical stripes
ws.getCell('A1').quotePrefix = true;
```

# Cell style helpers (from exceljs/exceljs#2867)

```javascript
// Override cell style with style provided.
cell.style = {fill: {...}};

// Updates cell style with a "merge" of the styles from the style provided, the row style and the Column style.
cell.addStyle({fill: {...}});
```

# WorkbookWriter stylesCacheMode option (from exceljs/exceljs#2867)

| stylesCacheMode  | Specifies the styles cacheing mode for performance tunning. Default is WEAK_MAP for backwards compatibility. </br></br>WEAK_MAP: has poor performance if the style objects are not re-used. When you mix Col, row and cell styles a different style object is created per cell and performance deteriorates to being worse then with No Cache. </br>JSON_MAP: uses JSON.stringify as the key for a style map. The perfromance can be similar to WeakMap or up to 2.5x faster. </br>FAST_MAP: uses a custom function to encode a style to use it as a key on cache. Should be preferred over JSON_MAP. The encoded style is much smaller and faster to generate then a JSON. The encoding function is designed so two distinct styles can never be encoded to the same key, but if this happens use JSON_MAP instead.</br>NO_CACHE: In some cases NO_CACHE can be faster than WEAK_MAP. In rare cases it maybe faster than JSON_MAP.

# Remove image from Worksheet (from exceljs/exceljs#2903)

You can remove an image from a worksheet by specifying the image's `sheetImageId`.

```javascript
// remove sheet image
const sheetImageId = worksheet.addImage(imageId2, "B2:D6");
worksheet.removeImage(sheetImageId);

// remove sheet background image
const backgroundSheetImageId = worksheet.addBackgroundImage(imageId1);
worksheet.removeImage(backgroundSheetImageId);

// get sheetImageId from getImages() and remove sheet image
const allSheetImage = worksheet.getImages();
const firstSheetImageId = allSheetImage[0].sheetImageId;
worksheet.removeImage(firstSheetImageId);
```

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
