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

# Streaming read (variable naming corrected per exceljs/exceljs#2912)

```js
const workbookReader = new ExcelJS.stream.xlsx.WorkbookReader('./file.xlsx');
for await (const worksheetReader of workbookReader) {
  for await (const row of worksheetReader) {
    // ...
  }
}
```
