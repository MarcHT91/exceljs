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