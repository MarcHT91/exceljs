# exceljs-hardened

This is a fork of the "exceljs" package, which fixes the problem with writing a file using streams and not using RAM.
It solves the problem of writing large exel files
<a href="https://github.com/exceljs/exceljs">Original repo</a>

# Installation

```shell
npm install exceljs-hardened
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

# Formulas

Notes:
* ExcelJS cannot process the formula to generate a result, it must be supplied.
* Function semantic names must be in English and the separator must be a comma.
* Do not enter a leading `=` before the formula.

# Security hardening (from exceljs/exceljs#3085)

See [SECURITY.md](SECURITY.md) and [CHANGELOG.md](CHANGELOG.md) for the complete security notes.

## What's patched

| ID | Vulnerability | Fixed in | Status |
|---|---|---|---|
| VULN-01 | Prototype pollution in `_.deepMerge()` (`lib/utils/under-dash.js`) | `5.0.0` | Patched |
| VULN-02 | Arbitrary local file read via `addImage({filename})` (`lib/doc/workbook.js`, `lib/xlsx/xlsx.js`) | `5.0.0` | Patched |
| VULN-03 | CSV / formula injection in `CSV.write()` (`lib/csv/csv.js`) | `5.0.0` | Patched |
| VULN-04 | Decompression bomb / memory exhaustion in `Workbook#load()` (`lib/xlsx/xlsx.js`) | `5.0.0` | Patched |

All four issues identified in the original audit are now patched and
verified against live proof-of-concept exploits (see
[`../../poc/exceljs`](../../poc/exceljs) — the same PoC tools that
demonstrated each vulnerability were re-run against a demo app wired to
this fork to confirm the fixes hold).

See [`SECURITY.md`](./SECURITY.md) for how to report new issues, and each
patch's inline `[exceljs-hardened]` comments in the source for the
technical rationale.

## Installing

```bash
npm install exceljs-hardened
```

The API is otherwise unchanged from upstream `exceljs@4.4.0` — this is a
drop-in replacement:

```diff
- const ExcelJS = require('exceljs');
+ const ExcelJS = require('exceljs-hardened');
```

## What this fork does *not* do

- It does not track every upstream change — it starts from `exceljs@4.4.0`
  plus the specific security patches above. If upstream ever becomes
  active again, migrating back to the official package is recommended.
- It makes no claim of a full, independent security audit beyond the
  four issues listed above.

## Upgrading from `4.x`

`5.0.0` deliberately breaks a few edge cases that upstream `4.4.0` used
to allow silently, because those edge cases were the exploitable
behavior:

- `addImage({filename})` now throws on a raw path containing `..`, and
  `Workbook.utils.safeJoin()` (new) is the supported way to build such a
  path from user input — see the VULN-02 section above.
- `Workbook#load()` now throws by default on any zip entry declaring
  more than 128MB uncompressed, or an archive totalling more than 512MB
  — both configurable via `options.maxEntryUncompressedSize` /
  `options.maxTotalUncompressedSize` if your legitimate files are larger.
- `CSV.write()` now prefixes formula-trigger characters with `'` by
  default — opt out per-call with `{escapeFormulas: false}` if you rely
  on the raw output.

If you hit one of these in an existing app, it means the input in
question matches the exact shape that was exploitable — that's the
point. Adjust the input, raise the relevant limit deliberately, or opt
out for that call site if you've already validated it's safe.

## License

MIT, same as upstream — see [`LICENSE`](./LICENSE). Original copyright
(c) 2014-2019 Guyon Roche is preserved as required by the license; the
security patches in this fork are additional contributions on top of
that original work.

# Media writing (xlsx.write / writeFile / writeBuffer)

`workbook.xlsx.write()`, `writeFile()` and `writeBuffer()` now build the zip
with [archiver](https://www.npmjs.com/package/archiver) piped straight to the
output stream instead of buffering the whole file with JSZip. Images added
with `workbook.addImage({filename})` are opened lazily and streamed from disk
one at a time (`archiver.file()`), never read fully into memory. `buffer` and
`base64` images are appended as Buffers, as before. The code is in
`lib/xlsx/media-source.js` and `lib/xlsx/xlsx.js`. JSZip is still used for
reading xlsx files, and the streaming `WorkbookWriter` is unchanged.

The existing JSZip-style `options.zip` (`compression: 'STORE' | 'DEFLATE'`,
`compressionOptions.level`) is mapped to archiver options, so existing calls
such as `writeFile(path, {zip: {compression: 'STORE'}})` keep working.
Archiver options (`store`, `zlib`) can also be passed directly.

## Placeholder for missing or invalid images (on by default)

Before writing each image, it is checked that it is really an image, using
the first bytes of the file (PNG, JPEG, GIF, BMP or TIFF). If an image is
missing, unreadable, fails to download, or is not an image (for example an
HTML error page saved as `.png`), it is replaced by a placeholder and the write
carries on.

- The default placeholder is `lib/xlsx/media/placeholder.png`, a grey
  "Image not available" image.
- Any known image format is accepted whatever the `extension` says, because
  callers often label PNGs as `jpg` and Excel displays them anyway.
- Media with other extensions (`emf`, `wmf`, ...) is not checked.
- To fail the whole write on a missing or invalid image instead, pass
  `placeholder: false`.

## Images from a URL

`addImage` accepts a `url`. The image is downloaded while the file is written,
so it never touches the disk:

```js
const imageId = workbook.addImage({url: 'https://cdn.example.com/a.png', extension: 'png'});
worksheet.addImage(imageId, {tl: {col: 1, row: 1}, ext: {width: 50, height: 50}});
```

- Up to `concurrency` downloads run ahead of the writer, and at most
  `concurrency` downloaded images wait to be written at a time, so memory stays
  bounded (`concurrency` × image size).
- Redirects are followed. A non-2xx response, timeout, network error, an image
  over `maxBytes`, or a body that is not an image gives the placeholder.
- No retries, and nothing is cached: the same URL added twice is downloaded
  twice.
- Images are embedded as downloaded: they are not rotated using their EXIF
  orientation or resized.

## Options

Pass them as `media` in the write options:

```js
await workbook.xlsx.writeFile(path, {
  media: {
    placeholder: '/path/to/other.png', // filename or Buffer; false = fail the write instead
    onError: (error, medium) => logger.warn('Image replaced', medium.url || medium.filename, error.message),
    concurrency: 8, // url downloads in flight / waiting to be written
    timeout: 30000, // ms per url download, headers and body
    maxBytes: 20 * 1024 * 1024, // larger downloads get the placeholder
    headers: {}, // extra request headers for url downloads
  },
});
```

`onError` is called once for each image that was replaced. `error.code` is
`ENOENT` (missing file), `EINVALIDIMAGE` (not an image) or `ETIMEDOUT`
(download timed out). An HTTP failure sets `error.statusCode`.

The streaming `WorkbookWriter` (`Excel.stream.xlsx`) does not support `url`
or the placeholder.