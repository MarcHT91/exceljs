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