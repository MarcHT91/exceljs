const fs = require('fs');
const {pipeline} = require('readable-stream');
const unzip = require('unzipper');
const tmp = require('tmp');
const AbstractWorkbookReader = require('./abstract-workbook-reader');
const {
  createZipEntryLimiter,
  getZipLimits,
  isUnknownZipEntrySize,
  validateZipEntry,
} = require('../../utils/zip-limits');

tmp.setGracefulCleanup();

// Drains a zip entry that no parser consumed, so the archive can advance.
// Used for entries whose size is unknown up front (data descriptor): they are
// wrapped in a limiter that enforces the zip limits while draining.
function drainZipEntry(stream) {
  return new Promise((resolve, reject) => {
    stream.on('error', reject);
    stream.on('end', resolve);
    stream.resume();
  });
}

class WorkbookReader extends AbstractWorkbookReader {
  _getStream(input) {
    if (input.pipe) {
      return input;
    }
    if (typeof input === 'string') {
      return fs.createReadStream(input);
    }
    throw new Error(`Could not recognise input: ${input}`);
  }

  async *[Symbol.asyncIterator]() {
    for await (const {eventType, value} of this.parse()) {
      if (eventType === 'worksheet') {
        yield value;
      }
    }
  }

  async *flushQueue(force) {
    if (!force && !this.isDirectReady()) return;
    if (this.waitingWorksheets.length === 0) return;
    const queue = this.waitingWorksheets;
    this.waitingWorksheets = [];
    try {
      for (const waitingWorksheet of queue) {
        const {sheetNo, path, tempFileCleanupCallback} = waitingWorksheet;
        const fileStream = fs.createReadStream(path);
        yield* this._parseWorksheet(fileStream, sheetNo);
        tempFileCleanupCallback();
        waitingWorksheet.cleanedUp = true;
      }
    } finally {
      // Cleanup temp files of worksheets that were not fully parsed, e.g. when
      // the consumer aborts iteration prematurely (exceljs/exceljs#2147).
      for (const waitingWorksheet of queue) {
        if (!waitingWorksheet.cleanedUp) {
          waitingWorksheet.tempFileCleanupCallback();
          waitingWorksheet.cleanedUp = true;
        }
      }
    }
  }

  async *queueWorksheet(entry, sheetNo) {
    if (this.isDirectReady()) {
      yield* this._parseWorksheet(entry, sheetNo);
      return;
    }

    await new Promise((resolve, reject) => {
      tmp.file((err, path, fd, tempFileCleanupCallback) => {
        if (err) {
          reject(err);
          return;
        }
        this.waitingWorksheets.push({sheetNo, path, tempFileCleanupCallback, cleanedUp: false});

        pipeline(entry, fs.createWriteStream(path), e => {
          if (e) {
            reject(e);
            return;
          }
          resolve();
        });
      });
    });
  }

  async *parse(input, options) {
    if (options) {
      this.options = options;
      this.zipLimits = getZipLimits(this.options);
    }
    const stream = (this.stream = this._getStream(input || this.input));
    const zip = stream.pipe(unzip.Parse({forceStream: true}));

    try {
      let totalUncompressedSize = 0;
      for await (const entry of zip) {
        const entryData = entry.vars || entry._data || entry;
        const entrySize = Number(
          entryData.uncompressedSize !== undefined ? entryData.uncompressedSize : entry.size
        );
        const unknownEntrySize =
          entry.type !== 'Directory' && isUnknownZipEntrySize(entry, entryData, entrySize);
        // Entries with an unknown size (data descriptor) are only validated
        // while they are read, through a limiter that enforces the zip limits.
        const entryStream = unknownEntrySize
          ? createZipEntryLimiter(entry, this.zipLimits, totalUncompressedSize)
          : entry;
        if (entry.type !== 'Directory') {
          totalUncompressedSize = validateZipEntry(
            {name: entry.path, size: entry.size, vars: entry.vars},
            this.zipLimits,
            totalUncompressedSize
          );
        }
        let match;
        let sheetNo;
        let entryConsumed = false;
        switch (entry.path) {
          case '_rels/.rels':
            break;
          case 'xl/_rels/workbook.xml.rels':
            await this._parseRels(entryStream);
            entryConsumed = true;
            break;
          case 'xl/workbook.xml':
            await this._parseWorkbook(entryStream);
            entryConsumed = true;
            break;
          case 'xl/sharedStrings.xml':
            yield* this._parseSharedStrings(entryStream);
            entryConsumed = true;
            break;
          case 'xl/styles.xml':
            await this._parseStyles(entryStream);
            entryConsumed = true;
            break;
          default:
            if (entry.path.match(/xl\/worksheets\/_rels\/sheet\d+[.]xml.rels/)) {
              match = entry.path.match(/xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/);
              sheetNo = match[1];
              yield* this._parseHyperlinks(entryStream, sheetNo);
              entryConsumed = true;
              break;
            }

            if (entry.path.match(/xl\/worksheets\/sheet\d+[.]xml/)) {
              match = entry.path.match(/xl\/worksheets\/sheet(\d+)[.]xml/);
              sheetNo = match[1];
              yield* this.queueWorksheet(entryStream, sheetNo);
              entryConsumed = true;
            }
            break;
        }
        yield* this.flushQueue();
        if (!entryConsumed) {
          if (unknownEntrySize) {
            await drainZipEntry(entryStream);
          } else {
            await entry.autodrain().promise();
          }
        }
        if (unknownEntrySize) {
          totalUncompressedSize += entryStream.bytesRead();
        }
      }
      yield* this.flushQueue(true);
    } finally {
      // Cleanup temp files of worksheets that were queued but never parsed,
      // e.g. when the consumer aborts iteration prematurely (exceljs/exceljs#2147).
      for (const waitingWorksheet of this.waitingWorksheets) {
        if (!waitingWorksheet.cleanedUp) {
          waitingWorksheet.tempFileCleanupCallback();
          waitingWorksheet.cleanedUp = true;
        }
      }
      this.waitingWorksheets = [];
    }
  }

  isDirectReady() {
    return this.model && this.workbookRels && this._parsedStyles && this._parsedSharedStrings;
  }
}

// for reference - these are the valid values for options
WorkbookReader.Options = AbstractWorkbookReader.Options;

module.exports = WorkbookReader;
