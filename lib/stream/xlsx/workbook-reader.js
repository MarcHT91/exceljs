const fs = require('fs');
const {pipeline} = require('readable-stream');
const unzip = require('unzipper');
const tmp = require('tmp');
const AbstractWorkbookReader = require('./abstract-workbook-reader');

tmp.setGracefulCleanup();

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
    for (const {sheetNo, path, tempFileCleanupCallback} of queue) {
      const fileStream = fs.createReadStream(path);
      yield* this._parseWorksheet(fileStream, sheetNo);
      tempFileCleanupCallback();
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
        this.waitingWorksheets.push({sheetNo, path, tempFileCleanupCallback});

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
    if (options) this.options = options;
    const stream = (this.stream = this._getStream(input || this.input));
    const zip = stream.pipe(unzip.Parse({forceStream: true}));

    for await (const entry of zip) {
      let match;
      let sheetNo;
      switch (entry.path) {
        case '_rels/.rels':
          break;
        case 'xl/_rels/workbook.xml.rels':
          await this._parseRels(entry);
          break;
        case 'xl/workbook.xml':
          await this._parseWorkbook(entry);
          break;
        case 'xl/sharedStrings.xml':
          yield* this._parseSharedStrings(entry);
          break;
        case 'xl/styles.xml':
          await this._parseStyles(entry);
          break;
        default:
          if (entry.path.match(/xl\/worksheets\/_rels\/sheet\d+[.]xml.rels/)) {
            match = entry.path.match(/xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/);
            sheetNo = match[1];
            yield* this._parseHyperlinks(entry, sheetNo);
            break;
          }

          if (entry.path.match(/xl\/worksheets\/sheet\d+[.]xml/)) {
            match = entry.path.match(/xl\/worksheets\/sheet(\d+)[.]xml/);
            sheetNo = match[1];
            yield* this.queueWorksheet(entry, sheetNo);
          }
          break;
      }
      yield* this.flushQueue();
      await entry.autodrain().promise();
    }
    yield* this.flushQueue(true);
  }

  isDirectReady() {
    return this.model && this.workbookRels && this._parsedStyles && this._parsedSharedStrings;
  }
}

// for reference - these are the valid values for options
WorkbookReader.Options = AbstractWorkbookReader.Options;

module.exports = WorkbookReader;
