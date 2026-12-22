const {v4: uuidv4} = require('uuid');
const _ = require('../utils/under-dash');

const colCache = require('../utils/col-cache');
const Range = require('./range');
const Row = require('./row');
const Column = require('./column');
const Enums = require('./enums');
const Image = require('./image');
const Shape = require('./shape');
const Table = require('./table');
const DataValidations = require('./data-validations');
const {makePivotTable} = require('./pivot-table');
const FormCheckbox = require('./form-checkbox');
const Encryptor = require('../utils/encryptor');
const ColumnFlatter = require('../utils/column-flatter');

// Worksheet requirements
//  Operate as sheet inside workbook or standalone
//  Load and Save from file and stream
//  Access/Add/Delete individual cells
//  Manage column widths and row heights

class Worksheet {
  constructor(options) {
    options = options || {};
    this._workbook = options.workbook;

    // in a workbook, each sheet will have a number
    this.id = options.id;
    this.orderNo = options.orderNo;

    // and a name
    this.name = options.name;

    // add a state
    this.state = options.state || 'visible';

    // rows allows access organised by row. Sparse array of arrays indexed by row-1, col
    // Note: _rows is zero based. Must subtract 1 to go from cell.row to index
    this._rows = [];

    // column definitions
    this._columns = null;

    // column keys (addRow convenience): key ==> this._collumns index
    this._keys = {};

    // keep record of all merges
    this._merges = {};

    // record of all row and column pageBreaks
    this.rowBreaks = [];
    this.colBreaks = [];

    // for tabColor, default row height, outline levels, etc
    this.properties = Object.assign(
      {},
      {
        defaultRowHeight: 15,
        dyDescent: 55,
        outlineLevelCol: 0,
        outlineLevelRow: 0,
        outlineProperties: {
          summaryBelow: true,
          summaryRight: true,
        },
      },
      options.properties
    );

    // for all things printing
    this.pageSetup = Object.assign(
      {},
      {
        margins: {
          left: 0.7,
          right: 0.7,
          top: 0.75,
          bottom: 0.75,
          header: 0.3,
          footer: 0.3,
        },
        orientation: 'portrait',
        horizontalDpi: 4294967295,
        verticalDpi: 4294967295,
        fitToPage: !!(
          options.pageSetup &&
          (options.pageSetup.fitToWidth || options.pageSetup.fitToHeight) &&
          !options.pageSetup.scale
        ),
        pageOrder: 'downThenOver',
        blackAndWhite: false,
        draft: false,
        cellComments: 'None',
        errors: 'displayed',
        scale: 100,
        fitToWidth: 1,
        fitToHeight: 1,
        paperSize: undefined,
        showRowColHeaders: false,
        showGridLines: false,
        firstPageNumber: undefined,
        horizontalCentered: false,
        verticalCentered: false,
        rowBreaks: null,
        colBreaks: null,
      },
      options.pageSetup
    );

    this.headerFooter = Object.assign(
      {},
      {
        differentFirst: false,
        differentOddEven: false,
        oddHeader: null,
        oddFooter: null,
        evenHeader: null,
        evenFooter: null,
        firstHeader: null,
        firstFooter: null,
      },
      options.headerFooter
    );

    this.hfImages = [];

    this.dataValidations = new DataValidations();

    // for freezepanes, split, zoom, gridlines, etc
    this.views = options.views || [];

    this.autoFilter = options.autoFilter || null;

    // for images, etc
    this._media = [];

    // for shapes
    this.shapes = [];

    // worksheet protection
    this.sheetProtection = null;

    // for tables
    this.tables = {};

    this.pivotTables = [];

    this.conditionalFormattings = [];

    // for form controls (legacy checkboxes, etc.)
    this.formControls = [];

    // for table updating
    this.isSplicing = false;
  }

  get name() {
    return this._name;
  }

  set name(name) {
    if (name === undefined) {
      name = `sheet${this.id}`;
    }

    if (this._name === name) return;

    if (typeof name !== 'string') {
      throw new Error('The name has to be a string.');
    }

    if (name === '') {
      throw new Error('The name can\'t be empty.');
    }

    if (name === 'History') {
      throw new Error('The name "History" is protected. Please use a different name.');
    }

    // Illegal character in worksheet name: asterisk (*), question mark (?),
    // colon (:), forward slash (/ \), or bracket ([])
    if (/[*?:/\\[\]]/.test(name)) {
      throw new Error(
        `Worksheet name ${name} cannot include any of the following characters: * ? : \\ / [ ]`
      );
    }

    if (/(^')|('$)/.test(name)) {
      throw new Error(
        `The first or last character of worksheet name cannot be a single quotation mark: ${name}`
      );
    }

    if (name && name.length > 31) {
      // eslint-disable-next-line no-console
      console.warn(`Worksheet name ${name} exceeds 31 chars. This will be truncated`);
      name = name.substring(0, 31);
    }

    if (
      this._workbook._worksheets.find(
        ws => ws && ws !== this && ws.name.toLowerCase() === name.toLowerCase()
      )
    ) {
      throw new Error(`Worksheet name already exists: ${name}`);
    }

    this._name = name;
  }

  get workbook() {
    return this._workbook;
  }

  // when you're done with this worksheet, call this to remove from workbook
  destroy() {
    this._workbook.removeWorksheetEx(this);
  }

  // Get the bounding range of the cells in this worksheet
  get dimensions() {
    const dimensions = new Range();
    this._rows.forEach(row => {
      if (row) {
        const rowDims = row.dimensions;
        if (rowDims) {
          dimensions.expand(row.number, rowDims.min, row.number, rowDims.max);
        }
      }
    });
    return dimensions;
  }

  // =========================================================================
  // Columns

  // get the current columns array.
  get columns() {
    return this._columns;
  }

  // set the columns from an array of column definitions.
  // Note: any headers defined will overwrite existing values.
  set columns(value) {
    // calculate max header row count
    this._headerRowCount = value.reduce((pv, cv) => {
      const headerCount = (cv.header && 1) || (cv.headers && cv.headers.length) || 0;
      return Math.max(pv, headerCount);
    }, 0);

    // construct Column objects
    let count = 1;
    const columns = (this._columns = []);
    value.forEach(defn => {
      const column = new Column(this, count++, false);
      columns.push(column);
      column.defn = defn;
    });
  }

  makeColumns(input) {
    const flatter = new ColumnFlatter(input);
    const merges = flatter.getMerges();
    const rows = flatter.getRows();

    this.columns = flatter.getColumns();

    this.views.push({state: 'frozen', ySplit: rows.length});

    this.addRows(rows.map(row => row.map(item => item?.title || item?.id || null)));

    merges.forEach(item => {
      this.mergeCells(item);
    });

    return {rows};
  }

  getColumnKey(key) {
    return this._keys[key];
  }

  setColumnKey(key, value) {
    this._keys[key] = value;
  }

  deleteColumnKey(key) {
    delete this._keys[key];
  }

  eachColumnKey(f) {
    _.each(this._keys, f);
  }

  // get a single column by col number. If it doesn't exist, create it and any gaps before it
  getColumn(c) {
    if (typeof c === 'string') {
      // if it matches a key'd column, return that
      const col = this._keys[c];
      if (col) return col;

      // otherwise, assume letter
      c = colCache.l2n(c);
    }
    if (!this._columns) {
      this._columns = [];
    }
    if (c > this._columns.length) {
      let n = this._columns.length + 1;
      while (n <= c) {
        this._columns.push(new Column(this, n++));
      }
    }
    return this._columns[c - 1];
  }

  spliceColumns(start, count, ...inserts) {
    this.isSplicing = true;
    const rows = this._rows;
    const nRows = rows.length;
    // get a list of merged cells affected by this change. Merge cells that are in the start or after the start range.
    const mergeItems = Object.values(this._merges).filter(
      merge => merge.model.left > start || (merge.left < start && merge.model.right > start)
    );
    if (inserts.length > 0) {
      // must iterate over all rows whether they exist yet or not
      for (let i = 0; i < nRows; i++) {
        const rowArguments = [start, count];
        // eslint-disable-next-line no-loop-func
        inserts.forEach(insert => {
          rowArguments.push(insert[i] || null);
        });
        const row = this.getRow(i + 1);
        // eslint-disable-next-line prefer-spread
        row.splice.apply(row, rowArguments);
      }
    } else {
      // Iterate through mergeItems and move the merge to one column left
      mergeItems.forEach(mergeItem => {
        const {model, range} = mergeItem;
        const leftCol = model.left < start ? model.left : model.left - count;
        const rightCol = model.right - count;
        const topRow = model.top;
        const bottomRow = model.bottom;
        const newMergeRange = `${this.getColumn(leftCol).letter}${topRow}:${
          this.getColumn(rightCol).letter
        }${bottomRow}`;
        this.unMergeCells(range);
        if (model.left > start) {
          // Move cell value in the top left corner before merging
          const sourceCell = this.getCell(topRow, model.left);
          const targetCell = this.getCell(topRow, leftCol);
          targetCell.value = sourceCell.value;
          sourceCell.value = null;
          targetCell.style = sourceCell.style;
          sourceCell.style = {};
        }

        this.mergeCells(newMergeRange);
      });
      // nothing to insert, so just splice all rows
      this._rows.forEach(r => {
        if (r) {
          r.splice(start, count);
        }
      });
    }

    // splice column definitions
    const nExpand = inserts.length - count;
    const nKeep = start + count;
    const nEnd = this._columns.length;
    if (nExpand < 0) {
      for (let i = start + inserts.length; i <= nEnd; i++) {
        this.getColumn(i).defn = this.getColumn(i - nExpand).defn;
      }
    } else if (nExpand > 0) {
      for (let i = nEnd; i >= nKeep; i--) {
        this.getColumn(i + nExpand).defn = this.getColumn(i).defn;
      }
    }
    for (let i = start; i < start + inserts.length; i++) {
      this.getColumn(i).defn = null;
    }
    this._updateObjectsRefCol(start, nExpand);

    // account for defined names
    this.workbook.definedNames.spliceColumns(this.name, start, count, inserts.length);
    this.isSplicing = false;
  }

  get lastColumn() {
    return this.getColumn(this.columnCount);
  }

  get columnCount() {
    let maxCount = 0;
    this.eachRow(row => {
      maxCount = Math.max(maxCount, row.cellCount);
    });
    return maxCount;
  }

  get actualColumnCount() {
    // performance nightmare - for each row, counts all the columns used
    const counts = [];
    let count = 0;
    this.eachRow(row => {
      row.eachCell(({col}) => {
        if (!counts[col]) {
          counts[col] = true;
          count++;
        }
      });
    });
    return count;
  }

  _updateObjectsRefCol(colPos, nbCols) {
    if (nbCols > 0) {
      // Added cols
      this._updateTablesColAdd(colPos, nbCols);
      this._updateMediaColAdd(colPos, nbCols);
    } else if (nbCols < 0) {
      // Removed cols
      this._updateTablesColDel(colPos, nbCols);
      this._updateMediaColDel(colPos, nbCols);
    }
  }

  // update tables when columns are added
  _updateTablesColAdd(colPos, nbCols) {
    this.getTables().forEach(table => {
      const {tl, br} = colCache.decodeEx(table.table.tableRef);
      if (tl.col > colPos) {
        // Add col(s) at the left of the table
        table.ref = `${colCache.getAddress(tl.row, tl.col + nbCols).address}:${
          colCache.getAddress(br.row, br.col + nbCols).address
        }`;
        table.commit();
      } else if (tl.col <= colPos && br.col >= colPos) {
        // Add col(s) in table
        const colToInsertPos = colPos - tl.col;
        for (let i = 0; i < nbCols; i++) {
          const colValues = [];
          for (let j = 1; j < table.height + 1; j++) {
            const cell = this.getCell(tl.row + j, colPos + i);
            colValues.push(cell.value);
          }
          const defn = {
            name: this.getCell(tl.row, colPos + i).value || 'Column 0',
          };
          table.addColumn(defn, colValues, colToInsertPos + i);
        }
        table.commit();
      }
    });
  }

  // update tables when columns are removed
  _updateTablesColDel(colPos, nbCols) {
    this.getTables().forEach(table => {
      const {tl, br} = colCache.decodeEx(table.table.tableRef);
      const colDest = colPos - nbCols - 1; // Last col to delete
      if (tl.col >= colPos && colDest >= br.col) {
        // Delete cols including a table
        this.removeTable(table.name);
      } else if (colDest >= tl.col && colDest <= br.col) {
        // Delete col(s) in a table (starting column position inside or from left of the table)
        const startColToDeletePos = colPos - tl.col;
        if (startColToDeletePos < 0) {
          const nbColsToDelete = colDest - tl.col + 1;
          table.removeColumns(0, nbColsToDelete);
          const nbColsDeletedLeft = nbCols + nbColsToDelete;
          table.ref = `${colCache.getAddress(tl.row, tl.col + nbColsDeletedLeft).address}:${
            colCache.getAddress(br.row, br.col + nbCols).address
          }`;
          table.commit();
        } else {
          const nbColsToDelete = colDest - colPos + 1;
          table.removeColumns(startColToDeletePos, nbColsToDelete);
          table.commit();
        }
      } else if (colDest > br.col && colPos >= tl.col && colPos <= br.col) {
        // Delete col(s) in a table (starting column position inside and deletion ending outside of the table)
        const startColToDeletePos = colPos - tl.col;
        const nbColsToDelete = br.col - colPos + 1;
        table.removeColumns(startColToDeletePos, nbColsToDelete);
        table.ref = `${colCache.getAddress(tl.row, tl.col).address}:${
          colCache.getAddress(br.row, br.col - nbColsToDelete).address
        }`;
        table.commit();
      } else if (colDest < tl.col) {
        // Delete col(s) at the left of a table
        table.ref = `${colCache.getAddress(tl.row, tl.col + nbCols).address}:${
          colCache.getAddress(br.row, br.col + nbCols).address
        }`;
        table.commit();
      }
    });
  }

  // update media when columns are added
  _updateMediaColAdd(colPos, nbCols) {
    colPos -= 1;
    this._media.forEach(medium => {
      if (typeof medium.range !== 'undefined') {
        const {tl} = medium.range;
        const {br} = medium.range;
        if (typeof tl !== 'undefined' && typeof br !== 'undefined' && tl.col >= colPos) {
          // Add col before medium
          tl.col += nbCols;
          br.col += nbCols;
        }
      }
    });
  }

  // update media when columns are removed
  _updateMediaColDel(colPos, nbCols) {
    colPos -= 1;
    const colDest = colPos - nbCols - 1;
    this._media.forEach(medium => {
      if (typeof medium.range !== 'undefined') {
        const {tl} = medium.range;
        const {br} = medium.range;
        if (typeof tl !== 'undefined' && typeof br !== 'undefined' && colDest < tl.col) {
          // Delete col(s) before medium
          tl.col += nbCols;
          br.col += nbCols;
        } else if (
          typeof tl !== 'undefined' &&
          typeof br !== 'undefined' &&
          colPos < tl.col &&
          colDest >= tl.col
        ) {
          // Delete col(s) before medium and after top anchor
          const diff = tl.col - colPos;
          tl.col -= diff;
          br.col -= diff;
        }
      }
    });
  }

  // =========================================================================
  // Rows

  _commitRow() {
    // nop - allows streaming reader to fill a document
  }

  get _lastRowNumber() {
    // need to cope with results of splice
    const rows = this._rows;
    let n = rows.length;
    while (n > 0 && rows[n - 1] === undefined) {
      n--;
    }
    return n;
  }

  get _nextRow() {
    return this._lastRowNumber + 1;
  }

  get lastRow() {
    if (this._rows.length) {
      return this._rows[this._rows.length - 1];
    }
    return undefined;
  }

  // find a row (if exists) by row number
  findRow(r) {
    return this._rows[r - 1];
  }

  // find multiple rows (if exists) by row number
  findRows(start, length) {
    return this._rows.slice(start - 1, start - 1 + length);
  }

  get rowCount() {
    return this._lastRowNumber;
  }

  get actualRowCount() {
    // counts actual rows that have actual data
    let count = 0;
    this.eachRow(() => {
      count++;
    });
    return count;
  }

  // get a row by row number.
  getRow(r) {
    let row = this._rows[r - 1];
    if (!row) {
      row = this._rows[r - 1] = new Row(this, r);
    }
    return row;
  }

  // get multiple rows by row number.
  getRows(start, length) {
    if (length < 1) return undefined;
    const rows = [];
    for (let i = start; i < start + length; i++) {
      rows.push(this.getRow(i));
    }
    return rows;
  }

  addRow(value, style = 'n') {
    const rowNo = this._nextRow;
    const row = this.getRow(rowNo);
    row.values = value;
    this._setStyleOption(rowNo, style[0] === 'i' ? style : 'n');
    return row;
  }

  addRows(value, style = 'n') {
    const rows = [];
    value.forEach(row => {
      rows.push(this.addRow(row, style));
    });
    return rows;
  }

  insertRow(pos, value, style = 'n') {
    this.spliceRows(pos, 0, value);
    this._setStyleOption(pos, style);
    return this.getRow(pos);
  }

  insertRows(pos, values, style = 'n') {
    this.spliceRows(pos, 0, ...values);
    if (style !== 'n') {
      // copy over the styles
      for (let i = 0; i < values.length; i++) {
        if (style[0] === 'o' && this.findRow(values.length + pos + i) !== undefined) {
          this._copyStyle(values.length + pos + i, pos + i, style[1] === '+');
        } else if (style[0] === 'i' && this.findRow(pos - 1) !== undefined) {
          this._copyStyle(pos - 1, pos + i, style[1] === '+');
        }
      }
    }
    return this.getRows(pos, values.length);
  }

  // set row at position to same style as of either pervious row (option 'i') or next row (option 'o')
  _setStyleOption(pos, style = 'n') {
    if (style[0] === 'o' && this.findRow(pos + 1) !== undefined) {
      this._copyStyle(pos + 1, pos, style[1] === '+');
    } else if (style[0] === 'i' && this.findRow(pos - 1) !== undefined) {
      this._copyStyle(pos - 1, pos, style[1] === '+');
    }
  }

  _copyStyle(src, dest, styleEmpty = false) {
    const rSrc = this.getRow(src);
    const rDst = this.getRow(dest);
    rDst.style = Object.freeze({...rSrc.style});
    // eslint-disable-next-line no-loop-func
    rSrc.eachCell({includeEmpty: styleEmpty}, (cell, colNumber) => {
      rDst.getCell(colNumber).style = Object.freeze({...cell.style});
    });
    rDst.height = rSrc.height;
  }

  duplicateRow(rowNum, count, insert = false) {
    // create count duplicates of rowNum
    // either inserting new or overwriting existing rows

    const rSrc = this._rows[rowNum - 1];
    const inserts = new Array(count).fill(rSrc.values);
    this.spliceRows(rowNum + 1, insert ? 0 : count, ...inserts);

    // now copy styles...
    for (let i = 0; i < count; i++) {
      const rDst = this._rows[rowNum + i];
      rDst.style = rSrc.style;
      rDst.height = rSrc.height;
      // eslint-disable-next-line no-loop-func
      rSrc.eachCell({includeEmpty: true}, (cell, colNumber) => {
        rDst.getCell(colNumber).style = cell.style;
      });
    }
  }

  duplicateRows({initialRow, length = 1, firstRowToPaste = initialRow, copiesAmount = 1}) {
    //Get requested rows
    const rSrc = this.getRows(initialRow, length);
    //Get their values for later pasting
    const inserts = rSrc.map(row => row.values);

    //Loops through the copies amount requested
    for (let i = 0; i < copiesAmount; i++) {
      this.spliceRows(firstRowToPaste + (i * length + 1), 1, ...inserts); //Inserts the row with new values

      // Copy the original style to the pasted copy
      rSrc.forEach((row, index) => {
        this.getRow(firstRowToPaste + (i * length + 1) + index).eachCell(
          {includeEmpty: true},
          (cell, col) => {
            cell.style = row.findCell(col)?.style;
            cell.height = row.findCell(col)?.height;
            cell.width = row.findCell(col)?.width;
          }
        );
      });
    }
  }

  spliceRows(start, count, ...inserts) {
    // same problem as row.splice, except worse.
    this.isSplicing = true;
    const nKeep = start + count;
    const nInserts = inserts.length;
    const nExpand = nInserts - count;
    const nEnd = this._rows.length;
    let i;
    let rSrc;
    if (nExpand < 0) {
      // remove rows from (start + nInserts) to (start + count - 1)
      if (start === nEnd) {
        this._rows[nEnd - 1] = undefined;
      }
      for (i = nKeep; i <= nEnd; i++) {
        // remove rows from (start + nInserts) to (nEnd + nInserts - count)
        // by copying rows that are to be kept below the splice
        rSrc = this._rows[i - 1];
        if (rSrc) {
          const rDst = this.getRow(i + nExpand);
          rDst.values = rSrc.values;
          rDst.style = rSrc.style;
          rDst.height = rSrc.height;
          // eslint-disable-next-line no-loop-func
          rSrc.eachCell({includeEmpty: true}, (cell, colNumber) => {
            rDst.getCell(colNumber).style = cell.style;

            // remerge cells accounting for insert offset
            if (cell._value.constructor.name === 'MergeValue') {
              const cellToBeMerged = this.getRow(cell._row._number + nInserts).getCell(colNumber);
              const prevMaster = cell._value._master;
              const newMaster = this.getRow(prevMaster._row._number + nInserts).getCell(
                prevMaster._column._number
              );
              cellToBeMerged.merge(newMaster);
            }
          });
          this._rows[i - 1] = undefined;
        } else {
          this._rows[i + nExpand - 1] = undefined;
        }
      }

      // Previous for-loop block will copy existing rows into range
      // from (start + nInserts) to (nEnd + nInserts - count).
      // It will not remove some or all rows in the range
      // from (start) to (start + count) if there's not enough
      // existing rows that need to be moved, e.g. when
      //   (start + count) > (nEnd + nInserts - count)
      // or when (2*count) > (nEnd - start + nInserts).
      // This for-loop block deletes those rows that won't be
      // overwritten either by existing rows or by the inserted rows.
      const nTo = nKeep - 1; // Last row that should be deleted.
      let nFrom = start + nInserts; // First row that should be deleted
      if (nEnd + nInserts - count + 1 > start + nInserts) {
        // Last row that the move has deleted (if there was a move)
        nFrom = nEnd + nInserts - count + 1;
      }
      for (i = nFrom; i <= nTo; i++) {
        this._rows[i - 1] = undefined;
      }
    } else if (nExpand > 0) {
      // insert new cells
      for (i = nEnd; i >= nKeep; i--) {
        rSrc = this._rows[i - 1];
        if (rSrc) {
          const rDst = this.getRow(i + nExpand);
          rDst.values = rSrc.values;
          rDst.style = rSrc.style;
          rDst.height = rSrc.height;
          // eslint-disable-next-line no-loop-func
          rSrc.eachCell({includeEmpty: true}, (cell, colNumber) => {
            rDst.getCell(colNumber).style = cell.style;

            // remerge cells accounting for insert offset
            if (cell._value.constructor.name === 'MergeValue') {
              const cellToBeMerged = this.getRow(cell._row._number + nInserts).getCell(colNumber);
              const prevMaster = cell._value._master;
              const newMaster = this.getRow(prevMaster._row._number + nInserts).getCell(
                prevMaster._column._number
              );
              cellToBeMerged.merge(newMaster);
            }
          });
        } else {
          this._rows[i + nExpand - 1] = undefined;
        }
      }
    }

    // now copy over the new values
    for (i = 0; i < nInserts; i++) {
      const rDst = this.getRow(start + i);
      rDst.style = {};
      rDst.values = inserts[i];
    }
    this._updateObjectsRefRow(start, nExpand);

    // account for defined names
    this.workbook.definedNames.spliceRows(this.name, start, count, nInserts);
    this.isSplicing = false;
  }

  // iterate over every row in the worksheet, including maybe empty rows
  eachRow(options, iteratee) {
    if (!iteratee) {
      iteratee = options;
      options = undefined;
    }
    if (options && options.includeEmpty) {
      const n = this._rows.length;
      for (let i = 1; i <= n; i++) {
        iteratee(this.getRow(i), i);
      }
    } else {
      this._rows.forEach(row => {
        if (row && row.hasValues) {
          iteratee(row, row.number);
        }
      });
    }
  }

  // return all rows as sparse array
  getSheetValues() {
    const rows = [];
    this._rows.forEach(row => {
      if (row) {
        rows[row.number] = row.values;
      }
    });
    return rows;
  }

  // update objects (table, image, etc.) reference row
  _updateObjectsRefRow(rowPos, nbRows) {
    if (nbRows > 0) {
      // Added rows
      this._updateTablesRowAdd(rowPos, nbRows);
      this._updateMediaRowAdd(rowPos, nbRows);
    } else if (nbRows < 0) {
      // Removed rows
      this._updateTablesRowDel(rowPos, nbRows);
      this._updateMediaRowDel(rowPos, nbRows);
    }
  }

  // update tables when rows are added
  _updateTablesRowAdd(rowPos, nbRows) {
    this.getTables().forEach(table => {
      const {tl, br} = colCache.decodeEx(table.table.tableRef);
      if (tl.row >= rowPos) {
        // Add row(s) before table
        table.ref = `${colCache.getAddress(tl.row + nbRows, tl.col).address}:${
          colCache.getAddress(br.row + nbRows, br.col).address
        }`;
        table.commit();
      } else if (tl.row < rowPos && br.row >= rowPos) {
        // Add row(s) in table
        const rowToInsertPos = rowPos - tl.row - 1;
        for (let i = 0; i < nbRows; i++) {
          const rowValues = [];
          const row = this.getRow(rowPos + i);
          for (let j = 0; j < table.width; j++) {
            const cell = row.getCell(tl.col + j);
            rowValues.push(cell.value);
          }
          table.addRow(rowValues, rowToInsertPos + i, true);
        }
        table.commit();
      }
    });
  }

  // update tables when rows are removed
  _updateTablesRowDel(rowPos, nbRows) {
    this.getTables().forEach(table => {
      const {tl, br} = colCache.decodeEx(table.table.tableRef);
      const rowDest = rowPos - nbRows - 1; // Last row to delete
      if (tl.row >= rowPos && rowDest >= br.row) {
        // Delete rows including a table
        this.removeTable(table.name);
      } else if (rowDest > tl.row && rowDest <= br.row) {
        // Delete row(s) in a table (starting row position inside or above the table)
        const startRowToDeletePos = rowPos - tl.row - 1;
        if (startRowToDeletePos < 0) {
          const nbRowsToDelete = rowDest - tl.row;
          table.removeRows(0, nbRowsToDelete, true);
          const nbRowsDeletedAbove = nbRows + nbRowsToDelete + 1;
          table.ref = `${colCache.getAddress(tl.row + nbRowsDeletedAbove, tl.col).address}:${
            colCache.getAddress(br.row + nbRows, br.col).address
          }`;
          table.commit();
        } else {
          const nbRowsToDelete = rowDest - rowPos + 1;
          table.removeRows(startRowToDeletePos, nbRowsToDelete, true);
          table.commit();
        }
      } else if (rowDest > br.row && rowPos > tl.row && rowPos <= br.row) {
        // Delete row(s) in a table (starting row position inside and deletion ending outside of the table)
        const startRowToDeletePos = rowPos - tl.row - 1;
        const nbRowsToDelete = br.row - rowPos + 1;
        table.removeRows(startRowToDeletePos, nbRowsToDelete, true);
        table.ref = `${colCache.getAddress(tl.row, tl.col).address}:${
          colCache.getAddress(br.row - nbRowsToDelete, br.col).address
        }`;
        table.commit();
      } else if (rowDest <= tl.row) {
        // Delete row(s) before a table
        table.ref = `${colCache.getAddress(tl.row + nbRows, tl.col).address}:${
          colCache.getAddress(br.row + nbRows, br.col).address
        }`;
        table.commit();
      }
    });
  }

  // update media when rows are added
  _updateMediaRowAdd(rowPos, nbRows) {
    rowPos -= 1;
    this._media.forEach(medium => {
      if (typeof medium.range !== 'undefined') {
        const {tl} = medium.range;
        const {br} = medium.range;
        if (typeof tl !== 'undefined' && typeof br !== 'undefined' && tl.row >= rowPos) {
          // Add row before medium
          tl.row += nbRows;
          br.row += nbRows;
        }
      }
    });
  }

  // update media when rows are removed
  _updateMediaRowDel(rowPos, nbRows) {
    rowPos -= 1;
    const rowDest = rowPos - nbRows;
    this._media.forEach(medium => {
      if (typeof medium.range !== 'undefined') {
        const {tl} = medium.range;
        const {br} = medium.range;
        if (typeof tl !== 'undefined' && typeof br !== 'undefined' && rowDest < tl.row) {
          // Delete row(s) before medium
          tl.row += nbRows;
          br.row += nbRows;
        } else if (
          typeof tl !== 'undefined' &&
          typeof br !== 'undefined' &&
          rowPos < tl.row &&
          rowDest >= tl.row
        ) {
          // Delete row(s) before medium and after top anchor
          const diff = tl.row - rowPos;
          tl.row -= diff;
          br.row -= diff;
        }
      }
    });
  }

  // =========================================================================
  // Cells

  // returns the cell at [r,c] or address given by r. If not found, return undefined
  findCell(r, c) {
    const address = colCache.getAddress(r, c);
    const row = this._rows[address.row - 1];
    return row ? row.findCell(address.col) : undefined;
  }

  // return the cell at [r,c] or address given by r. If not found, create a new one.
  getCell(r, c) {
    const address = colCache.getAddress(r, c);
    const row = this.getRow(address.row);
    return row.getCellEx(address);
  }

  // =========================================================================
  // Merge

  // convert the range defined by ['tl:br'], [tl,br] or [t,l,b,r] into a single 'merged' cell
  mergeCells(...cells) {
    const dimensions = new Range(cells);
    this._mergeCellsInternal(dimensions);
  }

  mergeCellsWithoutStyle(...cells) {
    const dimensions = new Range(cells);
    this._mergeCellsInternal(dimensions, true);
  }

  _mergeCellsInternal(dimensions, ignoreStyle) {
    // Excel worksheet grid is 1048576 rows by 16384 columns. A merge that
    // covers millions of cells used to allocate a Cell for every coordinate
    // and abort the process with a heap OOM. Reject those ranges first.
    if (
      dimensions.top < 1 ||
      dimensions.left < 1 ||
      dimensions.bottom > 1048576 ||
      dimensions.right > 16384
    ) {
      throw new Error(
        'Out of bounds. Excel supports rows from 1 to 1048576 and columns from 1 to 16384'
      );
    }
    if (dimensions.count > 1000000) {
      throw new Error(`Merge range ${dimensions} is too large (${dimensions.count} cells)`);
    }

    const master = this.getCell(dimensions.top, dimensions.left);
    // check cells aren't already merged
    if (master.isMerged) {
      throw new Error('Cannot merge already merged cells');
    }
    // apply merge
    for (let i = dimensions.top; i <= dimensions.bottom; i++) {
      for (let j = dimensions.left; j <= dimensions.right; j++) {
        // merge all but the master cell
        if (i > dimensions.top || j > dimensions.left) {
          let cell = this.getCell(i, j);
          // check cells aren't already merged
          if (cell.isMerged) {
            throw new Error('Cannot merge already merged cells');
          }
          cell.merge(master, ignoreStyle);
        }
      }
    }

    // index merge
    this._merges[master.address] = dimensions;
  }

  _unMergeMaster(master) {
    // master is always top left of a rectangle
    const merge = this._merges[master.address];
    if (merge) {
      for (let i = merge.top; i <= merge.bottom; i++) {
        for (let j = merge.left; j <= merge.right; j++) {
          this.getCell(i, j).unmerge();
        }
      }
      delete this._merges[master.address];
    }
  }

  get hasMerges() {
    // return true if this._merges has a merge object
    return _.some(this._merges, Boolean);
  }

  // scan the range defined by ['tl:br'], [tl,br] or [t,l,b,r] and if any cell is part of a merge,
  // un-merge the group. Note this function can affect multiple merges and merge-blocks are
  // atomic - either they're all merged or all un-merged.
  unMergeCells(...cells) {
    const dimensions = new Range(cells);

    // find any cells in that range and unmerge them
    for (let i = dimensions.top; i <= dimensions.bottom; i++) {
      for (let j = dimensions.left; j <= dimensions.right; j++) {
        const cell = this.findCell(i, j);
        if (cell) {
          if (cell.type === Enums.ValueType.Merge) {
            // this cell merges to another master
            this._unMergeMaster(cell.master);
          } else if (this._merges[cell.address]) {
            // this cell is a master
            this._unMergeMaster(cell);
          }
        }
      }
    }
  }

  // ===========================================================================
  // Shared/Array Formula
  fillFormula(range, formula, results, shareType = 'shared') {
    // Define formula for top-left cell and share to rest
    const decoded = colCache.decode(range);
    const {top, left, bottom, right} = decoded;
    const width = right - left + 1;
    const masterAddress = colCache.encodeAddress(top, left);
    const isShared = shareType === 'shared';

    // work out result accessor
    let getResult;
    if (typeof results === 'function') {
      getResult = results;
    } else if (Array.isArray(results)) {
      if (Array.isArray(results[0])) {
        getResult = (row, col) => results[row - top][col - left];
      } else {
        // eslint-disable-next-line no-mixed-operators
        getResult = (row, col) => results[(row - top) * width + (col - left)];
      }
    } else {
      getResult = () => undefined;
    }
    let first = true;
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        if (first) {
          this.getCell(r, c).value = {
            shareType,
            formula,
            ref: range,
            result: getResult(r, c),
          };
          first = false;
        } else {
          this.getCell(r, c).value = isShared
            ? {
                sharedFormula: masterAddress,
                result: getResult(r, c),
              }
            : getResult(r, c);
        }
      }
    }
  }

  // =========================================================================

  // Style fill
  fillCells(range, fill, makeClones = true) {
    const dimensions = new Range(range); // convert arguments into Array
    // apply style
    for (let i = dimensions.top; i <= dimensions.bottom; i++) {
      for (let j = dimensions.left; j <= dimensions.right; j++) {
        if (i >= dimensions.top || j > dimensions.left) {
          const cell = this.getCell(i, j);
          cell.fill = makeClones ? _.cloneDeep(fill) : fill;
        }
      }
    }
  }

  // =========================================================================

  // Images
  addImage(imageId, range, props, rotation) {
    let imageProps = props;
    let imageRotation = rotation;
    if (typeof props === 'number') {
      imageProps = rotation;
      imageRotation = props;
    }
    const sheetImageId = uuidv4();
    const model = {
      type: 'image',
      imageId,
      range,
      props: imageProps,
      rotation: imageRotation,
      sheetImageId,
    };
    this._media.push(new Image(this, model));
    return sheetImageId;
  }

  removeImage(sheetImageId) {
    this._media = this._media.filter(m => m.sheetImageId !== sheetImageId);
  }

  getImages() {
    return this._media.filter(m => m.type === 'image');
  }

  addBackgroundImage(imageId) {
    const sheetImageId = uuidv4();
    const model = {
      type: 'background',
      imageId,
      sheetImageId,
    };
    this._media.push(new Image(this, model));
    return sheetImageId;
  }

  getBackgroundImageId() {
    const image = this._media.find(m => m.type === 'background');
    return image && image.imageId;
  }

  addHFImage(imageId, options) {
    const model = {
      type: 'hfimage',
      id: options.id,
      style: {
        width: options.width,
        height: options.height,
      },
      imagedata: {
        index: imageId,
      },
    };
    this.hfImages.push(model);
  }

  // =========================================================================
  // Shapes
  addShape(props, range, hyperlinks) {
    this.shapes.push(new Shape(this, {props, range, hyperlinks}));
  }

  getShapes() {
    return this.shapes;
  }

  // =========================================================================
  // Worksheet Protection
  protect(password, options) {
    // TODO: make this function truly async
    // perhaps marshal to worker thread or something
    return new Promise(resolve => {
      this.sheetProtection = {
        sheet: true,
      };
      if (options && 'spinCount' in options) {
        // force spinCount to be integer >= 0
        options.spinCount = Number.isFinite(options.spinCount)
          ? Math.round(Math.max(0, options.spinCount))
          : 100000;
      }
      if (password) {
        this.sheetProtection.algorithmName = 'SHA-512';
        this.sheetProtection.saltValue = Encryptor.randomBytes(16).toString('base64');
        this.sheetProtection.spinCount =
          options && 'spinCount' in options ? options.spinCount : 100000; // allow user specified spinCount
        this.sheetProtection.hashValue = Encryptor.convertPasswordToHash(
          password,
          'SHA512',
          this.sheetProtection.saltValue,
          this.sheetProtection.spinCount
        );
      }
      if (options) {
        this.sheetProtection = Object.assign(this.sheetProtection, options);
        if (!password && 'spinCount' in options) {
          delete this.sheetProtection.spinCount;
        }
      }
      resolve();
    });
  }

  unprotect() {
    this.sheetProtection = null;
  }

  // =========================================================================
  // Tables
  addTable(model) {
    const table = new Table(this, model);
    this.tables[model.name] = table;
    return table;
  }

  getTable(name) {
    return this.tables[name];
  }

  removeTable(name, withData = false) {
    if (this.tables[name]) {
      if (withData) this.tables[name].destroy();
      delete this.tables[name];
    }
  }

  getTables() {
    return Object.values(this.tables);
  }

  // =========================================================================
  // Pivot Tables
  addPivotTable(model) {
    // eslint-disable-next-line no-console
    console.warn(
      `Warning: Pivot Table support is experimental.
Please leave feedback at https://github.com/exceljs/exceljs/discussions/2575`
    );

    const pivotTable = makePivotTable(this, model);

    // Assign global pivot table number (1-indexed) for file naming
    pivotTable.tableNumber = this.workbook.pivotTables.length + 1;

    this.pivotTables.push(pivotTable);
    this.workbook.pivotTables.push(pivotTable);

    return pivotTable;
  }

  // ===========================================================================
  // Form Controls
  /**
   * Add a legacy Form Control Checkbox
   *
   * Unlike in-cell checkboxes (which only work in Microsoft 365), Form Control
   * Checkboxes are backward compatible with Excel 2007+ and work in WPS Office
   * and LibreOffice Calc.
   *
   * @param {string|object} range - Cell reference (e.g., "B2") or range (e.g., "B2:D3")
   * @param {object} options - Checkbox options
   * @param {string} options.link - Cell reference where checkbox value (TRUE/FALSE) will be stored
   * @param {boolean} options.checked - Initial checked state
   * @param {string} options.text - Label text displayed next to the checkbox
   * @param {boolean} options.noThreeD - Whether to use flat appearance (no 3D effect)
   * @param {boolean} options.print - Whether to print the checkbox
   * @returns {FormCheckbox} The created checkbox instance
   */
  addFormCheckbox(range, options) {
    const checkbox = new FormCheckbox(this, range, options);
    this.formControls.push(checkbox);
    return checkbox;
  }

  /**
   * Get all form control checkboxes in the worksheet
   */
  getFormCheckboxes() {
    return this.formControls;
  }

  // ===========================================================================
  // Conditional Formatting
  addConditionalFormatting(cf) {
    this.conditionalFormattings.push(cf);
  }

  removeConditionalFormatting(filter) {
    if (typeof filter === 'number') {
      this.conditionalFormattings.splice(filter, 1);
    } else if (filter instanceof Function) {
      this.conditionalFormattings = this.conditionalFormattings.filter(filter);
    } else {
      this.conditionalFormattings = [];
    }
  }

  // ===========================================================================
  // Deprecated
  get tabColor() {
    // eslint-disable-next-line no-console
    console.trace(
      'worksheet.tabColor property is now deprecated. Please use worksheet.properties.tabColor'
    );
    return this.properties.tabColor;
  }

  set tabColor(value) {
    // eslint-disable-next-line no-console
    console.trace(
      'worksheet.tabColor property is now deprecated. Please use worksheet.properties.tabColor'
    );
    this.properties.tabColor = value;
  }

  // ===========================================================================
  // Model

  get model() {
    const model = {
      id: this.id,
      name: this.name,
      dataValidations: this.dataValidations.model,
      properties: this.properties,
      state: this.state,
      pageSetup: this.pageSetup,
      headerFooter: this.headerFooter,
      hfImages: this.hfImages,
      rowBreaks: this.rowBreaks,
      colBreaks: this.colBreaks,
      views: this.views,
      autoFilter: this.autoFilter,
      media: this._media.map(medium => medium.model),
      shapes: this.shapes,
      sheetProtection: this.sheetProtection,
      tables: Object.values(this.tables).map(table => table.model),
      pivotTables: this.pivotTables,
      conditionalFormattings: this.conditionalFormattings,
      formControls: this.formControls.map(fc => fc.model),
      preservedDrawing: this.preservedDrawing,
    };

    // =================================================
    // columns
    model.cols = Column.toModel(this.columns);

    // ==========================================================
    // Rows
    const rows = (model.rows = []);
    const dimensions = (model.dimensions = new Range());
    this._rows.forEach(row => {
      const rowModel = row && row.model;
      if (rowModel) {
        dimensions.expand(rowModel.number, rowModel.min, rowModel.number, rowModel.max);
        rows.push(rowModel);
      }
    });

    // ==========================================================
    // Merges
    model.merges = [];
    _.each(this._merges, merge => {
      model.merges.push(merge.range);
    });

    return model;
  }

  _parseRows(model) {
    this._rows = [];
    model.rows.forEach(rowModel => {
      const row = new Row(this, rowModel.number);
      this._rows[row.number - 1] = row;
      row.model = rowModel;
    });
  }

  _parseMergeCells(model) {
    _.each(model.mergeCells, merge => {
      // Do not merge styles when importing an Excel file
      // since each cell may have different styles intentionally.
      this.mergeCellsWithoutStyle(merge);
    });
  }

  set model(value) {
    this.name = value.name;
    this._columns = Column.fromModel(this, value.cols);
    this._parseRows(value);

    this._parseMergeCells(value);
    this.rowBreaks = value.rowBreaks;
    this.colBreaks = value.colBreaks || [];
    this.dataValidations = new DataValidations(value.dataValidations);
    this.properties = value.properties;
    this.pageSetup = value.pageSetup;
    this.headerFooter = value.headerFooter;
    this.views = value.views;
    this.autoFilter = value.autoFilter;
    this._media = value.media.map(medium => {
      const sheetImageId = uuidv4();
      return new Image(this, {
        ...medium,
        sheetImageId,
      });
    });
    this.shapes = value.shapes || [];
    this.sheetProtection = value.sheetProtection;
    this.tables = value.tables.reduce((tables, table) => {
      const t = new Table(this, table);
      t._loadedFromXlsx = true;
      tables[table.name] = t;
      return tables;
    }, {});
    this.pivotTables = value.pivotTables || [];
    this.conditionalFormattings = value.conditionalFormattings;
    this.preservedDrawing = value.preservedDrawing;
    // Form controls are currently write-only (not parsed from XLSX)
    this.formControls = [];
    this.hfImages = value.hfImages || [];
  }
}

module.exports = Worksheet;
