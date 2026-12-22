/* eslint-disable max-classes-per-file */
const colCache = require('../utils/col-cache');

class Column {
  // wrapper around column model, allowing access and manipulation
  constructor(table, column, index) {
    this.table = table;
    this.column = column;
    this.index = index;
  }

  _set(name, value) {
    this.table.cacheState();
    this.column[name] = value;
  }

  /* eslint-disable lines-between-class-members */
  get name() {
    return this.column.name;
  }
  set name(value) {
    this._set('name', value);
  }

  get filterButton() {
    return this.column.filterButton;
  }
  set filterButton(value) {
    this.column.filterButton = value;
  }

  get style() {
    return this.column.style;
  }
  set style(value) {
    this.column.style = value;
  }

  get totalsRowLabel() {
    return this.column.totalsRowLabel;
  }
  set totalsRowLabel(value) {
    this._set('totalsRowLabel', value);
  }

  get totalsRowFunction() {
    return this.column.totalsRowFunction;
  }
  set totalsRowFunction(value) {
    this._set('totalsRowFunction', value);
  }

  get totalsRowResult() {
    return this.column.totalsRowResult;
  }
  set totalsRowResult(value) {
    this._set('totalsRowResult', value);
  }

  get totalsRowFormula() {
    return this.column.totalsRowFormula;
  }
  set totalsRowFormula(value) {
    this._set('totalsRowFormula', value);
  }
  /* eslint-enable lines-between-class-members */
}

class Table {
  constructor(worksheet, table) {
    this.worksheet = worksheet;
    this.table = table;
    if (table.tableRef && (!table.ref || !table.rows)) {
      // The table structure has just been loaded from an xlsx file, load the data
      this.load(this.worksheet);

      this.validate();
    } else if (Array.isArray(table.rows)) {
      this.validate();
      this.store();
    } else {
      this.validateTableRef();
      table.ref = table.tableRef.split(':')[0];
      this.loadRows();
      this.validate();
    }
  }

  getFormula(column) {
    // get the correct formula to apply to the totals row
    switch (column.totalsRowFunction) {
      case 'none':
        return null;
      case 'average':
        return `SUBTOTAL(101,${this.table.name}[${column.name}])`;
      case 'countNums':
        return `SUBTOTAL(102,${this.table.name}[${column.name}])`;
      case 'count':
        return `SUBTOTAL(103,${this.table.name}[${column.name}])`;
      case 'max':
        return `SUBTOTAL(104,${this.table.name}[${column.name}])`;
      case 'min':
        return `SUBTOTAL(105,${this.table.name}[${column.name}])`;
      case 'stdDev':
        return `SUBTOTAL(106,${this.table.name}[${column.name}])`;
      case 'var':
        return `SUBTOTAL(107,${this.table.name}[${column.name}])`;
      case 'sum':
        return `SUBTOTAL(109,${this.table.name}[${column.name}])`;
      case 'custom':
        return column.totalsRowFormula;
      default:
        throw new Error(`Invalid Totals Row Function: ${column.totalsRowFunction}`);
    }
  }

  get width() {
    // width of the table
    return this.table.columns.length;
  }

  get height() {
    // height of the table data
    return this.table.rows.length + this.rowsCommitted;
  }

  get filterHeight() {
    // height of the table data plus optional header row
    return this.height + (this.table.headerRow ? 1 : 0);
  }

  get tableHeight() {
    // full height of the table on the sheet
    return this.filterHeight + (this.table.totalsRow ? 1 : 0);
  }

  getTableRange(body = true) {
    const [, startColumnStr, startRowStr, endColumnStr, endRowStr] = /(\D+)(\d+):(\D+)(\d+)/i.exec(this.table.tableRef);
    const startColumn = colCache.l2n(startColumnStr);
    const endColumn = colCache.l2n(endColumnStr);
    let startRow = parseInt(startRowStr, 10);
    startRow = body && this.table.headerRow ? startRow + 1 : startRow;
    let endRow = parseInt(endRowStr, 10);
    endRow = body && this.table.totalsRow ? endRow - 1 : endRow;
    return {
      startRow,
      startColumn,
      endRow,
      endColumn,
    };
  }

  destroy() {
    // delete all cells covered by table
    const {startRow, startColumn, endRow, endColumn} = this.getTableRange(false);
    for (let i = startRow; i <= endRow; i++) {
      this.worksheet.getRow(i).eachCell((cell, colNumber) => {
        if (colNumber >= startColumn && colNumber <= endColumn) {
          cell.value = null;
        }
      });
    }
  }

  loadRows() {
    // load table.columns from worksheet
    const {startRow, startColumn, endRow, endColumn} = this.getTableRange();

    const rows = [];
    for (let i = startRow; i <= endRow; i++) {
      const rowValues = [];
      this.worksheet.getRow(i).eachCell((cell, colNumber) => {
        if (colNumber >= startColumn && colNumber <= endColumn) {
          rowValues.push(cell.value);
        }
      });
      rows.push(rowValues);
    }

    this.table.rows = rows;
  }

  validateTableRef() {
    if (!this.table.tableRef) throw new Error('Table Range Error');
    const {startRow, startColumn, endRow, endColumn} = this.getTableRange();
    if (endRow - startRow < 1 || endColumn - startColumn < 1) throw new Error('Table Range Error');
  }

  validate() {
    const {table} = this;
    // set defaults and check is valid
    const assign = (o, name, dflt) => {
      if (o[name] === undefined) {
        o[name] = dflt;
      }
    };
    assign(table, 'headerRow', true);
    assign(table, 'totalsRow', false);

    assign(table, 'style', {});
    assign(table.style, 'theme', 'TableStyleMedium2');
    assign(table.style, 'showFirstColumn', false);
    assign(table.style, 'showLastColumn', false);
    assign(table.style, 'showRowStripes', false);
    assign(table.style, 'showColumnStripes', false);
    assign(table, 'rowsCommitted', 0);

    assign(table, 'isCommiting', false);

    const assert = (test, message) => {
      if (!test) {
        throw new Error(message);
      }
    };
    assert(table.ref, 'Table must have ref');
    assert(table.rows && table.rows.length, 'Table must have row definitions');
    assert(table.columns, 'Table must have column definitions');

    // table.ref may be a range (e.g. 'F21:H26', and always is for tables
    // loaded from xlsx); only its top-left address is needed here
    table.tl = colCache.decodeAddress(String(table.ref).split(':')[0]);
    const {row, col} = table.tl;
    assert(row > 0, 'Table must be on valid row');
    assert(col > 0, 'Table must be on valid col');

    const {width, tableHeight} = this;

    // autoFilterRef should be just the header row for Excel tables
    if (table.headerRow) {
      table.autoFilterRef = colCache.encode(row, col, row, col + width - 1);
    }

    // tableRef is a range that includes optional headers and totals
    table.tableRef = colCache.encode(row, col, row + tableHeight - 1, col + width - 1);

    const colUniqueNames = [];
    let count = 0;
    table.columns.forEach((column, i) => {
      assert(column.name, `Column ${i} must have a name`);
      while (colUniqueNames.includes(column.name)) {
        column.name = `Column ${count}`;
        count++;
      }
      colUniqueNames.push(column.name);

      assign(column, 'filterButton', true);
      if (i === 0) {
        assign(column, 'totalsRowLabel', 'Total');
      } else {
        assign(column, 'totalsRowFunction', 'none');
        column.totalsRowFormula = this.getFormula(column);
        if (column.totalsRowLabel) {
          delete column.totalsRowLabel;
        }
      }
    });

    // Table must have a valid name, i.e. no spaces or special characters, no initial numbers
    assert(
      isValidExcelTableName(table.name),
      'Invalid Table name. See Microsoft documentation for requirements for table names.'
    );

    function isValidExcelTableName(name) {
      // Regular expression for valid Excel table names
      const regex = /^[a-zA-Z_][a-zA-Z0-9._]*$/;
      return regex.test(name);
    }
  }

  store() {
    // where the table needs to store table data, headers, footers in
    // the sheet...
    const assignStyle = (cell, style) => {
      if (style) {
        Object.keys(style).forEach(key => {
          cell.style[key] = style[key];
        });
      }
    };

    const {worksheet, table} = this;
    const {row, col} = table.tl;
    let count = this.rowsCommitted;
    if (table.headerRow) {
      if (this.rowsCommitted === 0) {
        const r = worksheet.getRow(row + count++);
        table.columns.forEach((column, j) => {
          const {style, name} = column;
          const cell = r.getCell(col + j);
          cell.value = name;
          assignStyle(cell, style);
        });
      } else {
        // rows committed doesn't include the header row
        count++;
      }
    }
    const rows = table.rows.map(data => {
      const r = worksheet.getRow(row + count++);
      data.forEach((value, j) => {
        const cell = r.getCell(col + j);
        cell.value = value;

        assignStyle(cell, table.columns[j].style);
      });
      this.table.rowsCommitted++;
      return r;
    });
    if (this.rowsCommitted > 0 && rows.length > 0) {
      // this will commit all earlier rows as well
      rows[rows.length - 1].commit();
      table.rows = [];
    }

    if (table.totalsRow) {
      const r = worksheet.getRow(row + count++);
      table.columns.forEach((column, j) => {
        const cell = r.getCell(col + j);
        if (j === 0) {
          cell.value = column.totalsRowLabel;
        } else {
          const formula = this.getFormula(column);
          if (formula) {
            cell.value = {
              formula: column.totalsRowFormula,
              result: column.totalsRowResult,
            };
          } else {
            cell.value = null;
          }
        }

        assignStyle(cell, column.style);
      });
    }
  }

  load(worksheet) {
    // where the table will read necessary features from a loaded sheet
    const {table} = this;

    if (table.tableRef && (!table.ref || !table.rows)) {
      // The table has just been loaded from an xlsx file, fill missing properties
      const refs = table.tableRef.split(':');
      if (refs.length !== 2) {
        return;
      }
      table.ref = refs[0];
      table.tl = colCache.decodeAddress(table.ref);
    }

    const {startRow, startColumn, endRow, endColumn} = this.getTableRange();
    const rows = [];
    for (let r = startRow; r <= endRow; r++) {
      const rowData = [];
      for (let c = startColumn; c <= endColumn; c++) {
        const {value} = worksheet.getCell(r, c);
        rowData.push(value ? value.toString().trim() : '');
      }
      rows.push(rowData);
    }
    table.rows = rows;
  }

  get model() {
    return this.table;
  }

  set model(value) {
    this.table = value;
  }

  // ================================================================
  // TODO: Mutating methods
  cacheState() {
    if (!this._cache) {
      this._cache = {
        ref: this.ref,
        width: this.width,
        tableHeight: this.tableHeight,
      };
    }
  }

  commit() {
    // changes may have been made that might have on-sheet effects
    if (!this._cache) {
      return;
    }
    this.isCommiting = true;
    // check things are ok first
    this.validate();

    if (this.rowsCommitted === 0) {
      // _cache.ref may be a range; only its top-left address is needed
      const ref = colCache.decodeAddress(String(this._cache.ref).split(':')[0]);
      if (this.ref !== this._cache.ref) {
        // wipe out whole table footprint at previous location
        for (let i = 0; i < this._cache.tableHeight; i++) {
          const row = this.worksheet.getRow(ref.row + i);
          for (let j = 0; j < this._cache.width; j++) {
            const cell = row.getCell(ref.col + j);
            cell.value = null;
          }
        }
      } else {
        // clear out below table if it has shrunk
        for (let i = this.tableHeight; i < this._cache.tableHeight; i++) {
          const row = this.worksheet.getRow(ref.row + i);
          for (let j = 0; j < this._cache.width; j++) {
            const cell = row.getCell(ref.col + j);
            cell.value = null;
          }
        }

        // clear out to right of table if it has lost columns
        for (let i = 0; i < this.tableHeight; i++) {
          const row = this.worksheet.getRow(ref.row + i);
          for (let j = this.width; j < this._cache.width; j++) {
            const cell = row.getCell(ref.col + j);
            cell.value = null;
          }
        }
      }
    }

    this.store();
    this.isCommiting = false;
  }

  addRow(values, rowNumber, deferRender = false) {
    // Add a row of data, either insert at rowNumber or append
    if (this.rowsCommitted > 0 && rowNumber !== undefined) {
      rowNumber -= this.rowsCommitted;
      if (rowNumber < 0) {
        throw new Error('Out of bounds: this row has been committed');
      }
    }
    this.cacheState();

    if (rowNumber === undefined) {
      this.table.rows.push(values);
    } else {
      this.table.rows.splice(rowNumber, 0, values);
    }

    // Update table reference to reflect new size.
    this._updateTableRef();
    if (!deferRender && !this.worksheet.commit) {
      this.commit();
    }
  }

  removeRows(rowIndex, count = 1, deferRender = false) {
    if (rowIndex < this.rowsCommitted) {
      rowIndex -= this.rowsCommitted;
      if (rowIndex < 0) {
        throw new Error('Out of bounds: this row has been committed');
      }
    }
    // Remove a rows of data
    this.cacheState();
    this.table.rows.splice(rowIndex, count);

    // Update table reference to reflect new size.
    this._updateTableRef();
    if (!deferRender && !this.worksheet.commit) {
      this.store();
    }
  }

  _updateTableRef() {
    // Update the table's full range to reflect its current size.
    if (this.table.ref && this.table.tl) {
      const {row, col} = this.table.tl;
      const {width, tableHeight} = this;

      // tableRef holds the full range used by getTableRange() and the table xform.
      this.table.tableRef = colCache.encode(row, col, row + tableHeight - 1, col + width - 1);

      // Update autoFilterRef if table has headers (for filter buttons)
      // For Excel tables, autoFilter should just reference the header row
      if (this.table.headerRow) {
        const newAutoFilterRef = colCache.encode(row, col, row, col + width - 1);
        this.table.autoFilterRef = newAutoFilterRef;
      }
    }
  }

  _writeRowToWorksheet(values, insertIndex) {
    // Write a single row to the worksheet at the correct position
    const {row, col} = this.table.tl;
    let targetRowIndex = row;

    // Account for header row if it exists
    if (this.table.headerRow) {
      targetRowIndex += 1;
    }

    // Add the insert index to get to the right data row
    targetRowIndex += insertIndex;

    // If there's a totals row, we need to shift it down
    if (this.table.totalsRow) {
      // First, move the totals row down by clearing and rewriting it
      const totalsRowIndex = row + (this.table.headerRow ? 1 : 0) + this.table.rows.length;
      const totalsRow = this.worksheet.getRow(totalsRowIndex);

      // Clear the old totals row
      for (let j = 0; j < this.width; j++) {
        totalsRow.getCell(col + j).value = null;
      }

      // Write totals row at new position
      const newTotalsRowIndex = totalsRowIndex + 1;
      const newTotalsRow = this.worksheet.getRow(newTotalsRowIndex);
      this.table.columns.forEach((column, j) => {
        const cell = newTotalsRow.getCell(col + j);
        if (j === 0) {
          cell.value = column.totalsRowLabel || 'Total';
        } else {
          const formula = this.getFormula(column);
          if (formula) {
            cell.value = {formula};
          }
        }
      });
    }

    // Write the new data row
    const worksheetRow = this.worksheet.getRow(targetRowIndex);
    values.forEach((value, j) => {
      const cell = worksheetRow.getCell(col + j);
      cell.value = value;
      // Apply column style if it exists
      if (this.table.columns[j] && this.table.columns[j].style) {
        Object.keys(this.table.columns[j].style).forEach(key => {
          cell.style[key] = this.table.columns[j].style[key];
        });
      }
    });
  }

  getColumn(colIndex) {
    const column = this.table.columns[colIndex];
    return new Column(this, column, colIndex);
  }

  addColumn(column, values, colIndex) {
    if (this.rowsCommitted > 0) {
      throw new Error('Out of bounds: columns cannot be modified after rows have been committed');
    }
    // Add a new column, including column defn and values
    // Inserts at colNumber or adds to the right
    this.cacheState();

    if (colIndex === undefined) {
      this.table.columns.push(column);
      this.table.rows.forEach((row, i) => {
        row.push(values[i]);
      });
    } else {
      this.table.columns.splice(colIndex, 0, column);
      this.table.rows.forEach((row, i) => {
        row.splice(colIndex, 0, values[i]);
      });
    }
  }

  removeColumns(colIndex, count = 1) {
    if (this.rowsCommitted > 0) {
      throw new Error('Out of bounds: columns cannot be modified after rows have been committed');
    }
    // Remove a column with data
    this.cacheState();

    this.table.columns.splice(colIndex, count);
    this.table.rows.forEach(row => {
      row.splice(colIndex, count);
    });
  }

  _assign(target, prop, value) {
    this.cacheState();
    target[prop] = value;
  }

  /* eslint-disable lines-between-class-members */
  get ref() {
    return this._loadedFromXlsx ? this.table.tableRef : this.table.ref;
  }
  set ref(value) {
    if (this.rowsCommitted > 0) {
      throw new Error('Out of bounds: this row has been committed');
    }
    this._assign(this.table, 'ref', value);
    if (this._loadedFromXlsx && value.includes(':')) {
      this._assign(this.table, 'tableRef', value);
    }
  }

  get name() {
    return this.table.name;
  }
  set name(value) {
    this.table.name = value;
  }

  get displayName() {
    return this.table.displyName || this.table.name;
  }
  set displayNamename(value) {
    this.table.displayName = value;
  }

  get headerRow() {
    return this.table.headerRow;
  }
  set headerRow(value) {
    if (this.rowsCommitted > 0) {
      throw new Error('Out of bounds: this row has been committed');
    }
    this._assign(this.table, 'headerRow', value);
  }

  get totalsRow() {
    return this.table.totalsRow;
  }
  set totalsRow(value) {
    this._assign(this.table, 'totalsRow', value);
  }

  get theme() {
    return this.table.style.name;
  }
  set theme(value) {
    this.table.style.name = value;
  }

  get showFirstColumn() {
    return this.table.style.showFirstColumn;
  }
  set showFirstColumn(value) {
    this.table.style.showFirstColumn = value;
  }

  get showLastColumn() {
    return this.table.style.showLastColumn;
  }
  set showLastColumn(value) {
    this.table.style.showLastColumn = value;
  }

  get showRowStripes() {
    return this.table.style.showRowStripes;
  }
  set showRowStripes(value) {
    this.table.style.showRowStripes = value;
  }

  get showColumnStripes() {
    return this.table.style.showColumnStripes;
  }
  set showColumnStripes(value) {
    this.table.style.showColumnStripes = value;
  }

  get rowsCommitted() {
    return this.worksheet.commit ? this.table.rowsCommitted : 0;
  }

  get autoFilterRef() {
    return this.table.autoFilterRef;
  }
  set autoFilterRef(value) {
    this._assign(this.table, 'autoFilterRef', value);
  }
  /* eslint-enable lines-between-class-members */
}

module.exports = Table;
