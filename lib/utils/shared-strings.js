const SharedStringXform = require('../xlsx/xform/strings/shared-string-xform');

class SharedStrings {
  constructor() {
    this._values = [];
    this._totalRefs = 0;
    this._hash = Object.create(null);
  }

  get sharedStringXform() {
    return this._sharedStringXform || (this._sharedStringXform = new SharedStringXform());
  }

  get count() {
    return this._values.length;
  }

  get values() {
    return this._values;
  }

  get totalRefs() {
    return this._totalRefs;
  }

  getString(index) {
    return this._values[index];
  }

  add(value) {
    const key = this.getKeyFromValue(value);
    let index = this._hash[key];

    if (index === undefined) {
      index = this._hash[key] = this._values.length;
      this._values.push(value);
    }

    this._totalRefs++;
    return index;
  }

  getKeyFromValue(value) {
    if (typeof value !== 'object' || value === null) {
      return value;
    }

    if (value.richText) {
      // Hash richText by its rendered XML so entries producing identical
      // output dedup to one shared string regardless of object key order,
      // while entries differing only in formatting stay distinct.
      return this.sharedStringXform.toXml(value);
    }

    // Convert other object values to string
    return JSON.stringify(value);
  }
}

module.exports = SharedStrings;
