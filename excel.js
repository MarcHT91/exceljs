/**
 * Copyright (c) 2014-2019 Guyon Roche
 * LICENCE: MIT - please refer to LICENSE file included with this module
 * or https://github.com/exceljs/exceljs/blob/master/LICENSE
 */

const [major, minor, patch] = process.versions.node.split('.').map(Number);
const supportedNode =
  (major === 22 && (minor > 22 || (minor === 22 && patch >= 1))) ||
  (major === 24 && minor >= 11) ||
  major === 26;

if (!supportedNode) {
  throw new Error(
    `exceljs-renewed requires Node.js ^22.22.1 || ^24.11.0 || ^26.0.0; received ${process.versions.node}`
  );
}

module.exports = require('./lib/exceljs.nodejs');
