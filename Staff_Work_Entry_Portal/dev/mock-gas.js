/**
 * Minimal in-memory stand-ins for the Google Apps Script services used by Code.gs / Setup.gs.
 * LOCAL PREVIEW ONLY — never deployed (excluded by .claspignore).
 */
'use strict';

function stripApostrophe(v) {
  return typeof v === 'string' && v.charAt(0) === "'" ? v.slice(1) : v;
}

class MockRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows || 1;
    this.numCols = numCols || 1;
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const src = this.sheet.data[this.row - 1 + r] || [];
      const line = [];
      for (let c = 0; c < this.numCols; c++) {
        const v = src[this.col - 1 + c];
        line.push(v === undefined || v === null ? '' : v);
      }
      out.push(line);
    }
    return out;
  }
  setValues(values) {
    for (let r = 0; r < values.length; r++) {
      const idx = this.row - 1 + r;
      while (this.sheet.data.length <= idx) this.sheet.data.push([]);
      for (let c = 0; c < values[r].length; c++) {
        this.sheet.data[idx][this.col - 1 + c] = stripApostrophe(values[r][c]);
      }
    }
    return this;
  }
  setValue(v) {
    return this.setValues([[v]]);
  }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      const line = this.sheet.data[this.row - 1 + r];
      if (!line) continue;
      for (let c = 0; c < this.numCols; c++) line[this.col - 1 + c] = '';
    }
    this.sheet.trim();
    return this;
  }
}
['setFontWeight', 'setBackground', 'setFontColor', 'setWrap', 'setVerticalAlignment'].forEach((m) => {
  MockRange.prototype[m] = function () { return this; };
});

class MockSheet {
  constructor(parent, name) {
    this.parent = parent;
    this.name = name;
    this.data = [];
  }
  trim() {
    while (this.data.length && this.data[this.data.length - 1].every((v) => v === '' || v == null)) {
      this.data.pop();
    }
  }
  getName() { return this.name; }
  getParent() { return this.parent; }
  getLastRow() { this.trim(); return this.data.length; }
  getLastColumn() { return this.data.reduce((m, r) => Math.max(m, r.length), 0); }
  getRange(row, col, numRows, numCols) { return new MockRange(this, row, col, numRows, numCols); }
  getDataRange() { return new MockRange(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  appendRow(values) { this.data.push(values.map(stripApostrophe)); return this; }
  clearContents() { this.data = []; return this; }
  setFrozenRows() { return this; }
  setRowHeight() { return this; }
  autoResizeColumns() { return this; }
}

class MockSpreadsheet {
  constructor(id) {
    this.id = id;
    this.sheets = {};
  }
  getId() { return this.id; }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) {
    if (this.sheets[name]) throw new Error('Sheet exists: ' + name);
    this.sheets[name] = new MockSheet(this, name);
    return this.sheets[name];
  }
  getSpreadsheetTimeZone() { return 'Asia/Kolkata'; }
}

class MockBlob {
  constructor(bytes, contentType, name) {
    this.bytes = bytes;
    this.contentType = contentType;
    this.name = name || '';
  }
  getBytes() { return this.bytes; }
  getContentType() { return this.contentType; }
  getName() { return this.name; }
  setName(n) {
    // Preview cannot render real PDFs: the report is delivered as an .html file instead.
    this.name = this.contentType === 'text/html' ? String(n).replace(/\.pdf$/i, '.html') : n;
    return this;
  }
}

function formatDate(date, tz, fmt) {
  const parts = {};
  new Intl.DateTimeFormat('en-GB', {
    timeZone: tz || 'Asia/Kolkata',
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false
  }).formatToParts(date).forEach((p) => { parts[p.type] = p.value; });
  const hh = parts.hour === '24' ? '00' : parts.hour;
  return fmt
    .replace('yyyy', parts.year)
    .replace('MM', parts.month)
    .replace('dd', parts.day)
    .replace('HH', hh)
    .replace('mm', parts.minute)
    .replace('ss', parts.second);
}

function createGasGlobals(spreadsheet, readProjectFile) {
  const props = {};
  const cache = {};
  return {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => null,
      openById: () => spreadsheet
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = v; }
      })
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (k in cache ? cache[k] : null),
        put: (k, v) => { cache[k] = v; },
        remove: (k) => { delete cache[k]; }
      })
    },
    LockService: {
      getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} })
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => '' })
    },
    Logger: { log: (m) => console.log('[Logger]', m) },
    Utilities: {
      formatDate,
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64')
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL', DEFAULT: 'DEFAULT' },
      createHtmlOutput: (html) => ({
        getContent: () => html,
        getAs: () => new MockBlob(Array.from(Buffer.from(html, 'utf8')), 'text/html', 'report.html')
      }),
      createHtmlOutputFromFile: (name) => ({ getContent: () => readProjectFile(name + '.html') })
    }
  };
}

module.exports = { MockSpreadsheet, createGasGlobals };
