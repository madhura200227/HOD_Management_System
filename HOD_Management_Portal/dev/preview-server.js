/**
 * Local preview server for the HOD Work Distribution System.
 *
 *   node dev/preview-server.js          (then open http://localhost:8788)
 *
 * Runs the real Code.gs + Setup.gs against an in-memory mock spreadsheet seeded with
 * SAMPLE staff (not real employees). Nothing is sent to Google Sheets.
 * The "PDF" download is an .html copy of the report, because real PDF conversion
 * only exists inside Google Apps Script.
 */
'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { MockSpreadsheet, createGasGlobals } = require('../Staff_Work_Entry_Portal/dev/mock-gas');

const ROOT = path.join(__dirname, '..');
const PORT = Number(process.env.PORT) || 8788;

function readProjectFile(name) {
  return fs.readFileSync(path.join(ROOT, name), 'utf8');
}

// ---- Mock workbook with a sample "Form responses 1" tab -------------------
const ss = new MockSpreadsheet('local-preview');
const responses = ss.insertSheet('Form responses 1');
responses.appendRow([
  'Timestamp', 'Email Address', 'Department', 'Employee Name', 'Biometric No', 'Designation',
  'Appointment (Permanent / Contract)', 'Gender', 'In Time', 'Out Time'
]);
const ts = new Date('2026-12-02T10:00:00+05:30');
[
  ['Chemistry', 'Sample Staff One', 'B101', 'Lab Attendant', 'Permanent', '10:00', '17:30'],
  ['Chemistry', 'Sample Staff Two', 'B102', 'Lab Assistant', 'Permanent', '09:30', '17:00'],
  ['Chemistry', 'Sample Staff Three', 'B103', 'Peon', 'Contractual', '08:00', '16:00'],
  ['Physics', 'Sample Staff Four', 'B201', 'Lab Assistant', 'Permanent', '10:00', '17:30'],
  ['Physics', 'Sample Staff Five', 'B202', 'Lab Attendant', 'Permanent', '10:00', '17:30'],
  ['Library', 'Sample Staff Six', 'B301', 'Library Clerk', 'Permanent', '09:00', '17:00'],
  ['Library', 'Sample Staff Seven', 'B302', 'Library Attendant', 'Permanent', '09:00', '17:00'],
  ['Administration', 'Sample Staff Eight', 'B401', 'Junior Clerk', 'Permanent', '10:30', '18:00'],
  ['Administration', 'Sample Staff Nine', 'B402', 'Registrar', 'Permanent', '10:30', '18:00'],
  ['Zoology', 'Sample Staff Ten With A Very Long Full Name For Testing Layout', 'B501', 'Lab Attendant', 'CHB', '10:00', '17:30']
].forEach((r) => {
  responses.appendRow([ts, '', r[0], r[1], r[2], r[3], r[4], '', r[5], r[6]]);
});

// ---- Load the real Apps Script files into a sandbox -----------------------
const sandbox = createGasGlobals(ss, readProjectFile);
sandbox.console = console;
vm.createContext(sandbox);
['Setup.gs', 'Code.gs'].forEach((f) => {
  vm.runInContext(readProjectFile(f), sandbox, { filename: f });
});
sandbox.setupSpreadsheet();

// ---- HTML rendering: resolve include() and inject a google.script.run shim
const RUN_SHIM = `<script>
  window.google = { script: { run: (function makeRunner(ok, fail) {
    return new Proxy({}, { get: function (_t, prop) {
      if (prop === 'withSuccessHandler') return function (fn) { return makeRunner(fn, fail); };
      if (prop === 'withFailureHandler') return function (fn) { return makeRunner(ok, fn); };
      return function () {
        var args = Array.prototype.slice.call(arguments);
        fetch('/rpc', { method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ fn: prop, args: args }) })
          .then(function (r) { return r.json(); })
          .then(function (out) {
            if (out.error) { if (fail) fail(new Error(out.error)); }
            else if (ok) ok(out.result);
          })
          .catch(function (e) { if (fail) fail(e); });
      };
    } });
  })() } };
</script>`;

const PREVIEW_RIBBON =
  '<div style="background:#fdf6e4;border-bottom:2px solid #c9972c;color:#92400e;padding:6px 12px;' +
  'font:600 13px/1.4 Inter,system-ui,sans-serif;text-align:center;">' +
  'LOCAL PREVIEW — sample staff only, nothing is saved to Google Sheets. PDF downloads are .html copies; Excel export works only in Apps Script.' +
  '</div>';

function renderIndex() {
  let html = readProjectFile('Index.html');
  html = html.replace(/<\?!=\s*include\('([^']+)'\);\s*\?>/g, (_m, name) => {
    const part = readProjectFile(name + '.html');
    return name === 'JavaScript' ? RUN_SHIM + part : part;
  });
  return html.replace('<body>', '<body>' + PREVIEW_RIBBON);
}

const ALLOWED_RPC = ['getInitialAppData', 'getRecentSubmissions', 'submitWorkDistribution', 'saveDepartmentStrength', 'exportSubmissionPdf', 'exportHodDepartmentPdf'];

http.createServer((req, res) => {
  if (req.method === 'GET' && (req.url === '/' || req.url.startsWith('/?'))) {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end(renderIndex());
    return;
  }
  if (req.method === 'POST' && req.url === '/rpc') {
    let body = '';
    req.on('data', (c) => { body += c; });
    req.on('end', () => {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      try {
        const { fn, args } = JSON.parse(body);
        if (ALLOWED_RPC.indexOf(fn) === -1) throw new Error('Unknown server function: ' + fn);
        const result = sandbox[fn].apply(null, args || []);
        res.end(JSON.stringify({ result }));
      } catch (e) {
        res.end(JSON.stringify({ error: e.message }));
      }
    });
    return;
  }
  res.writeHead(404);
  res.end('Not found');
}).listen(PORT, () => {
  console.log('HOD Work Distribution preview running at http://localhost:' + PORT);
});
