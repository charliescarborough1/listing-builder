import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import vm from 'node:vm';

const source = readFileSync(new URL('../src/Code.js', import.meta.url), 'utf8');

// Minimal stand-ins for the Google services, so no account or API key is needed.
function load({ key = 'test-key', status = 200, reply = {} } = {}) {
  const rows = [];
  const requests = [];
  const files = [];
  const sheet = {
    appendRow: row => rows.push(row),
    setFrozenRows() {},
    setColumnWidth() {},
    getRange: () => ({ setFontWeight() {} })
  };
  let created = false;
  const context = vm.createContext({
    PropertiesService: { getScriptProperties: () => ({ getProperty: name => (name === 'ANTHROPIC_API_KEY' ? key : 'sheet-id') }) },
    UrlFetchApp: {
      fetch(url, options) {
        requests.push({ url, options });
        const body = status === 200
          ? { content: [{ type: 'text', text: '```json\n' + JSON.stringify(reply) + '\n```' }] }
          : { error: { message: 'bad request' } };
        return { getResponseCode: () => status, getContentText: () => JSON.stringify(body) };
      }
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => (created ? sheet : null),
        insertSheet() { created = true; return sheet; }
      })
    },
    DriveApp: {
      getFoldersByName: () => ({ hasNext: () => false }),
      createFolder: () => ({ createFile(blob) { files.push(blob); return { getUrl: () => 'https://drive.example/' + files.length }; } })
    },
    Utilities: { base64Decode: data => data, newBlob: (data, type, name) => ({ data, type, name }) }
  });
  vm.runInContext(source, context, { filename: 'Code.js' });
  return { context, rows, requests, files };
}

const form = {
  itemType: 'Shoes', marketplace: 'eBay', style: 'Simple', brand: '', size: '8', notes: 'small scuff',
  images: [{ name: 'a.jpg', mimeType: 'image/jpeg', data: 'AAAA' }]
};

test('creates a listing, saves the photo and logs a row', () => {
  const app = load({ reply: { title: 'Red shoes', description: 'Nice', condition: 'Good', brand: 'Acme' } });
  assert.equal(app.context.generateListing(form).title, 'Red shoes');
  assert.equal(app.requests[0].options.headers['x-api-key'], 'test-key');
  assert.equal(app.files[0].name, 'Red shoes 1.jpg');
  assert.equal(app.rows.length, 2);
  assert.equal(app.rows[1].length, app.rows[0].length);
  assert.equal(app.rows[1][3], 'Acme');
  assert.equal(app.rows[1][4], '8');
});

test('prompts include seller details and adapt to the category', () => {
  const { context } = load();
  assert.match(context.buildPrompt(form), /Size \(from seller, accurate\): 8/);
  assert.match(context.buildPrompt(form), /small scuff/);
  assert.match(context.buildPrompt({ ...form, itemType: 'Books' }), /ISBN/);
  assert.match(context.buildPrompt({ ...form, itemType: 'Home decor', size: '' }), /do not estimate/);
  assert.match(context.buildPrompt({ ...form, style: 'Detailed' }), /Keywords/);
});

test('reports a missing key, missing photos and API errors', () => {
  assert.throws(() => load({ key: '' }).context.generateListing(form), /No API key/);
  assert.throws(() => load().context.generateListing({ ...form, images: [] }), /at least one photo/);
  const app = load({ status: 400 });
  assert.throws(() => app.context.generateListing(form), /Claude API error 400: bad request/);
  assert.equal(app.rows.length, 0);
});

test('the web app is private by default', () => {
  const manifest = JSON.parse(readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
  assert.equal(manifest.webapp.access, 'MYSELF');
});
