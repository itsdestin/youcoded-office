import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';

// sdkjs closes the cell being typed in on every save, and the next letter replaces what it holds.
const BRIDGE = process.env.BRIDGE || path.resolve(import.meta.dirname, '..', 'bridge', 'yc-bridge.js');

async function load({ editing = true, modified = true, mistake = false } = {}) {
  const src = await readFile(BRIDGE, 'utf8');
  const listeners = [], timers = [], log = [], intervals = [];
  const proto = {
    asc_getCellEditMode() { return this.editing; },
    asc_closeCellEditor() { if (mistake) return false; if (this.editing) { this.editing = false; this.modified = true; log.push('cell finished'); } return true; },
    asc_registerCallback() {},
    isDocumentModified() { return this.modified; },
    asc_Save() { this.asc_closeCellEditor(); log.push('saved'); },
    _autoSave() { log.push('edits sent'); },
  };
  const api = Object.assign(Object.create(proto), { editing, modified });
  const doc = { head: { appendChild() {} }, getElementById: () => null, querySelector: () => null, querySelectorAll: () => [], createElement: () => ({ setAttribute() {} }), addEventListener() {} };
  const store = { getItem: () => null, setItem() {} };
  const editorWin = { location: 'office://t/web-apps/apps/spreadsheeteditor/main/index.html', localStorage: store, document: doc, dispatchEvent() {}, Event: function () {}, Asc: { editor: api }, editor: api };
  doc.defaultView = editorWin;
  const parent = { postMessage: (m) => { if (/journaled|save-pressed/.test(m.type)) log.push(m.unfinished ? `${m.type}, unfinished` : m.type); } };
  const win = {
    parent, location: { origin: 'office://t' }, localStorage: store,
    addEventListener: (t, cb) => { if (t === 'message') listeners.push(cb); },
    document: { documentElement: {}, querySelectorAll: (q) => (q === 'iframe' ? [{ contentWindow: editorWin, addEventListener() {} }] : []) },
  };
  let raf = null;
  vm.runInContext(src, vm.createContext({
    window: win, document: win.document, location: win.location, localStorage: store,
    setInterval: (fn) => { intervals.push(fn); return 0; }, setTimeout: (fn, ms) => { if (ms === 0) timers.push(fn); return 0; }, clearTimeout() {},
    requestAnimationFrame: (fn) => { raf = fn; return 0; }, getComputedStyle: () => ({ visibility: 'visible' }),
    WeakSet, JSON, Object, Date, MutationObserver: class { observe() {} },
  }));
  const post = (type, more) => { listeners.forEach((cb) => cb({ source: parent, data: { type, ...more } })); timers.splice(0).forEach((fn) => fn()); };
  post('yc:office-theme', { theme: { tokens: { canvas: '#000000' } } });
  intervals.forEach((fn) => fn());
  if (raf) raf();
  log.length = 0;
  return { api, log, post };
}

test('an autosave saves and leaves the cell being typed in open', async () => {
  const { api, log, post } = await load();
  post('yc:office-save');
  assert.deepEqual(log, ['saved']);
  assert.equal(api.editing, true);
  api.asc_closeCellEditor();
  assert.equal(api.editing, false, 'the cell can be finished as usual afterwards');
});

test('the host can have the cell finished before it saves', async () => {
  const { log, post } = await load();
  post('yc:office-finish-typing');
  post('yc:office-save');
  assert.deepEqual(log, ['cell finished', 'saved']);
});

test('sending the edits before a close finishes the cell first, so its text is among them', async () => {
  const { log, post } = await load();
  post('yc:office-journal');
  assert.deepEqual(log, ['cell finished', 'edits sent', 'yc:office-journaled']);
});

test('a cell with a mistake in its formula is reported, so the host does not close over it', async () => {
  const { log, post } = await load({ mistake: true });
  post('yc:office-journal');
  assert.deepEqual(log, ['edits sent', 'yc:office-journaled, unfinished']);
});

test('a pressed Save counts a half-typed cell as something to save', async () => {
  const { api, log } = await load({ modified: false });
  api.asc_Save();
  assert.deepEqual(log, ['cell finished', 'saved']);
});
