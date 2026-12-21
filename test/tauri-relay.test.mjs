import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';

// tauri-relay.js stands in for Tauri's JS API inside YouCoded: every call becomes one postMessage
// to the framing app page, whose answer comes back as a message from window.parent.
async function relayPage() {
  const src = await readFile(path.resolve(import.meta.dirname, '..', 'bridge', 'tauri-relay.js'), 'utf8');
  const posted = [];
  const handlers = [];
  const parent = { postMessage: (m) => posted.push(m) };
  const transfers = [];
  parent.postMessage = (m, _o, t) => { posted.push(m); transfers.push(t); };
  const window = { parent, addEventListener: (type, cb) => { if (type === 'message') handlers.push(cb); } };
  const ctx = vm.createContext({ window, Promise, Uint8Array, ArrayBuffer, atob, btoa, String });
  vm.runInContext(src, ctx);
  // The host announces what it can do, as the app's EditorFrame does on 'ready'.
  const hostSays = (name, payload) => handlers.forEach((h) => h({ source: parent, data: { yc: 'event', name, payload } }));
  const answer = (id, result) => handlers.forEach((h) => h({ source: parent, data: { yc: 'rpc-result', id, result } }));
  return { tauri: window.__TAURI__, posted, answer, window, hostSays, transfers };
}

test('dialog.open asks the host for a file dialog and hands back its answer', async () => {
  const { tauri, posted, answer } = await relayPage();
  const filters = [{ name: 'Images', extensions: ['png'] }];
  const pending = tauri.dialog.open({ multiple: true, filters });
  assert.equal(posted.length, 1);
  assert.equal(posted[0].yc, 'rpc');
  assert.equal(posted[0].cmd, 'open_dialog');
  assert.equal(posted[0].args.multiple, true);
  assert.deepEqual(JSON.parse(JSON.stringify(posted[0].args.filters)), filters);
  answer(posted[0].id, ['yc-picked/abc/cat.png']);
  assert.deepEqual(await pending, ['yc-picked/abc/cat.png']);
});

test('dialog.open with no options asks for one file, and a cancel answers null', async () => {
  const { tauri, posted, answer } = await relayPage();
  const pending = tauri.dialog.open();
  assert.equal(posted[0].args.multiple, false);
  assert.deepEqual(JSON.parse(JSON.stringify(posted[0].args.filters)), []);
  answer(posted[0].id, null);
  assert.equal(await pending, null);
});

// v0.1.12 (Save As / Export / PDF): bridge.js's LocalFileSave asks dialog.save for where the file
// goes, then hands the answer to save_file_as. The host shows its own dialog and answers a handle
// (never a folder) that ends in the chosen name; only the filters go across.
test('dialog.save asks the host for a save dialog with the editor\'s filters and hands back its answer', async () => {
  const { tauri, posted, answer } = await relayPage();
  const filters = [{ name: 'PDF', extensions: ['pdf'] }];
  const pending = tauri.dialog.save({ filters, defaultPath: '/somewhere/else.pdf' });
  assert.equal(posted.length, 1);
  assert.equal(posted[0].cmd, 'save_dialog');
  assert.deepEqual(JSON.parse(JSON.stringify(posted[0].args)), { filters });
  answer(posted[0].id, 'yc-save/abc/Report.pdf');
  assert.equal(await pending, 'yc-save/abc/Report.pdf');
});

test('dialog.save with no options sends no filters, and a cancel answers null', async () => {
  const { tauri, posted, answer } = await relayPage();
  const pending = tauri.dialog.save();
  assert.deepEqual(JSON.parse(JSON.stringify(posted[0].args.filters)), []);
  answer(posted[0].id, null);
  assert.equal(await pending, null);
});

test('the print panel\'s printer list is answered here, never asked of the host', async () => {
  const { tauri, posted } = await relayPage();
  const list = JSON.parse(await tauri.core.invoke('plugin:printer|get_printers'));
  assert.equal(list.length, 1);
  assert.equal(list[0].name, 'YouCoded');
  assert.equal(posted.length, 0);
});

// v0.1.31 (perf investigation 2026-10-01): the editor's bridge.js says "modified" about twice per
// typed character, and "not modified" on every caret move of an unchanged document. Each one cost
// the app a message, an IPC call to its main process and a redraw. Only a change of the value goes
// to the host; a repeat is answered here, as the host would (it answers null).
test('set_document_modified reaches the host only when the value changes', async () => {
  const { tauri, posted } = await relayPage();
  const sent = () => posted.filter((m) => m.cmd === 'set_document_modified').map((m) => m.args.modified);
  for (const v of [false, false, true, true, true, false, false, true]) tauri.core.invoke('set_document_modified', { modified: v });
  assert.deepEqual(sent(), [false, true, false, true]);
  // A repeat is answered at once with the host's own answer.
  assert.equal(await tauri.core.invoke('set_document_modified', { modified: true }), null);
  assert.equal(sent().length, 4);
  // Other commands are never held back.
  tauri.core.invoke('save_changes', { changes: ['a'] });
  tauri.core.invoke('save_changes', { changes: ['a'] });
  assert.equal(posted.filter((m) => m.cmd === 'save_changes').length, 2);
});

// ── v0.1.45: the document's bytes without base64 text ──
const DOC = new Uint8Array([0, 1, 2, 127, 128, 200, 255, 65, 66, 67]);

test('without the host saying it takes bytes, the document goes as base64 text and open asks as before', async () => {
  const { tauri, window, posted } = await relayPage();
  const b64 = window.__ycBinPayload(DOC);
  assert.equal(b64, Buffer.from(DOC).toString('base64'));
  // A document large enough to need several chunks gives the same text as one pass.
  const big = new Uint8Array(0x8000 * 3 + 5).map((_, i) => (i * 31) & 255);
  assert.equal(window.__ycBinPayload(big), Buffer.from(big).toString('base64'));
  tauri.core.invoke('open_file', { path: 'x' });
  assert.equal(posted[0].bytes, undefined);
});

test('a host that takes bytes gets the document as an exact-size buffer, transferred, and open asks for bytes', async () => {
  const { tauri, window, posted, hostSays, transfers } = await relayPage();
  hostSays('host-features', { binBytes: true });
  // A view onto a bigger buffer must not drag the rest along.
  const backing = new Uint8Array(40); backing.set(DOC, 7);
  const payload = window.__ycBinPayload(backing.subarray(7, 7 + DOC.length));
  assert.ok(payload instanceof ArrayBuffer);
  assert.deepEqual([...new Uint8Array(payload)], [...DOC]);
  tauri.core.invoke('write_editor_bin', { data: payload });
  assert.equal(transfers[0][0], payload);
  tauri.core.invoke('open_file', {});
  assert.equal(posted[1].bytes, true);
  tauri.core.invoke('recovery_load', { id: 'k' });
  assert.equal(posted[2].bytes, true);
  tauri.core.invoke('save_file', {});
  assert.equal(posted[3].bytes, undefined);
});

test('the editor decodes what the host sent, whether bytes or base64 text', async () => {
  const { window } = await relayPage();
  assert.deepEqual([...window.__ycBinToBytes(Buffer.from(DOC).toString('base64'))], [...DOC]);
  assert.deepEqual([...window.__ycBinToBytes(DOC.buffer.slice(0))], [...DOC]);
  assert.deepEqual([...window.__ycBinToBytes(DOC)], [...DOC]);
});
