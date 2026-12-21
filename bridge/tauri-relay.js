/* The add-on's __TAURI__ relay (design §3a): euro-office-lite's bridge.js calls Tauri's
 * JS API; inside YouCoded the editor page has no host API at all, so every call becomes a
 * postMessage to the framing app page, which forwards it to main and posts the answer back.
 * Loaded before bridge.js. */
(function () {
  var seq = 0, pending = {}, listeners = {}, announced = false;
  var lastModified = null; // the last "modified" value the host was told (see invoke)
  window.addEventListener('message', function (e) {
    if (e.source !== window.parent) return;
    var d = e.data || {};
    if (d.yc === 'rpc-result' && pending[d.id]) {
      var p = pending[d.id]; delete pending[d.id];
      if (d.error) p.reject(new Error(d.error)); else p.resolve(d.result);
    }
    if (d.yc === 'event') (listeners[d.name] || []).forEach(function (cb) { cb({ event: d.name, payload: d.payload }); });
  });
  // ── The document's bytes without base64 text (v0.1.45, perf/editor-bin-bytes) ──
  // WHY: a real workbook's Editor.bin is ~100 MB. bridge.js turned it into text one character at a
  // time (a 100 MB string concatenated byte by byte: ~6 s measured, with the page frozen), then the
  // host moved 140 MB of text across two process hops and decoded it. A host that says it takes raw
  // bytes ('host-features' → binBytes) gets the bytes themselves, transferred, not copied; every
  // other host (an older YouCoded) still gets base64 text, now built in chunks (same output).
  var hostBytes = false;
  window.addEventListener('message', function (e) {
    if (e.source !== window.parent) return;
    var d = e.data || {};
    if (d.yc === 'event' && d.name === 'host-features' && d.payload && d.payload.binBytes === true) hostBytes = true;
  });
  // What bridge.js hands write_editor_bin: bytes (an ArrayBuffer of exactly the document, ours to
  // give away) or base64 text. WHY slice(): asc_nativeGetFile may return a view into a larger
  // buffer; sending the view would copy — or, transferred, detach — all of it.
  window.__ycBinPayload = function (binData) {
    var bytes;
    if (typeof binData === 'string') {
      bytes = new Uint8Array(binData.length);
      for (var j = 0; j < binData.length; j++) bytes[j] = binData.charCodeAt(j) & 255;
    } else bytes = binData instanceof Uint8Array ? binData : new Uint8Array(binData);
    if (hostBytes) return bytes.slice().buffer;
    var binary = '';
    for (var i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(binary);
  };
  // What bridge.js's open does with what the host sent: bytes as they are, or base64 text decoded.
  window.__ycBinToBytes = function (data) {
    if (typeof data !== 'string') return data instanceof Uint8Array ? data : new Uint8Array(data);
    var binaryStr = atob(data);
    var bytes = new Uint8Array(binaryStr.length);
    for (var i = 0; i < binaryStr.length; i++) bytes[i] = binaryStr.charCodeAt(i);
    return bytes;
  };
  function invoke(cmd, args) {
    // WHY answered here (v0.1.18, Print): the editor's print panel waits for a printer list before
    // its Print button works. The host prints through the operating system's dialog, which lists
    // the real printers, so the panel gets one stand-in entry (its row is hidden — yc-bridge.js
    // printCss) and nothing is asked of the host.
    if (cmd === 'plugin:printer|get_printers') return Promise.resolve(JSON.stringify([{ name: 'YouCoded', is_default: true }]));
    // WHY only a change goes to the host (v0.1.31, perf investigation 2026-10-01): bridge.js sends
    // set_document_modified about twice per typed character, and "false" on every caret move of an
    // unchanged document; each one cost the app a message, an IPC call to its main process and a
    // redraw while the person typed. The host only needs the flag's changes (it arms its autosave
    // from the editor's batches of edits, save_changes), and answers this command with null.
    if (cmd === 'set_document_modified') {
      var modified = !!(args && args.modified);
      if (modified === lastModified) return Promise.resolve(null);
      lastModified = modified;
    }
    return new Promise(function (resolve, reject) {
      var id = ++seq; pending[id] = { resolve: resolve, reject: reject };
      var msg = { yc: 'rpc', id: id, cmd: cmd, args: args || {} };
      // WHY the flag: tells the host it may answer the document as bytes rather than text.
      if (hostBytes && (cmd === 'open_file' || cmd === 'recovery_load')) msg.bytes = true;
      // WHY transferred: the 100 MB goes to the host without being cloned (the buffer is ours — see __ycBinPayload).
      var move = cmd === 'write_editor_bin' && args && args.data instanceof ArrayBuffer ? [args.data] : undefined;
      if (move) window.parent.postMessage(msg, '*', move); else window.parent.postMessage(msg, '*');
    });
  }
  window.__TAURI__ = {
    core: { invoke: invoke },
    // WHY a ready signal: the host must not send "open-file" before bridge.js listens for it.
    // The spike guessed with a 1.5 s timer; the first listen() for it is the exact moment.
    event: { listen: function (name, cb) {
      (listeners[name] = listeners[name] || []).push(cb);
      if (name === 'open-file' && !announced) { announced = true; window.parent.postMessage({ yc: 'ready' }, '*'); }
      return Promise.resolve(function () {});
    } },
    dialog: {
      confirm: function () { return Promise.resolve(true); },
      message: function () { return Promise.resolve(); },
      // WHY (Insert → Picture → From file): bridge.js's OpenFilenameDialog calls this, and without
      // it the call threw and nothing happened. The host shows its own system dialog and answers
      // Tauri's shape (a list when multiple, else one entry, null when cancelled) — with opaque
      // handles, never folders; the editor passes one on to copy-to-media, which only the host
      // can resolve. Only the two fields the dialog needs go across.
      open: function (o) {
        o = o || {};
        return invoke('open_dialog', { multiple: !!o.multiple, filters: Array.isArray(o.filters) ? o.filters : [] });
      },
      // WHY (v0.1.12, Save As / Download as / Export to PDF): bridge.js's LocalFileSave asks this
      // where the file goes, then hands the answer to save_file_as. The host shows its own save
      // dialog and answers a handle ending in the chosen name — never a folder — or null when
      // cancelled. Only the filters go across; a defaultPath from the frame is not a folder the
      // host would ever start in.
      save: function (o) {
        o = o || {};
        return invoke('save_dialog', { filters: Array.isArray(o.filters) ? o.filters : [] });
      },
    },
    window: { getCurrentWindow: function () { return { setTitle: function () { return Promise.resolve(); }, close: function () { return Promise.resolve(); }, onCloseRequested: function () { return Promise.resolve(function () {}); } }; } },
  };
})();
