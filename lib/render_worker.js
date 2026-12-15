'use strict';

// Worker thread shared by every open presentation: parsing/rendering never blocks the VS Code extension host.
const { parentPort } = require('worker_threads');
const { DocumentRenderer, transferList } = require('./render_core');

/** docId -> DocumentRenderer (one render session + delivery state per open editor) */
const docs = new Map();

function errorPayload(err) {
  return { message: err && err.message ? err.message : String(err), code: err && err.code ? err.code : null };
}

// Requests are processed strictly in order so a document's delivery state always matches its webview.
let chain = Promise.resolve();

parentPort.on('message', (req) => {
  if (!req || typeof req !== 'object') return;
  if (req.op === 'close') {
    docs.delete(req.docId);
    return;
  }
  chain = chain.then(() => handle(req));
});

async function handle(req) {
  let renderer = docs.get(req.docId);
  if (!renderer) {
    renderer = new DocumentRenderer();
    docs.set(req.docId, renderer);
  }
  try {
    if (req.progressive) {
      // First paint: just the first slide (tiny payload, few ms), then the rest of the deck
      const first = await renderer.renderFile({ fsPath: req.fsPath, bytes: req.bytes, force: true, resetDelivery: req.resetDelivery, only: [0] });
      parentPort.postMessage({ id: req.id, ok: true, partial: true, result: first }, transferList(first));
    }
    const result = await renderer.renderFile({
      fsPath: req.fsPath,
      bytes: req.bytes,
      force: req.force || req.progressive,
      resetDelivery: req.progressive ? false : req.resetDelivery,
    });
    parentPort.postMessage({ id: req.id, ok: true, result }, transferList(result));
  } catch (err) {
    parentPort.postMessage({ id: req.id, ok: false, error: errorPayload(err) });
  }
}
