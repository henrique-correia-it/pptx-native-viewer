'use strict';

// Worker thread: parsing/rendering never blocks the VS Code extension host.
const { parentPort } = require('worker_threads');
const { DocumentRenderer, transferList } = require('./render_core');

const renderer = new DocumentRenderer();

parentPort.on('message', async (req) => {
  if (!req || typeof req !== 'object') return;
  try {
    const result = await renderer.renderFile(req);
    parentPort.postMessage({ id: req.id, ok: true, result }, transferList(result));
  } catch (err) {
    parentPort.postMessage({
      id: req.id,
      ok: false,
      error: { message: err && err.message ? err.message : String(err), code: err && err.code ? err.code : null },
    });
  }
});
