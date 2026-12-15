'use strict';

const fs = require('fs');
const crypto = require('crypto');
const { PptxRenderSession } = require('./pptx_renderer');

/**
 * Renders one presentation file and tracks what the webview already holds, so every update only
 * carries what actually changed:
 *  - slides whose SVG/notes/visibility are identical to the last delivered version are sent as null;
 *  - image bytes are sent once per content hash (the webview keeps them as Blob URLs);
 *  - embedded font bytes are sent once per font.
 * Every successful result MUST be delivered to the webview (results are never dropped), which keeps
 * this delivery state consistent with the webview's.
 */
class DocumentRenderer {
  constructor() {
    this.session = new PptxRenderSession();
    this.resetDelivery();
  }

  resetDelivery() {
    this.lastHash = null;
    this.sentSlides = [];
    this.sentMedia = new Set();
    this.sentFonts = new Set();
    this.sentSize = null;
  }

  /**
   * @param {{ fsPath?: string, bytes?: Uint8Array, force?: boolean, resetDelivery?: boolean, only?: number[] }} req
   *   `bytes`: file content read by VS Code (e.g. the git version shown on the left side of a diff).
   *   `only` renders just those slide indices (first paint); a full pass must follow.
   */
  async renderFile(req) {
    if (req.resetDelivery) this.resetDelivery();

    let buf;
    let stat;
    if (req.bytes) {
      buf = Buffer.from(req.bytes.buffer, req.bytes.byteOffset, req.bytes.byteLength);
      stat = { mtimeMs: 0 };
    } else {
      stat = await fs.promises.stat(req.fsPath);
      buf = await fs.promises.readFile(req.fsPath);
    }
    if (buf.length === 0) {
      const err = new Error('Empty file (0 bytes).');
      err.code = 'EMPTY';
      throw err;
    }
    const statInfo = { mtimeMs: stat.mtimeMs, size: buf.length };

    const hash = crypto.createHash('sha1').update(buf).digest('hex');
    if (!req.force && hash === this.lastHash) {
      return { unchanged: true, stat: statInfo };
    }

    const partial = Array.isArray(req.only);
    const res = this.session.render(buf, partial ? { only: req.only } : {});
    // A partial pass must not mark the file as delivered: the full pass that follows has to run
    if (!partial) this.lastHash = hash;

    const slides = res.slides.map((s, i) => {
      if (s.skipped) return null;
      const prev = this.sentSlides[i];
      if (prev && prev.svg === s.svg && prev.hidden === s.hidden && prev.notes === s.notes) return null;
      return { svg: s.svg, hidden: s.hidden, notes: s.notes };
    });
    this.sentSlides = res.slides.map((s, i) => (s.skipped ? this.sentSlides[i] : { svg: s.svg, hidden: s.hidden, notes: s.notes }));

    // Media: deliver new bytes only; forget ids no longer referenced (the webview revokes them too)
    const inUse = [...res.media.keys()];
    const newMedia = [];
    for (const id of inUse) {
      if (this.sentMedia.has(id)) continue;
      const entry = res.media.get(id);
      const bytes = entry ? res.files.get(entry.path) : null;
      if (!bytes) continue;
      newMedia.push({ id, mime: entry.mime, bytes: new Uint8Array(bytes) });
    }
    this.sentMedia = new Set(inUse.filter((id) => this.sentMedia.has(id) || newMedia.some((m) => m.id === id)));

    const fonts = res.fonts.map((f) => ({ id: f.id, family: f.family, weight: f.weight, style: f.style }));
    const newFonts = [];
    for (const f of res.fonts) {
      if (!this.sentFonts.has(f.id)) newFonts.push({ id: f.id, bytes: new Uint8Array(f.data) });
    }
    this.sentFonts = new Set(res.fonts.map((f) => f.id));

    const sizeKey = `${res.widthPt}x${res.heightPt}`;
    const sizeChanged = sizeKey !== this.sentSize;
    this.sentSize = sizeKey;

    return {
      unchanged: false,
      partial,
      stat: statInfo,
      widthPt: res.widthPt,
      heightPt: res.heightPt,
      sizeChanged,
      slides,
      mediaInUse: inUse,
      newMedia,
      fonts,
      newFonts,
      stats: {
        totalSlides: res.slides.length,
        renderedSlides: res.renderedCount,
        sentSlides: slides.filter(Boolean).length,
        elapsedMs: res.elapsedMs,
        warnings: res.warnings.slice(0, 20),
      },
    };
  }
}

/** Collects the transferable buffers of a result (zero-copy hand-off from the worker thread). */
function transferList(result) {
  const list = [];
  for (const m of result.newMedia || []) list.push(m.bytes.buffer);
  for (const f of result.newFonts || []) list.push(f.bytes.buffer);
  return list;
}

module.exports = { DocumentRenderer, transferList };
