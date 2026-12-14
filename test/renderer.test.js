'use strict';

const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

const { PptxRenderSession, renderPptxToSvgs, cssString } = require('../lib/pptx_renderer');
const { DocumentRenderer } = require('../lib/render_core');
const { parseZip } = require('../lib/zip_xml');
const { writeZip, rewritePptx } = require('./helpers');

const FIX = path.join(__dirname, 'fixtures');
const read = (name) => fs.readFileSync(path.join(FIX, name));

test('all fixtures render without warnings', () => {
  for (const name of fs.readdirSync(FIX).filter((f) => f.endsWith('.pptx'))) {
    const res = new PptxRenderSession().render(read(name));
    assert.ok(res.slides.length > 0, `${name}: no slides`);
    assert.deepStrictEqual(res.warnings, [], `${name}: ${res.warnings.join('; ')}`);
    for (const s of res.slides) assert.match(s.svg, /^<svg [^>]*viewBox=/);
  }
});

test('native charts render bars, lines, slices, axes and labels', () => {
  const { slides } = new PptxRenderSession().render(read('charts.pptx'));
  assert.strictEqual(slides.length, 8);
  const [col, bar, line, pie, doughnut, area, pct, scatter] = slides.map((s) => s.svg);
  // clustered column: 8 bars, category + value labels, data labels
  assert.ok((col.match(/<rect /g) || []).length >= 8);
  for (const t of ['Norte', 'Centro', 'Lisboa', 'Sul', '2025', '2026']) assert.ok(col.includes(`>${t}<`), `missing ${t}`);
  assert.match(col, />30[.,]2</);
  assert.ok((bar.match(/<rect /g) || []).length >= 8);
  assert.match(line, /<path d="M [^"]+ L /);
  assert.ok((pie.match(/<path d="M [^"]* A /g) || []).length === 4);
  assert.ok((doughnut.match(/<path d="M [^"]* A /g) || []).length === 4);
  assert.match(area, /<path d="M [^"]+ Z" fill=/);
  assert.match(pct, />100%</);
  assert.ok((scatter.match(/<circle /g) || []).length >= 5);
});

test('SmartArt renders the pre-laid-out drawing relative to its frame', () => {
  const { slides } = new PptxRenderSession().render(read('smartart_altcontent.pptx'));
  const svg = slides[0].svg;
  for (const t of ['Planear', 'Executar', 'Rever']) assert.ok(svg.includes(`>${t}<`), `missing ${t}`);
  // frame offset (1000000 EMU = 78.74pt) must be applied to the first box
  assert.match(svg, /78\.74/);
});

test('mc:AlternateContent renders the Fallback branch, not Choice', () => {
  const { slides } = new PptxRenderSession().render(read('smartart_altcontent.pptx'));
  const svg = slides[1].svg;
  assert.match(svg, /#00b050/i, 'fallback shape missing');
  assert.doesNotMatch(svg, /#ff0000/i, 'choice shape must not render');
});

test('images are referenced by content hash, not inlined per slide', () => {
  const res = new PptxRenderSession().render(read('shared_media.pptx'));
  assert.strictEqual(res.slides.length, 6);
  assert.strictEqual(res.media.size, 1, 'the same image must be registered once');
  for (const s of res.slides) {
    assert.ok(!s.svg.includes('data:image'), 'no base64 in slide SVG');
    assert.match(s.svg, /href="pptx-media:[0-9a-f]+_\d+"/);
  }
  // Standalone API still produces self-contained SVGs
  const standalone = renderPptxToSvgs(read('shared_media.pptx'));
  assert.match(standalone.slides[0].svg, /href="data:image\/png;base64,/);
});

test('incremental live update re-renders and re-sends only the edited slide', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-viewer-'));
  const file = path.join(dir, 'deck.pptx');
  try {
    fs.writeFileSync(file, read('shared_media.pptx'));
    const r = new DocumentRenderer();
    const first = await r.renderFile({ fsPath: file });
    assert.strictEqual(first.slides.filter(Boolean).length, 6);
    assert.strictEqual(first.newMedia.length, 1);

    const same = await r.renderFile({ fsPath: file });
    assert.strictEqual(same.unchanged, true);

    const edited = rewritePptx(fs.readFileSync(file), (name, data) =>
      name === 'ppt/slides/slide4.xml' ? Buffer.from(data.toString('utf8').replace('Slide 4', 'Slide 4 (editado)')) : undefined
    );
    fs.writeFileSync(file, edited);
    const second = await r.renderFile({ fsPath: file });
    assert.strictEqual(second.stats.renderedSlides, 1, 'only slide 4 must be re-rendered');
    assert.deepStrictEqual(second.slides.map((s) => (s ? 1 : 0)), [0, 0, 0, 1, 0, 0]);
    assert.ok(second.slides[3].svg.includes('Slide 4 (editado)'));
    assert.strictEqual(second.newMedia.length, 0, 'image must not be re-sent');
    assert.deepStrictEqual(second.mediaInUse, first.mediaInUse);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('zip bombs are rejected instead of exhausting memory', () => {
  const big = Buffer.alloc(8 * 1024 * 1024); // compresses to a few KB
  const zip = writeZip([{ name: 'ppt/presentation.xml', data: big, declaredSize: 100 }]);
  const files = parseZip(zip);
  assert.throws(() => files.get('ppt/presentation.xml'), /zip bomb/);
});

test('truncated files are reported as truncated (treated as transient while saving)', () => {
  const buf = read('shared_media.pptx');
  const cut = Buffer.concat([buf.subarray(0, 2000), buf.subarray(buf.length - 4000)]);
  assert.throws(() => new PptxRenderSession().render(cut), /truncated|truncada|EOCD|not found|invalid|incorrect/i);
});

test('font names cannot break out of CSS strings', () => {
  const evil = `Arial';}body{display:none}/*"<x>`;
  const out = cssString(evil);
  assert.ok(!/['"<>]/.test(out));
});

test('one malformed element does not blank the whole slide', () => {
  const buf = rewritePptx(read('smartart_altcontent.pptx'), (name, data) =>
    name === 'ppt/slides/slide1.xml'
      ? Buffer.from(data.toString('utf8').replace('r:dm="rId90"', 'r:dm="rIdMissing"'))
      : undefined
  );
  const { slides } = new PptxRenderSession().render(buf);
  assert.ok(slides[0].svg.includes('>SmartArt<'), 'other shapes on the slide must still render');
});

test('progressive first paint delivers slide 1 first, then only the rest', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-viewer-'));
  const file = path.join(dir, 'deck.pptx');
  try {
    fs.writeFileSync(file, read('shared_media.pptx'));
    const r = new DocumentRenderer();
    const first = await r.renderFile({ fsPath: file, force: true, resetDelivery: true, only: [0] });
    assert.strictEqual(first.partial, true);
    assert.deepStrictEqual(first.slides.map((s) => (s ? 1 : 0)), [1, 0, 0, 0, 0, 0]);
    assert.strictEqual(first.stats.renderedSlides, 1);
    const rest = await r.renderFile({ fsPath: file });
    assert.strictEqual(rest.unchanged, false, 'a partial pass must not mark the file as delivered');
    assert.deepStrictEqual(rest.slides.map((s) => (s ? 1 : 0)), [0, 1, 1, 1, 1, 1]);
    assert.strictEqual(rest.newMedia.length, 0, 'media already sent with slide 1');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
