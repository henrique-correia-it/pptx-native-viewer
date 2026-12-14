'use strict';

const test = require('node:test');
const assert = require('node:assert');
const I18n = require('../media/i18n');

test('every language has every UI string (no missing translations)', () => {
  const keys = Object.keys(I18n.MESSAGES.en);
  for (const { code } of I18n.LANGUAGES) {
    assert.ok(I18n.MESSAGES[code], `missing language block: ${code}`);
    const missing = keys.filter((k) => !I18n.MESSAGES[code][k]);
    assert.deepStrictEqual(missing, [], `${code} is missing: ${missing.join(', ')}`);
  }
  assert.strictEqual(I18n.LANGUAGES.length, 10);
});

test('the VS Code language is the default, with English as the fallback', () => {
  assert.strictEqual(I18n.resolve('auto', 'pt-br'), 'pt');
  assert.strictEqual(I18n.resolve('auto', 'zh-tw'), 'zh');
  assert.strictEqual(I18n.resolve('auto', 'fr'), 'fr');
  assert.strictEqual(I18n.resolve('auto', 'hi'), 'en');
  assert.strictEqual(I18n.resolve(undefined, undefined), 'en');
  assert.strictEqual(I18n.resolve('de', 'ja'), 'de');
  assert.strictEqual(I18n.resolve('xx', 'es'), 'es');
});

test('placeholders are substituted and unknown keys do not throw', () => {
  assert.match(I18n.t('es', 'notesTitle', { n: 3 }), /3/);
  assert.strictEqual(I18n.t('en', 'nope'), 'nope');
  assert.strictEqual(I18n.t('xx', 'retry'), I18n.t('en', 'retry'));
});