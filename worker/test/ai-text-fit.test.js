import test from 'node:test';
import assert from 'node:assert/strict';
import { fitTextFontSize } from '../../ai-text-fit.js';

const measureText = (text, fontSize) => [...text].length * fontSize * 0.5;

test('keeps the original font size when text fits its box', () => {
  assert.equal(fitTextFontSize('Short title', 400, 100, 32, 18, measureText), 32);
});

test('shrinks long content until its wrapped lines fit the available height', () => {
  const size = fitTextFontSize('one two three four five', 90, 45, 24, 12, measureText);
  assert.ok(size < 24);
  assert.ok(size >= 12);
});

test('wraps long words rather than allowing them to overflow horizontally', () => {
  const size = fitTextFontSize('extraordinarilylongword', 60, 120, 24, 12, measureText);
  assert.ok(size < 24);
});
