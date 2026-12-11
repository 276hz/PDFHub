import test from 'node:test';
import assert from 'node:assert/strict';
import { parsePageRanges } from '../src/lib/ranges.js';

test('parses, deduplicates and sorts individual pages and ranges', () => {
  assert.deepEqual(parsePageRanges('3, 1-2, 2', 5), [0, 1, 2]);
});
test('supports colon ranges', () => {
  assert.deepEqual(parsePageRanges('2:4', 5), [1, 2, 3]);
});
test('rejects invalid, reversed and out-of-range input', () => {
  for (const value of ['0,2', '4-2', '1-6', 'abc', '']) assert.throws(() => parsePageRanges(value, 5));
});
