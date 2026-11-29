'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const Module = require('node:module');

// src/main.js does require('obsidian') at load time; that module only exists
// inside the real Obsidian app. Intercept resolution so this file can load
// src/main.js under plain Node. Unlike main.test.js this test covers only the
// PURE, DOM-free helpers (buildFilledRow / parseTableRow / serializeTableRow),
// so it does NOT need jsdom and runs in any environment where npm install is
// unavailable.
const mockObsidian = {
  Plugin: class Plugin {},
  PluginSettingTab: class PluginSettingTab {},
  Setting: class Setting {},
  MarkdownView: class MarkdownView {},
  Notice: class Notice {},
};
const originalLoad = Module._load;
Module._load = function (request, ...args) {
  if (request === 'obsidian') return mockObsidian;
  return originalLoad.apply(this, [request, ...args]);
};

const { buildFilledRow, parseTableRow, serializeTableRow } = require('./src/main');

// ─── buildFilledRow ───────────────────────────────────────────────────────────

test('buildFilledRow: shifts formula cells down one row (the user example)', () => {
  // D1 =B1*C1 continues as D2 =B2*C2 in the new row.
  assert.deepEqual(buildFilledRow(['', '', '', '=B1*C1']), ['', '', '', '=B2*C2']);
});

test('buildFilledRow: copies non-formula cells instead of discarding them', () => {
  // Labels, constants and numbers are carried down (Excel's fill handle
  // copies literals); only the formula column is shifted.
  assert.deepEqual(buildFilledRow(['add', '10', '5', '=B1+C1']), ['add', '10', '5', '=B2+C2']);
});

test('buildFilledRow: preserves $-locked references while shifting relative ones', () => {
  assert.deepEqual(buildFilledRow(['=$B$1*C1']), ['=$B$1*C2']);
  assert.deepEqual(buildFilledRow(['=B$1*A1']), ['=B$1*A2']);
});

test('buildFilledRow: an all-data row is copied unchanged', () => {
  assert.deepEqual(buildFilledRow(['Jan', '100', '200']), ['Jan', '100', '200']);
});

// ─── parseTableRow / serializeTableRow ────────────────────────────────────────

test('parseTableRow: splits a standard row, dropping outer-pipe empties', () => {
  assert.deepEqual(parseTableRow('| a | 10 | =B1*C1 |'), ['a', '10', '=B1*C1']);
});

test('parseTableRow: keeps legitimately-empty interior cells', () => {
  assert.deepEqual(parseTableRow('| a |  | =B1 |'), ['a', '', '=B1']);
});

test('parseTableRow: handles a row without a trailing pipe', () => {
  assert.deepEqual(parseTableRow('| a | b'), ['a', 'b']);
});

test('parseTableRow: an escaped pipe stays inside its cell', () => {
  // `a \| b` is one cell containing a literal pipe, not two cells.
  assert.deepEqual(parseTableRow('| a \\| b | =B1 |'), ['a \\| b', '=B1']);
});

test('serializeTableRow: round-trips a parsed row (including escaped pipes)', () => {
  const line = '| a \\| b | 10 | =B1*C1 |';
  assert.equal(serializeTableRow(parseTableRow(line)), line);
});

test('buildFilledRow over parseTableRow: fill-down keeps escaped-pipe data', () => {
  const cells = parseTableRow('| a \\| b | 10 | =B1*C1 |');
  assert.deepEqual(buildFilledRow(cells), ['a \\| b', '10', '=B2*C2']);
});
