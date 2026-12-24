/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { bindWorkbookFile, workbookStorage } = await installed('growth.document.xlsx/dist/ui/workbook-view.js');
const owner = { storage: key => 'profile' + key };
const attachment = workbookStorage(owner, 'asset');
const file = workbookStorage(owner, 'asset', 'workspace', '/test/book.xlsx');
const cell = ':workbook:sheet:3:grid';
const zoom = ':workbook:sheet:3:grid-zoom';
const bind = store => bindWorkbookFile(owner, 'asset', 'workspace', '/test/book.xlsx', store);

function preferences() {
  const values = new Map([
    [attachment, '2'], [attachment + cell, 'B3'], [attachment + zoom, '100'],
    [attachment + '2', 'foreign attachment'],
    [attachment + zoom + ':native', '110'], [file + zoom + ':native', '115'],
  ]);
  return {
    values, get length() { return values.size },
    key: index => [...values.keys()][index] ?? null,
    getItem: key => values.get(key) ?? null,
    setItem: (key, value) => values.set(key, value),
    removeItem: key => values.delete(key),
  };
}

test('a later quota failure cannot turn a partial attachment copy into an authoritative file position', () => {
  const store = preferences();
  const initial = new Map(store.values);
  const write = store.setItem;
  store.setItem = (key, value) => {
    if (key === file + zoom) throw new DOMException('No space', 'QuotaExceededError');
    write(key, value);
  };
  assert.equal(bind(store), attachment);
  assert.deepEqual(store.values, initial);
  store.setItem = write;
  store.setItem(attachment + cell, 'D4');
  assert.equal(bind(store), file);
  assert.deepEqual(store.values, new Map([
    [file, '2'], [file + cell, 'D4'], [file + zoom, '100'], [file + zoom + ':native', '115'],
    [attachment + '2', 'foreign attachment'],
  ]));
});

test('a rollback leaves a value changed by another window in place', () => {
  const store = preferences();
  const write = store.setItem;
  store.setItem = (key, value) => {
    if (key === file + zoom) {
      write(file + cell, 'C5');
      throw new DOMException('No space', 'QuotaExceededError');
    }
    write(key, value);
  };
  assert.equal(bind(store), attachment);
  assert.equal(store.getItem(attachment + cell), 'B3');
  assert.equal(store.getItem(file + cell), 'C5');
  assert.equal(store.getItem(file), null);
  store.setItem = write;
  assert.equal(bind(store), file);
  assert.equal(store.getItem(file + cell), 'C5');
});
