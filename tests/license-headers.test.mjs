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
import { buildSync } from 'esbuild';
import { checkHeader, identifier, isOwnedCode, stripHeader, withHeader } from '../scripts/license-headers.mjs';

test('license headers preserve interpreter lines, encoding, line endings and original bodies', () => {
  for (const [file, start, body] of [
    ['tool.py', '#!/usr/bin/python3\n# -*- coding: utf-8 -*-\n', 'print("ok")\n'],
    ['cli.js', '#!/usr/bin/env node\n', 'export {};\n'],
    ['mk', '#!/bin/sh\n', 'exec "$@"\n'],
    ['mk.cmd', '@echo off\r\n', 'exit /b 0\r\n'],
    ['task.ps1', '\uFEFF', 'param()\r\n'],
    ['styles.css', '@charset "UTF-8";\n', 'a { color: blue }\n'],
    ['index.html', '<!DOCTYPE html>\n', '<html></html>'],
    ['build.yml', '', 'name: Test\n'],
    ['main.swift', '', '\nimport Foundation\n'],
  ]) {
    const source = start + body;
    const output = withHeader(file, source);
    assert.ok(output.startsWith(start), file);
    if (source.includes('\r\n')) assert.doesNotMatch(output, /(?<!\r)\n/u);
    checkHeader(file, output);
    assert.equal(withHeader(file, output), output);
    assert.equal(stripHeader(file, output), source);
  }
});

test('a missing, stale, displaced or repeated notice fails verification', () => {
  const body = 'export const enabled = true;\n';
  const code = withHeader('index.js', body);
  for (const invalid of [body, code.replace(identifier, identifier + '-stale'), body + code, code + code]) {
    assert.throws(() => checkHeader('index.js', invalid), /index\.js/u);
  }
});

test('minification keeps one leading Mokrew notice and retains independent legal comments', () => {
  const vendor = '/*! Library license */';
  const bundle = buildSync({
    stdin: { contents: withHeader('one.js', 'export const one = 1;\n') + vendor + '\n' +
      withHeader('two.js', 'export const two = 2;\n') },
    format: 'esm', bundle: true, minify: true, legalComments: 'eof', write: false,
  }).outputFiles[0].text;
  const output = withHeader('bundle.js', bundle);
  checkHeader('bundle.js', output);
  assert.equal(output.split(identifier).length, 2);
  assert.ok(stripHeader('bundle.js', output).includes(vendor));
});

test('upstream tables, third-party code and external Growths keep their own licenses', () => {
  assert.ok(isOwnedCode('@mokrew/seed', 'dist/index.js'));
  assert.ok(isOwnedCode('@mokrew/growth.document.pdf', 'dist/engine/pdfRuntime/font/pdfFontMetrics.js'));
  assert.ok(isOwnedCode('mokrew', 'scripts/pdf-codecs/src/lib.rs'));
  assert.ok(isOwnedCode('mokrew', 'scripts/build-tree.mjs'));
  for (const [owner, path] of [
    ['@mokrew/document', 'src/drawing/textWarpPresets.ts'],
    ['@mokrew/document', 'dist/drawing/shapePresets.js'],
    ['@mokrew/growth.document.pdf', 'dist/engine/pdfRuntime/font/pdfStandardEncodingTables.js'],
    ['@mokrew/growth.document.pdf', 'src/engine/pdfRuntime/font/pdfStandardEncodingTables.ts'],
    ['@mokrew/growth.web', 'assets/preview-mermaid/mermaid.esm.min.mjs'],
    ['@mokrew/seed', 'node_modules/other/index.js'],
    ['@other/growth', 'src/main.ts'],
    ['mokrew', 'package.json'],
  ]) assert.equal(isOwnedCode(owner, path), false, path);
});
