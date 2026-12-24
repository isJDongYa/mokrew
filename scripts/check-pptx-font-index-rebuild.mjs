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
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import { registerHooks, syncBuiltinESMExports } from 'node:module';
import { basename, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { buildId, installed, packageFile } from './document-check.mjs';

const fonts = 'growth.document.pptx/dist/engine/pptxRuntime/render/localFonts.js';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const probe = 'Mokrew Never Installed Probe';

function syntheticFonts() {
  // Only structural table fields needed by the family scanner.
  const face=(tables=2,offset=0,base=12+tables*16)=>{
    const raw=Buffer.alloc(Math.max(offset+12+tables*16,base+90));
    raw.writeUInt16BE(tables,offset+4);
    raw.write('name',offset+12);raw.writeUInt32BE(base,offset+20);raw.writeUInt32BE(26,offset+24);
    raw.write('OS/2',offset+28);raw.writeUInt32BE(base+26,offset+36);raw.writeUInt32BE(64,offset+40);
    raw.writeUInt16BE(1,base+2);raw.writeUInt16BE(18,base+4);raw.writeUInt16BE(3,base+6);
    raw.writeUInt16BE(1,base+12);raw.writeUInt16BE(8,base+14);
    Buffer.from('Test','utf16le').swap16().copy(raw,base+18);raw.writeUInt16BE(400,base+30);
    return raw;
  };
  const collection=face(2,512,32);
  collection.write('ttcf');collection.writeUInt32BE(2,8);collection.writeUInt32BE(512,12);collection.writeUInt32BE(512,16);
  const corrupt=face();corrupt.writeUInt32BE(524289,24);
  const beyond=face();beyond.writeUInt32BE(0xfffffffe,36);
  const duplicate=face(4);
  duplicate.write('name',44);duplicate.writeUInt32BE(0xfffffff0,52);
  duplicate.write('OS/2',60);duplicate.writeUInt32BE(0xfffffff0,68);
  const highBits=face();highBits[13]|=128;highBits[30]|=128;
  const duplicateInvalid=face(3);
  duplicateInvalid.copy(duplicateInvalid,44,12,28);
  duplicateInvalid.writeUInt32BE(0xfffffff0,20);
  const files=[face(),face(47),face(48),face(256),face(257),collection,corrupt,beyond,duplicate,highBits,duplicateInvalid,
    ...[0,1,11,12,16,20,43,44,69,70,133].map(n=>face().subarray(0,n)),collection.subarray(0,19)];
  return new Map(files.map((file,i)=>[i+'.ttf',file]));
}

async function inspectIndex() {
  // Expose a read-only snapshot only inside this short-lived test process.
  const target = pathToFileURL(fs.realpathSync(packageFile(fonts))).href;
  registerHooks({ load(url, context, next) {
    const source = next(url, context);
    if (url !== target) return source;
    return { ...source, source: Buffer.from(source.source).toString() + '\nexport const inspectAliases = () => [...entries];\n' };
  } });
  const api = await installed(fonts);
  const { readdirSync, openSync, closeSync, readSync } = fs;
  const original = { readdirSync, openSync, closeSync, readSync }, opened = new Map();
  let synthetic, enumerated = false, serial = 0;
  fs.readdirSync = (folder, ...args) => {
    if (!synthetic) return original.readdirSync(folder, ...args);
    if (enumerated) return [];
    enumerated = true;
    return [...synthetic.keys()].map(name => ({ name, isFile: () => true, isDirectory: () => false }));
  };
  fs.openSync = (name, ...args) => {
    const fd = synthetic ? --serial : original.openSync(name, ...args);
    opened.set(fd, synthetic?.get(basename(name)));
    return fd;
  };
  fs.closeSync = fd => {
    opened.delete(fd);
    if (fd >= 0) original.closeSync(fd);
  };
  fs.readSync = (fd, buffer, start, size, offset) => {
    const data = opened.get(fd);
    if (!data) return original.readSync(fd, buffer, start, size, offset);
    return offset < data.length ? data.copy(buffer, start, offset, offset + size) : 0;
  };
  syncBuiltinESMExports();
  function inspect() {
    api.resetPptxFontIndex();
    assert.equal(api.localFont(probe, 'normal'), undefined);
    const entries = api.inspectAliases();
    assert.equal(opened.size, 0);
    return {
      aliases: entries.length, records: entries.reduce((sum, [, list]) => sum + list.length, 0),
      digest: sha(JSON.stringify(entries)),
    };
  }
  try {
    const system = inspect();
    synthetic = syntheticFonts();
    const samples = inspect();
    assert.equal(-serial, synthetic.size);
    assert.equal(samples.aliases, 1);
    assert.equal(samples.records, 8);
    const [[family, faces]] = api.inspectAliases();
    assert.equal(family, 'test');
    assert.deepEqual(faces.map(item => item.face), [0, 0, 0, 0, 0, 1, 0, 0]);
    return { system, samples, inputs: synthetic.size };
  } finally {
    Object.assign(fs, original);
    syncBuiltinESMExports();
  }
}

if (process.argv[2] === '--inspect-index') {
  process.stdout.write(JSON.stringify(await inspectIndex()));
} else {
  const [fixtures, output] = process.argv.slice(2);
  test('system aliases and collection face order survive a cold rebuild and malformed font files', () => {
    const cold = () => {
      const child = spawnSync(process.execPath, [fileURLToPath(import.meta.url), '--inspect-index'], { encoding: 'utf8' });
      assert.equal(child.status, 0, child.stderr);
      return JSON.parse(child.stdout);
    };
    const snapshot = cold();
    assert.deepEqual(cold(), snapshot);
    fs.writeFileSync(join(output, 'index.json'), JSON.stringify({ build: buildId(), ...snapshot }, null, 2));
  });

  test('the page rendered from an AST is stable across local font index resets', async () => {
    const { resetPptxFontIndex, localFont } = await installed(fonts);
    const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
    const name = 'pptx-85-nested-connected-drawing-groups.pptx';
    const input = fs.readFileSync(join(fixtures, name));
    const doc = open(name, input);
    try {
      const ast = doc.ast(), state = doc.state();
      let first;
      for (let i = 0; i < 5; i++) {
        resetPptxFontIndex();
        const { bytes, metadata } = doc.preview({ view: 'pptx-agent-page', selector: { page: 3, width: 960 } });
        const { width, height, slideId, layoutHash, fontHash, incomplete, failures, sha256 } = metadata;
        assert.ok(bytes.length > 1000 && fontHash && layoutHash);
        assert.equal(sha256, sha(bytes));
        const frame = { width, height, slideId, layoutHash, fontHash, incomplete, failures, sha256 };
        if (i) assert.deepEqual(frame, first);
        else {
          first = frame;
          fs.writeFileSync(join(output, 'page.png'), bytes);
        }
      }
      for (let i = 0; i < 16; i++) {
        resetPptxFontIndex();
        assert.equal(localFont(probe, 'normal'), undefined);
      }
      assert.strictEqual(doc.ast(), ast);
      assert.deepEqual(doc.state(), state);
      fs.writeFileSync(join(output, 'page.json'), JSON.stringify({ build: buildId(), input: sha(input), first }, null, 2));
    } finally { doc.close() }
  });
}
