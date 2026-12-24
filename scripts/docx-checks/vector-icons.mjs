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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'vector-icons');

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const unsafeSvg = [
    '<?xml-stylesheet href="https://example.invalid/paint.css"?><svg xmlns="http://www.w3.org/2000/svg"/>',
    '<svg xmlns="http://www.w3.org/2000/svg"><image href="https://example.invalid/raster.png"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><foreignObject/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><use xml:base="https://example.invalid/" href="#x"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><script>void(0)</script></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><use href="https://example.invalid/wire.svg"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg" onload="void(0)"><path d="M0 0L1 1"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><path style="fill: url(https://example.invalid/paint.svg)"/></svg>',
    '<not-svg xmlns="http://www.w3.org/2000/svg"/>',
  ];
const legend = 'docx-96-water-shift-icon-legend.docx';
const vectorName = 'docx-96-intake-signal.svg';
const svg = readFileSync(join(fixtures, vectorName));
const canvas = createCanvas(320, 200);
canvas.getContext('2d').drawImage(await loadImage(svg), 0, 0, 320, 200);
const png = canvas.toBuffer('image/png');
const command = { kind: 'word.insertImage', fileName: vectorName, alt: 'Intake signal', width: 96, height: 60,
  mimeType: 'image/png', svgBase64: svg.toString('base64'), base64: png.toString('base64') };
const icon = session => session.preview().word.blocks.find(item => item.type === 'image' && item.alt === 'Intake signal');

test('DOCX-E183 inserts an editable native picture with an Office SVG source and the original PNG compatibility path', async () => {

  for (const filename of [legend, 'docx-37-canal-service-notice-strict.docx']) {
    const session = open(filename, readFileSync(join(fixtures, filename)));
    assert.ok(session.apply(command).changed);
    const active = icon(session);
    assert.equal(active.resourceId, active.vectorResourceId);
    assert.equal(active.name, vectorName);
    assert.deepEqual([active.width, active.height], [96, 60]);
    const path = join(output, 'native-svg-' + filename);
    writeFileSync(path, session.save());
    const files = unzipSync(readFileSync(path));
    assert.deepEqual(Buffer.from(files[active.vectorPartPath]), svg);
    assert.deepEqual(Buffer.from(files[active.fallbackResourceId]), png);
    assert.match(Buffer.from(files[session.preview().word.documentPart]).toString(), /<a:blip r:embed="[^"]+"><a:extLst><a:ext uri="\{96DAC541-7B7A-43D3-8B79-37D633B846F1\}"><asvg:svgBlip[^>]+r:embed="[^"]+"/u);
    assert.match(Buffer.from(files['[Content_Types].xml']).toString(), /ContentType="image\/svg\+xml"/u);
    const reopened = open(path, readFileSync(path));
    assert.deepEqual(icon(reopened), active);
    assert.deepEqual((await reopened.validateSchema()).issues, [], filename);
    for(const rejected of ['<svg>', ...unsafeSvg]){
      files[active.vectorPartPath] = Buffer.from(rejected);
      const previousOffice = open(filename, zipSync(files));
      assert.equal(icon(previousOffice).resourceId, active.fallbackResourceId);
    }
  }
});

test('unsafe or non-SVG image payloads are rejected before the native revision changes', () => {
  const session = open(legend, readFileSync(join(fixtures, legend)));
  for (const source of unsafeSvg) assert.throws(() => session.apply({ ...command, svgBase64: Buffer.from(source).toString('base64') }), /static SVG/u);
  assert.throws(() => session.apply({ ...command, base64: svg.toString('base64') }), /PNG compatibility/u);
  assert.equal(session.state().revision, 0);
  assert.equal(icon(session), undefined);
});

test('shared vector and PNG parts split on tint, retain an independent theme and undo on both namespaces',async()=>{
  const changedSvg=Buffer.from(svg.toString().replace(/stop-color="#[a-f0-9]+"/gu,'stop-color="#C0504D"'));
  const changedCanvas=createCanvas(320,200);
  changedCanvas.getContext('2d').drawImage(await loadImage(changedSvg),0,0,320,200);
  const raster=changedCanvas.toBuffer('image/png');
  const items=s=>s.read({scope:'drawings'}).word.items.map(({id})=>s.read({scope:'drawings',id}).word.item);
  for(const name of [legend,'docx-37-canal-service-notice-strict.docx']){
    const s=open(name,readFileSync(join(fixtures,name)));
    s.apply(command);s.apply({...command,alt:'Other intake'});
    const pair=items(s),first=pair.find(item=>item.alt===command.alt),other=pair.find(item=>item.alt==='Other intake');
    assert.notEqual(first.id,other.id);
    for(const key of ['vectorResourceId','fallbackResourceId'])assert.equal(first[key],other[key]);
    const vectorTheme={name:'accent2',color:'#C0504D'};
    const patch={kind:'word.replaceImage',drawingId:first.id,fileName:vectorName,mimeType:'image/png',vectorTheme,
      svgBase64:changedSvg.toString('base64'),base64:raster.toString('base64')};
    for(const invalid of [{name:'bogus',color:vectorTheme.color},{name:'accent2',color:'#123'}])
      assert.throws(()=>s.apply({...patch,vectorTheme:invalid}),/theme color/u);
    assert.deepEqual(items(s),pair);
    assert.ok(s.apply(patch).changed);
    const updated=items(s),tinted=updated.find(item=>item.id===first.id);
    assert.deepEqual(tinted.pictureSources.vectorTheme,vectorTheme);
    for(const key of ['vectorResourceId','fallbackResourceId'])assert.notEqual(tinted[key],other[key]);
    assert.deepEqual(updated.find(item=>item.id===other.id),other);
    assert.ok(s.undo());assert.deepEqual(items(s),pair);assert.ok(s.redo());assert.deepEqual(items(s),updated);
    const bytes=s.save(),parts=unzipSync(bytes);
    for(const [id,expected] of [[tinted.vectorResourceId,changedSvg],[tinted.fallbackResourceId,raster],
      [other.vectorResourceId,svg],[other.fallbackResourceId,png]])assert.deepEqual(Buffer.from(parts[id]),expected);
    const cold=open(name,bytes);
    assert.deepEqual(items(cold),updated);
    assert.deepEqual((await cold.validateSchema()).issues,[]);
    cold.apply({...patch,vectorTheme:undefined,svgBase64:command.svgBase64,base64:command.base64});
    assert.equal(items(cold).find(item=>item.id===first.id).pictureSources.vectorTheme,undefined);
    const merged=unzipSync(cold.save());
    assert.equal(merged[tinted.vectorResourceId],undefined);
    assert.equal(merged[tinted.fallbackResourceId],undefined);
    cold.close();s.close();
  }
});
