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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { decks, session } from './support/deck.mjs';

const { build, output, read } = decks('picture-edits');
const { createPptxDocumentSession:open } = await session();
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const samples = [
  ['P070', 'pptx-23-picture-editing-and-shared-assets.pptx', '5', '6'],
  ['P073', 'pptx-26-icon-paint-and-shared-vector-resources.pptx', '6', '9'],
  ['P082', 'pptx-35-picture-native-glow-shadow-reflection.pptx', '4', '5'],
  ['P111', 'pptx-66-smartart-split-picture-relationships.pptx', '31'],
];
const donor = open(samples[0][1], read(samples[0][1]));
let image;
try { image = Buffer.from(donor.readPreviewResource('ppt/media/image5.png').bytes) }
finally { donor.close() }
const cases = [];
for (const [name, sample, id, sibling] of samples) {
  const source = read(sample);
  let doc = open(sample, source);
  const row = {name, sample, input:sha(source), steps:[]};
  const shape = (page = 1, ref = id) => doc.ast().presentation.slides[page-1].elements.find(s => s.id === ref);
  const node = (page = 1) => shape(page).diagram.nodes.find(n => n.text === 'Pressure log');
  const hashResource = path => sha(doc.readPreviewResource(path).bytes);
  function draw(page, action) {
    const {metadata, bytes} = doc.preview({view:'pptx-agent-page', selector:{page, width:960}});
    assert.ok(!metadata.incomplete);
    assert.equal(metadata.sha256, sha(bytes));
    row.steps.push({action, page, sha:metadata.sha256, layout:metadata.layoutHash, revision:doc.state().revision});
    writeFileSync(join(output, [name, page, row.steps.length, action].join('-') + '.png'), bytes);
    return metadata.sha256;
  }
  try {
    if (!sibling) {
      doc.apply({kind:'presentation.duplicateSlide', slideId:'256', position:1, name:'Resource witness'});
      const first = shape().diagram.nodes.find(n => n.text === 'Compare sensors');
      doc.apply({kind:'presentation.setDiagramNodeText', slideId:'256', shapeId:id, nodeId:first.id, text:'Revised meter'});
      assert.equal(shape(2).diagram.nodes.filter(n => n.text === 'Compare sensors').length, 1);
    }
    const original = sibling ? shape().resourceId : node().picture.resourceId;
    assert.ok(original);
    const before = draw(1, 'before');
    const reference = sibling ? structuredClone(shape(1, sibling).crop) : draw(2, 'shared-before');
    const digest = hashResource(original);
    const changed = doc.apply(sibling
      ? {kind:'presentation.setImageCrop', slideId:'256', shapeId:id, crop:{left:25, top:5, right:8, bottom:7}}
      : {kind:'presentation.replaceImage', slideId:'256', shapeId:id, nodeId:node().id,
         mimeType:'image/png', dataBase64:image.toString('base64')});
    assert.ok(changed.changed);
    row.parts = changed.changedParts;
    const after = draw(1, 'after');
    assert.notEqual(before, after);
    function verify() {
      assert.equal(hashResource(original), digest);
      if (sibling) {
        assert.equal(shape().crop.left, 25);
        assert.deepEqual(shape(1, sibling).crop, reference);
        assert.equal(shape().resourceId, original);
        assert.equal(shape(1, sibling).resourceId, original);
      } else {
        assert.ok(!shape().children);
        const resource = node().picture.resourceId;
        assert.notEqual(resource, original);
        assert.equal(hashResource(resource), sha(image));
        assert.equal(node(2).picture.resourceId, original);
        assert.equal(shape().diagram.drawing.filter(t => t.fill?.resourceId === resource).length, 1);
        assert.equal(shape().diagram.nodes.filter(n => n.text === 'Revised meter').length, 1);
        assert.equal(draw(2, 'shared-after'), reference);
      }
    }
    verify();
    assert.ok(doc.undo());
    assert.equal(draw(1, 'undo'), before);
    assert.ok(doc.redo());
    assert.equal(draw(1, 'redo'), after);
    verify();
    const path = join(output, name + '.pptx');
    const saved = doc.save();
    row.saved = sha(saved);
    writeFileSync(path, saved);
    doc.close();
    doc = open(sample, readFileSync(path));
    assert.equal(draw(1, 'reopen'), after);
    verify();
    assert.ok(read(sample).equals(source));
    cases.push(row);
  } finally { doc.close() }
}
writeFileSync(join(output, 'edits.json'), JSON.stringify({build, donor:sha(image), cases}, null, 2) + '\n');
console.log(cases.map(row => row.name).join(' '), 'shared picture resources verified');
