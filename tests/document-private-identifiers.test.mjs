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
import test from 'node:test';
import { installed } from '../scripts/document-check.mjs';

test('PDF private values must belong to the dictionary and use the requested key', async () => {
  const {privateValue} = await installed('growth.document.pdf/dist/engine/pdfRuntime/privateEntries.js');
  const original = Object.freeze({MokrewOCR:true, MokrewOCRText:'sample'});
  assert.equal(privateValue(original,'MokrewOCRText'),'sample');
  assert.equal(privateValue({...original,MokrewOCR:false},'MokrewOCR'),false);
  assert.equal(privateValue(Object.create(original),'MokrewOCR'),undefined);
  const { staticSigningBuildProperties } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfSigningStaticQuality.js');
  assert.equal(staticSigningBuildProperties().entries.SigQ.entries.Name.value,'Mokrew.StaticSigQ');
});

test('Word identifiers are isolated from unrelated extension namespaces', async () => {
  const { ooxmlName, getOoxmlAttribute, setOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
  const foreign = ooxmlName('other','id','urn:external:identifiers');
  const current = ooxmlName('mkid','id','urn:mokrew:word-identifiers:2026');
  const attribute = {name:foreign,value:'E0000000'};
  const node = {attributes:[attribute]};
  assert.equal(getOoxmlAttribute(node,current.namespaceUri,'id'),undefined);
  setOoxmlAttribute(node,current,'E0000001');
  assert.deepEqual(node.attributes,[attribute,{name:current,value:'E0000001'}]);
  assert.equal(getOoxmlAttribute(node,current.namespaceUri,'id'),'E0000001');
  setOoxmlAttribute(node,current,undefined);
  assert.deepEqual(node.attributes,[attribute]);
  assert.equal(getOoxmlAttribute(node,current.namespaceUri,'id'),undefined);
});

test('PowerPoint clipboard uses the Mokrew manifest', async () => {
  const api = await installed('growth.document.pptx/dist/engine/pptxRuntime/parser/shapeClipboard.js');
  assert.equal(api.pptxShapeClipboardManifestPath,'mokrew/shape-clipboard.json');
});

test('font rights distinguish document preview, editing, subsetting and extraction', async () => {
  const {fontEmbeddingRights: rights} = await installed('contracts/dist/pdf-font-embedding.js');
  assert.equal(rights(0).extractCandidate,true);
  assert.equal(rights(2).preview,false);
  assert.equal(rights(4).preview,true);
  assert.equal(rights(4).editable,false);
  assert.equal(rights(8).editable,true);
  assert.equal(rights(8).extractCandidate,false);
  assert.equal(rights(0x108).subset,false);
  assert.equal(rights(0x108).editable,true);
  assert.equal(rights(0x200).preview,false);
  assert.equal(rights(0x200,1).bitmapOnly,false);
  assert.equal(rights(6).permission,'unknown');
  assert.equal(rights(0,6).preview,false);
});
