import assert from 'node:assert/strict';
import test from 'node:test';
import { installed } from '../scripts/document-check.mjs';

test('legacy PDF dictionary reads never modify an original and prefer explicit new entries', async () => {
  const {privateValue} = await installed('growth.document.pdf/dist/engine/pdfRuntime/privateEntries.js');
  const original = Object.freeze({EchoInkOCR:true, EchoInkOCRText:'old'});
  assert.equal(privateValue(original,'MokrewOCRText'),'old');
  assert.equal(privateValue({...original,MokrewOCR:false},'MokrewOCR'),false);
  assert.equal(privateValue(Object.create(original),'MokrewOCR'),undefined);
  const { staticSigningBuildProperties } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfSigningStaticQuality.js');
  assert.equal(staticSigningBuildProperties().entries.SigQ.entries.Name.value,'Mokrew.StaticSigQ');
});

test('Word identifiers survive legacy reads and migrate only on explicit writes', async () => {
  const { ooxmlName, getOoxmlAttribute, setOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
  const legacy = ooxmlName('eink','id','https://echo.ink/ns/word-identifiers/2026');
  const current = ooxmlName('mkid','id','urn:mokrew:word-identifiers:2026');
  const node = {attributes:[{name:legacy,value:'E0000000'}]};
  assert.equal(getOoxmlAttribute(node,current.namespaceUri,'id'),'E0000000');
  assert.equal(node.attributes[0].name,legacy);
  setOoxmlAttribute(node,current,'E0000001');
  assert.deepEqual(node.attributes,[{name:current,value:'E0000001'}]);
  setOoxmlAttribute(node,current,undefined);
  assert.equal(getOoxmlAttribute(node,current.namespaceUri,'id'),undefined);
});

test('PowerPoint clipboard keeps separate paths for the two formats', async () => {
  const api = await installed('growth.document.pptx/dist/engine/pptxRuntime/parser/shapeClipboard.js');
  assert.equal(api.pptxShapeClipboardManifestPath,'mokrew/shape-clipboard.json');
  assert.equal(api.legacyClipboardManifestPath,'echoink/shape-clipboard.json');
});
