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
import { tree, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'legacy-layout');
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const docx = checkFiles.fixtures;
const output = checkFiles.output;
const module = name => pathToFileURL(join(tree,'node_modules/@mokrew',name)).href;
const { RunningTree } = await import(module('tree/dist/startup.js'));
const { parseOoxmlXml, visitOoxmlElements } = await import(module('document/dist/opc/ooxml/xmlAst.js'));
const filename = 'docx-80-legacy-layout-register.docx';
const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const xml = (parts, name) => Buffer.from(parts[name]).toString();
const name = node => node.name.localName;
const attr = (node,key) => node.attributes.find(item=>name(item)===key)?.value;
const relevant = new Set(['tab','ind','jc','tblBorders','tcBorders','tblCellMar','tcMar','textDirection']);
const fieldNodes = (part,filter) => {
  const found=[];
  visitOoxmlElements(parseOoxmlXml(part,undefined),node => {
    if (node.name.namespaceUri === ns && filter(node)) found.push(node);
  });
  return found;
};

function schemaText(family) {
  const path=join(tree,'node_modules/@mokrew/document/assets/ooxml-schemas','OfficeOpenXML-XMLSchema-'+family+'.zip');
  return xml(unzipSync(readFileSync(path)),'wml.xsd');
}
const strict=schemaText('Strict');
const transitional=schemaText('Transitional');
function declared(schema,kind,type,token,attribute) {
  const section=schema.match(new RegExp('<xsd:' + kind + ' name="' + type
    + '">([\\s\\S]*?)<\\/xsd:' + kind + '>','u'))[1];
  return [...section.matchAll(new RegExp('<xsd:' + token + '\\s+(?:[^>]*?\\s)?' + attribute + '="([^"]+)"[^>]*>','gu'))]
    .map(match=>match[1]);
}
const uniqueLegacy=(kind,type,token,attribute)=>{
  const other=new Set(declared(strict,kind,type,token,attribute));
  return declared(transitional,kind,type,token,attribute).filter(value=>!other.has(value)).sort();
};

test('DOCX-P272 DOCX-P273 preserve every legacy layout value and compatibility marker through edits in the affected parts', async () => {
  const unmodified = join(docx,filename);
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-80-')));
  const path = join(root,filename);
  copyFileSync(unmodified,path);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'default');
  const runtime = new RunningTree(join(root,'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Legacy layout preservation' });
    const scope = { workspace:workspace.id,homeWorkspace:workspace.id };
    const call = (action,data) => runtime.dispatch(action,{ ...scope,...data });
    const request = async (id,options={}) => (await call('document.preview',{ id,...options })).content;
    const first = (await call('document.open',{ path })).id;
    const packed = await request(first);
    const { word } = packed;
    const sourceSlots=word.settings.ast.children.find(node=>node.name==='compat').children;
    const expectedFlags = uniqueLegacy('complexType','CT_Compat','element','name');
    assert.equal(expectedFlags.length,58);
    const slots=new Set(sourceSlots.filter(node=>node.name!=='compatSetting').map(node=>node.name));
    for (const flag of expectedFlags) assert.ok(slots.has(flag),flag);
    const raw = unzipSync(readFileSync(unmodified));
    const legacyLayout = fieldNodes(xml(raw,'word/document.xml'),node=>relevant.has(name(node)));
    const layoutBy = (node,key) => [...new Set(legacyLayout.filter(shape=>name(shape)===node).map(shape=>attr(shape,key)).filter(value=>value!==undefined))].sort();
    assert.deepEqual(layoutBy('tab','val'),uniqueLegacy('simpleType','ST_TabJc','enumeration','value'));
    assert.deepEqual(layoutBy('textDirection','val'),uniqueLegacy('simpleType','ST_TextDirection','enumeration','value'));
    assert.deepEqual(layoutBy('jc','val'),uniqueLegacy('simpleType','ST_Jc','enumeration','value'));
    assert.deepEqual(legacyLayout.filter(node=>name(node)==='ind').map(node=>node.attributes.map(name).sort()),
      Array(2).fill(['left','leftChars','right','rightChars']));
    assert.equal(packed.wordPackage.schemaFamily,'transitional');
    assert.equal(word.settings.compatibilityMode,'12');
    assert.equal((await request(first,{ view:'word-schema-validation' })).invalidParts,0);

    await call('document.mode',{ id:first,edit:true });
    const paragraph=word.blocks.find(block=>block.text.startsWith('Physical left'));
    await call('document.command',{ id:first,command:{
      kind:'word.editTextSelection',paragraphId:paragraph.id,startOffset:0,endOffset:8,text:'Verified',
    } });
    await call('document.command',{ id:first,command:{
      kind:'word.editPageStory',action:'oddEven',sectionId:word.sections[0].id,enabled:true,
    } });
    await call('document.save',{ id:first });
    const saved=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(saved).sort(),Object.keys(raw).sort());
    assert.deepEqual(Object.keys(raw).filter(key=>!Buffer.from(raw[key]).equals(Buffer.from(saved[key]))),
      ['word/document.xml','word/settings.xml']);
    assert.deepEqual(fieldNodes(xml(saved,'word/document.xml'),node=>relevant.has(name(node))),legacyLayout);
    assert.equal(fieldNodes(xml(saved,'word/settings.xml'),node=>name(node)==='stylePaneSortMethod').map(node=>attr(node,'val'))[0],'0002');
    assert.match(xml(saved,'word/settings.xml'),/<o:shapedefaults spidmax="4096"\/>[\s\S]*?<o:shapedefaults spidmax="8192"\/>/u);
    await call('document.discard',{ id:first });
    const next = (await call('document.open',{ path })).id;
    const reopened = await request(next);
    const checked = reopened.word;
    assert.equal(checked.evenAndOddHeaders,true);
    assert.deepEqual(checked.settings.ast.children.find(node=>node.name==='compat').children,sourceSlots);
    assert.equal(checked.settings.compatibilityMode,'12');
    const updated=checked.blocks.find(block=>block.text.startsWith('Verified left'));
    assert.deepEqual(updated.paragraphFormat,paragraph.paragraphFormat);
    assert.ok(checked.blocks.some(block=>block.text.startsWith('Physical right')));
    const reading = await request(next,{ view:'word-schema-validation' });
    assert.equal(reading.invalidParts,0,JSON.stringify(reading));
    const report = await request(next,{ view:'word-conformance-conversion',target:'strict' });
    assert.equal(report.ready,false);
    assert.ok(report.issues.some(item=>item.reason==='legacy-markup' && item.detail.includes('shapedefaults')));
    assert.ok(report.issues.some(item=>item.reason==='target-schema' && item.part==='word/document.xml' && item.detail.includes('left')));
    assert.ok(report.issues.some(item=>item.reason==='target-schema' && item.part==='word/numbering.xml'));
    mkdirSync(output,{ recursive:true });
    copyFileSync(path,join(output,'docx-80-native-retained.docx'));
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
