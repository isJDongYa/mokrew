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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'transitional-records');
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const { RunningTree }=await installed('tree/dist/startup.js');
const name='docx-85-tidal-archive-certificate.docx';
const updated='Archive signature';
const documentPart='word/document.xml';
const settingsPart='word/settings.xml';
const xml=(parts,part)=>Buffer.from(parts[part]).toString();
const originalSettings=/<w:(writeProtection|documentProtection)\b[^>]*\/>/gu;
const originalMain=/<w:(numberingChange|commentRangeStart|commentRangeEnd|commentReference)\b[^>]*\/>|<w:(fldData|pgBorders)\b[\s\S]*?<\/w:\2>/gu;

function checkPreview(word) {
  const [first,second]=word.legacyNumberingRevisions;
  assert.deepEqual([first.kind,first.original,first.id,first.author],['paragraph','IV)','27','Mara Cho']);
  assert.deepEqual([second.kind,second.original,second.id,second.author],['field','2)','28','Rene Marin']);
  assert.ok(first.paragraphId && second.paragraphId && first.paragraphId !== second.paragraphId);
  const [comment]=word.comments;
  assert.equal(comment.author,'Mara Cho');
  assert.match(comment.text,/Keep the 1986 entry together with the archived copy/u);
  assert.equal(comment.endOffset-comment.startOffset,'Original archive notice'.length);
  assert.deepEqual(word.revisions.filter(item=>['30','31'].includes(item.id)).map(item=>[item.type,item.text]),
    [['delete','Northern register'],['insert','Western register']]);
  for (const [key,kind] of [['writeProtection','Write'],['documentProtection','Document']]) {
    const flags=word.settings[key];
    assert.deepEqual([flags.cryptProviderType,flags.cryptAlgorithmClass,flags.cryptAlgorithmType,flags.cryptAlgorithmSid,flags.cryptSpinCount],
      ['rsaAES','hash','typeAny',14,32000]);
    assert.deepEqual([flags.cryptProvider,flags.algIdExt,flags.algIdExtSource,flags.cryptProviderTypeExt,flags.cryptProviderTypeExtSource,flags.hash,flags.salt],
      ['Tidal Archive '+kind+' Provider','000000A1','Packet '+kind,'000000B9','Archive '+kind,'QXJjaGl2ZQ==','VGlkYWw=']);
  }
  assert.equal(word.settings.writeProtection.recommended,false);
  assert.equal(word.settings.documentProtection.enforcement,false);
  const [cambria,gothic]=word.fonts;
  assert.deepEqual([cambria.name,cambria.charset,cambria.characterSet,cambria.pitch,cambria.panose1],
    ['Cambria','00','windows-1252','variable','02040503050406030204']);
  assert.deepEqual([gothic.name,gothic.charset,gothic.characterSet,gothic.pitch,gothic.notTrueType],
    ['Archive Gothic','80','windows-31j','fixed',true]);
  assert.deepEqual(gothic.signature.codePageSubsets,['00000001','00000000']);
  const borders=word.sections[0].pageLayout.pageBorders;
  assert.deepEqual([borders.display,borders.offsetFrom,borders.zOrder],['firstPage','page','front']);
  const { top,right,bottom,left }=borders.edges;
  assert.deepEqual([top.style,top.sizeValue,top.space,top.color,top.shadow,top.frame],['apples',18,19,'46566A',true,false]);
  assert.deepEqual([top.image,top.topLeft,top.topRight],[
    {id:'rTopTile',resourceId:'word/media/archive-rail.png'},
    {id:'rLeftCorner',resourceId:'word/media/archive-left.png'},
    {id:'rRightCorner',resourceId:'word/media/archive-right.png'},
  ]);
  assert.deepEqual([right.style,bottom.style,left.style],['dotted','double','single']);
  const [simple,complex]=word.fields.filter(field=>field.legacyData);
  assert.deepEqual([simple.representation,simple.result,complex.representation,complex.result],['simple','Tidal ledger 1986','complex','West channel reading']);
  assert.deepEqual([simple,complex].flatMap(field=>field.legacyData.map(item=>[item.boundary,item.value,item.ast.attributes[0].value])),
    [['simple','  bWV0YS1zaW1wbGU=  ','preserve'],['begin','  bWV0YS1iZWdpbg==  ','preserve'],['end','bWV0YS1lbmQ=','preserve']]);
  const definitions=word.numbering.abstracts.flatMap(entry=>entry.levels);
  assert.deepEqual(definitions.map(item=>[item.format,item.legacy]),[
    ['upperRoman',{ enabled:true,space:'12pt',spacePoints:12,indent:'-180',indentPoints:-9 }],
    ['bullet',{ enabled:false,space:'240',spacePoints:12,indent:'6mm',indentPoints:6*72/25.4 }],
    ['decimalZero',{ enabled:true,space:'240',spacePoints:12,indent:'320',indentPoints:16 }],
  ]);
  assert.deepEqual(word.blocks.filter(item=>item.listMarker).map(item=>item.listMarker.text),['IV)','V)','◆','07.']);
}

test('DOCX-P162 P184 P185 P189 P190 P191 P192 retain legacy records, related border art and list data with a native save and reopen',async()=>{
  const room=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-85-')));
  const path=join(room,name);
  copyFileSync(join(fixtures,name),path);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(room,'default');
  const runtime=new RunningTree(join(room,'state'));
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:room,name:'Historical archives'});
    const call=(action,args)=>runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open=async()=>(await call('document.open',{path})).id;
    const preview=async(id,view)=>(await call('document.preview',{id,view})).content;
    const check=async id=>{
      const report=await preview(id,'word-schema-validation');
      assert.equal(report.invalidParts,0,JSON.stringify(report));
      const {word}=await preview(id);
      checkPreview(word);
      return word;
    };
    const source=unzipSync(readFileSync(path));
    const id=await open();
    const original=await check(id);
    await call('document.mode',{id,edit:true});
    const signature=original.blocks.find(block=>block.text.startsWith('Review signature'));
    await call('document.command',{id,command:{kind:'word.editTextSelection',paragraphId:signature.id,startOffset:0,endOffset:16,text:updated}});
    await call('document.command',{id,command:{kind:'word.editPageStory',action:'oddEven',sectionId:original.sections[0].id,enabled:true}});
    await call('document.save',{id});
    const written=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(written).sort(),Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(key=>!Buffer.from(source[key]).equals(Buffer.from(written[key]))),[documentPart,settingsPart]);
    for (const [part,pattern] of [[documentPart,originalMain],[settingsPart,originalSettings]]) {
      const before=xml(source,part).match(pattern);
      assert.ok(before.length>=2);
      assert.deepEqual(xml(written,part).match(pattern),before);
    }
    await call('document.discard',{id});
    const reopened=await check(await open());
    assert.ok(reopened.blocks.some(block=>block.text.startsWith(updated)));
    assert.equal(reopened.evenAndOddHeaders,true);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'docx-85-native-reopened.docx'));
  } finally {
    await runtime.close();
    rmSync(room,{recursive:true,force:true});
  }
});
