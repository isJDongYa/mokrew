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
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { raster } from './support/raster.mjs';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {decodePdfStream:decode}=await engine('content/pdfStreamContexts');
const source='pdf-87-native-replacement-font.pdf';
const filename='font-87/HarborFixtureEditable.ttf';
const font=sample(filename);
const python=verifier;
const readRuns=(a,page)=>read(a,{scope:'text',page}).items;
function fonts(ast){
  const {model}=ast;
  return [...model.objects.values()].flatMap(({objectNumber,value})=>{
    if (value?.entries?.Subtype?.value!=='Type0')return [];
    const top=value.entries, child=model.resolve(top.DescendantFonts[0]).entries;
    const descriptor=model.resolve(child.FontDescriptor).entries;
    return [{objectNumber,base:top.BaseFont.value,metadata:child.FontDescriptor.objectNumber,program:descriptor.FontFile2.objectNumber,
      sha:sha(decode(model.resolve(descriptor.FontFile2))),map:sha(decode(model.resolve(top.ToUnicode))),
      gids:sha(decode(model.resolve(child.CIDToGIDMap))),widths:child.W}];
  }).sort((a,b)=>a.objectNumber-b.objectNumber);
}
function replace(s,page,index,start,end,text,data=font){
  const target=readRuns(s.ast(),page)[index].editTarget;
  const command={operation:'replaceTextWithFont',pageNumber:page,start,end,target,
    replacement:{text,fontBase64:data.toString('base64')}};
  assert.equal(s.apply(command).changed,true);
}

test('PDF-K-088/089 standalone full font reused across pages and reopen, different file with identical name stays separate',async()=>{
  const original=sample(source);
  const s=open(source,original);
  s.apply({operation:'duplicatePage',pageNumber:1,position:2});
  replace(s,1,0,5,13,'中文');
  const baseline=compile(s.ast());
  const [first]=fonts(s.ast());
  assert.equal(first.sha,sha(font));
  const old=readRuns(s.ast(),1).map(r=>[r.text,r.x,r.y,r.fontName]);
  replace(s,2,0,5,13,'文中');
  assert.deepEqual(fonts(s.ast()),[first]);
  const target=readRuns(s.ast(),2)[1].editTarget;
  const partial=s.ast();
  assert.throws(()=>s.apply({operation:'replaceText',pageNumber:2,target,text:'中界'}));
  assert.equal(s.ast(),partial);
  replace(s,2,2,1,6,'中');
  const pair=fonts(s.ast());
  assert.equal(pair.length,2);
  assert.equal(pair[1].program,first.program);
  assert.equal(pair[1].metadata,first.metadata);
  assert.notEqual(pair[1].map,first.map);
  replace(s,2,0,0,4,'中');
  assert.deepEqual(fonts(s.ast()),pair);
  assert.equal(Object.keys(s.ast().pages[1].resources.entries.Font.entries).length,3);
  s.undo();
  assert.equal(readRuns(s.ast(),2)[0].text,'LEFT ');
  s.redo();
  const saved=s.serialize();
  s.close();
  const without={requireById:key=>key==='mokrew.trait.environment.filesystem'?{
    existsSync:()=>false,readFileSync:()=>{throw new Error('No local font access')}
  }:undefined};
  const absent=open('portable.pdf',saved,{environmentBonds:without});
  assert.deepEqual(fonts(absent.ast()),pair);
  assert.equal(read(absent.ast(),{scope:'search',query:'文中',page:2},{environmentBonds:without}).items.length,1);
  assert.equal(sha(await raster('ready.pdf',absent.ast(),1,2,without)),sha(await raster('prior.pdf',parse(baseline),1,2,without)));
  const current=readRuns(absent.ast(),2);
  const at=current.find(i=>i.text==='文中').editTarget;
  absent.apply({operation:'replaceText',pageNumber:2,target:at,text:'中文'});
  absent.undo();
  assert.ok(readRuns(absent.ast(),2).some(i=>i.text==='文中'));
  absent.redo();
  const final=absent.serialize();
  absent.close();
  const fresh=parse(final);
  assert.deepEqual(fonts(fresh),pair);
  assert.deepEqual(readRuns(fresh,1).map(r=>[r.text,r.x,r.y,r.fontName]),old);
  assert.ok(readRuns(fresh,2).some(i=>i.text==='中文'));
  const files=['baseline','reused','portable'].map((name,i)=>{
    const path=join(out,name+'.pdf');
    writeFileSync(path,[baseline,saved,final][i]);
    return path;
  });
  const external=JSON.parse(execFileSync(python,['-c',`import sys,pymupdf,hashlib
docs=[pymupdf.open(i) for i in sys.argv[1:]]
assert all(not d.is_repaired for d in docs)
assert len(set(hashlib.sha256(d[0].get_pixmap().samples).digest() for d in docs))==1
assert all('中文' in d[0].get_text() for d in docs)
assert '文中' in docs[1][1].get_text() and '中文' in docs[2][1].get_text()
print([len(d[1].get_fonts()) for d in docs])`,...files],{encoding:'utf8'}));
  const again=open('reused.pdf',baseline);
  replace(again,2,0,5,13,'文中');
  assert.deepEqual(fonts(again.ast()),[first]);
  const variant=execFileSync(python,['-c',`import sys,io
from fontTools.ttLib import TTFont
f=TTFont(io.BytesIO(sys.stdin.buffer.read()),recalcTimestamp=False)
m=f['hmtx'].metrics
w,b=m['hanMiddle']
m['hanMiddle']=(w+10,b)
f.save(sys.stdout.buffer)`],{input:font});
  replace(again,2,0,0,4,'中文',variant);
  const variants=fonts(again.ast());
  assert.equal(variants.length,2);
  assert.equal(variants[0].base,variants[1].base);
  assert.notEqual(variants[0].program,variants[1].program);
  assert.equal(variants[1].sha,sha(variant));
  assert.notDeepEqual(variants[0].widths,variants[1].widths);
  const withVariant=again.serialize();
  again.close();
  assert.deepEqual(fonts(parse(withVariant)),variants);
  writeFileSync(join(out,'variant.pdf'),withVariant);
  save('fonts',{source,input:sha(original),shared:pair,variants,external,bytes:[baseline.length,saved.length,final.length]});
});
