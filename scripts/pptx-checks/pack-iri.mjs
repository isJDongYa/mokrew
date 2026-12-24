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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { zipSync, unzipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { archiveModes, editions, writeCopy } from './support/native-edits.mjs';

const { read, output: out, build } = decks('pack-iri');
const { createPptxDocumentSession: open, createPptxDocumentSessionWithPassword } = await runtime();
const { pptxSourceGraph } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/sourceGraph.js');
const { composePackIri, parsePackIri, samePackResource, resolvePackTarget, packPartKey, packItemKey } =
  await installed('document/dist/opc/opc/packIri.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const sample='pptx-07-tables-and-charts.pptx';
const seed=read(sample);
const slide='ppt/slides/slide1.xml';
const links='ppt/slides/_rels/slide1.xml.rels';
const types='[Content_Types].xml';
const report={sample,seed:sha(seed),tree:build,cases:[]};
const original=unzipSync(seed);
test('Pack part comparisons fold only ASCII and check each segment boundary',()=>{
  for(const item of ['_rels/.rels','PPT/SlideLayouts/slideLayout1.xml','A-9.B/_X/..C','a...b','.a/a.-b']) {
    assert.equal(packPartKey(item),item.toLowerCase());
    assert.equal(packItemKey(item),item.toLowerCase());
  }
  assert.equal(packItemKey('[Content_Types].XML'),'[content_types].xml');
  assert.equal(packItemKey('PIC.A/[2].LAST.Piece'),'pic.a/[2].last.piece');
  assert.equal(packPartKey('R/%C3%89.%3A'),'r/É.%3a');
  for(const item of ['', '/', '/a','a/', 'a//b','a./b','./b','../b','a/b.', 'a/.','a/..','a/%2F','a/%41','a/%','a?b','a\nb','a\n']) {
    assert.throws(()=>packPartKey(item), /Unsafe OPC part name/);
    assert.throws(()=>packItemKey(item), /Unsafe OPC part name/);
  }
});
// Construct the isolated ZIP variants without parsing their deliberately
// invalid names through the editor before the actual import checks.
function append(data,path,child,root) {
  const xml=Buffer.from(data[path]).toString();
  const end='</'+root+'>';
  assert.equal(xml.split(end).length,2,path);
  data[path]=Buffer.from(xml.replace(end,child+end));
}
function attach(data,id,target,path=links,mode='Internal') {
  append(data,path,'<Relationship Id="'+id+'" Type="urn:mokrew:test:pack-iri" TargetMode="'+mode+'" Target="'+target+'"/>','Relationships');
}
const zip=data=>Buffer.from(zipSync(data,{mtime:new Date('2001-01-01T00:00:00Z')}));
const store=(name,bytes)=>{ writeFileSync(join(out,name+'.pptx'),bytes);return sha(bytes); };

const location='https://example.org/samples/morning.pptx';
test('PK-07 E2 §6.3.2–5 and §6.4 compose, resolve and compare pack IRIs offline',()=>{
  const resource='/a/b/foo.xml';
  const historical='pack://http%3c,,www.my.com,packages.aspx%3fmy.package';
  assert.equal(parsePackIri(historical+resource).location,'http://www.my.com/packages.aspx?my.package');
  assert.ok(samePackResource(historical,historical+'/'));
  assert.ok(samePackResource(historical+resource,historical.replace('%3c','%3A')+'/A/B/FOO.XML#section'));
  assert.ok(!samePackResource(historical+resource,historical+'/a/b/other.xml'));
  const absolute='https://example.org/a,b%20c/@index?source=1';
  const pack=composePackIri(absolute+'#discarded',resource);
  assert.deepEqual(parsePackIri(pack+'?copy=1#chapter'),{location:absolute,part:resource,query:'copy=1',fragment:'chapter'});
  assert.ok(samePackResource(pack,pack+'?copy=1'));
  for (const [owner,target,part] of [['a/b/foo.xml','/b/bar.xml','b/bar.xml'],['a/b/foo.xml','bar.xml','a/b/bar.xml'],
    ['a/b/foo.xml','../bar.xml','a/bar.xml'],['','bar.xml','bar.xml'],['a/b/foo.xml','#ref','a/b/foo.xml#ref']]) {
    assert.equal(resolvePackTarget(owner,target),part);
  }
  const invalid=['pack://','pack://example.com','pack://pack%3A,,example.org/x','pack://https%3A,,example.org/a/../b',
    'pack://https%3A,,example.org/ab%2Fcd','pack://https%3A,,example.org/a#x#y','pack://wrong%ZZ/a'];
  for (const value of invalid) assert.throws(()=>parsePackIri(value),undefined,value);
  report.pack={pack,historical,invalid};
});

const cases=[
  ['literal','/Evidence/A!B.bin','evidence/a!b.bin'],
  ['escaped','/Evidence/A%21B.bin','evidence/a%21b.bin'],
  ['reserved','../evidence/MARK%3f%23.bin','ppt/evidence/Mark%3F%23.bin'],
  ['percent','./../evidence/Rate%25.bin','ppt/evidence/rate%25.bin'],
  ['dot','./a/.././../evidence/Rate%25.bin?edition=first#reference','ppt/evidence/rate%25.bin','?edition=first#reference'],
  ['text','/EVIDENCE/报告.bin','Evidence/%E6%8A%A5%E5%91%8A.bin'],
  ['upper','/Evidence/É.bin','Evidence/%C3%89.bin'],
  ['lower','/Evidence/é.bin','Evidence/%C3%A9.bin'],
  ['fragment','#local',slide,'#local'],
  ['query','?index=2#local',slide,'?index=2#local'],
  ['root-fragment','/PPT/SLIDES/SLIDE1.XML#headline',slide,'#headline','_rels/.rels'],
  ['piece','/evidence/split.bin','Evidence/SPLIT.bin'],
  ['pack',composePackIri(location,'/media/icon.png')+'#logo',undefined,'',links,'External'],
].map(([id,target,path,suffix='',part=links,mode='Internal'])=>({id:'rPack-'+id,target,path,suffix,part,mode}));

test('PK-07 two case-sensitive Unicode keys and reserved escapes stay distinct across save, encryption and cold reopen',async()=>{
  const data={...original};
  append(data,types,'<Default Extension="bin" ContentType="application/octet-stream"/>','Types');
  for(const {id,target,path,part,mode} of cases) {
    attach(data,id,target,part,mode);
    if (!path || path===slide || data[path]) continue;
    if (id==='rPack-piece') {
      data[path.toLowerCase()+'/[1].LAST.PIECE']=Buffer.from('segment2');
      data[path+'/[0].Piece']=Buffer.from('segment1');
    } else data[path]=Buffer.from(id);
  }
  append(data,types,'<Override PartName="/EVIDENCE/A!B.bin" ContentType="application/test-literal"/>'+
    '<Override PartName="/EVIDENCE/A%21B.bin" ContentType="application/test-escaped"/>','Types');
  const input=zip(data);
  const source=store('source',input);
  const inspect=doc=>{
    const graph=pptxSourceGraph(doc.ast().source);
    for (const row of cases) {
      const owner=row.part===links ? slide:'';
      const edge=graph.edge(owner,row.id);
      assert.equal(edge.link.target,row.target,row.id);
      assert.equal(edge.link.targetMode,row.mode,row.id);
      assert.equal(edge.link.resolvedTarget,row.path ? row.path+row.suffix : row.target,row.id);
      assert.equal(edge.status,row.path?'internal':'external',row.id);
      if (!row.path) continue;
      assert.equal(edge.destination,row.path,row.id);
      const part=doc.ast().source.parts.find(item=>item.partPath===row.path);
      if (row.id==='rPack-literal') assert.equal(part.contentType,'application/test-literal');
      if (row.id==='rPack-escaped') assert.equal(part.contentType,'application/test-escaped');
      if (row.id==='rPack-piece') assert.equal(Buffer.from(doc.readPart(row.path)).toString(),'segment1segment2');
    }
  };
  const d=open('source.pptx',input);
  try {
    inspect(d);
    const before=d.ast();
    const first=before.presentation.slides[0];
    assert.equal(first.partPath,slide);
    const command={kind:'presentation.setSlideHidden',slideId:first.id,hidden:true};
    assert.ok(d.preflight(command).changed);
    assert.equal(d.ast(),before);
    assert.ok(d.apply(command).changed);
    inspect(d);
    const after=d.ast();
    assert.ok(d.undo());
    assert.equal(d.ast(),before);
    inspect(d);
    assert.ok(d.redo());
    assert.equal(d.ast(),after);
    inspect(d);
    const saved=[];
    for (const archiveMode of archiveModes) {
      const checks=[];
      for(const edition of editions) {
        const report=await d.validateSchema({purpose:'delivery',edition,archiveMode});
        assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,2)));
        checks.push({edition,checked:report.checkedParts,sha256:report.sha256});
      }
      const file=archiveMode+'.pptx';
      const bytes=writeCopy(d,join(out,file),archiveMode,slide);
      const hash=sha(bytes);
      assert.ok(checks.every(item=>item.sha256===hash));
      const reopened=open(file,bytes);
      try {
        inspect(reopened);
        assert.ok(reopened.ast().presentation.slides[0].hidden);
      } finally { reopened.close(); }
      saved.push({archiveMode,hash,checks});
    }
    const password='Fictitious Pack IRI test';
    const encrypted=d.serializeEncrypted({password});
    const protectedHash=store('protected',encrypted);
    const unlocked=await createPptxDocumentSessionWithPassword('protected.pptx',readFileSync(join(out,'protected.pptx')),{password});
    try {
      inspect(unlocked);
      assert.ok(unlocked.ast().presentation.slides[0].hidden);
    } finally { unlocked.close(); }
    report.positive={source,cases,saved,protectedHash};
  } finally { d.close(); }

});

const add=name=>data=>{data[name]=Buffer.from('test');};
const link=(target,part=links)=>data=>attach(data,'rInvalid',target,part);
const failures=[
  ['duplicate',add('PPT/SLIDES/SLIDE1.XML'),/Duplicate OPC part/u],
  ['ancestor',add('PPT/SLIDES'),/Derivable OPC part/u],
  ['descendant',add('PPT/SLIDES/SLIDE1.XML/data.bin'),/Derivable OPC part/u],
  ['missing-segment',add('Evidence//a.bin'),/Unsafe OPC part/u],
  ['literal-dot',add('Evidence/./a.bin'),/Unsafe OPC part/u],
  ['terminal-dot',add('Evidence/a.bin.'),/Unsafe OPC part/u],
  ['encoded-dot',add('Evidence/%2e%2E/a.bin'),/Unsafe OPC part/u],
  ['encoded-slash',add('Evidence/a%2Fb.bin'),/Unsafe OPC part/u],
  ['encoded-backslash',add('Evidence/a%5Cb.bin'),/Unsafe OPC part/u],
  ['encoded-unreserved',add('Evidence/%41.bin'),/Unsafe OPC part/u],
  ['truncated',add('Evidence/%5.bin'),/invalid percent encoding/u],
  ['literal-space',add('Evidence/a b.bin'),/Unsafe OPC part/u],
  ['raw-fragment',add('Evidence/a#x.bin'),/Unsafe OPC part/u],
  ['piece-gap',add('Evidence/missing.bin/[1].last.PIECE'),/sequence is incomplete/u],
  ['piece-and-file',add('PPT/SLIDES/SLIDE1.XML/[0].LAST.PIECE'),/mixes whole/u],
  ['target-escape',link('../../../escape.bin'),/Unsafe OPC relationship/u],
  ['root-escape',link('/a/../../escape.bin'),/Unsafe OPC relationship/u],
  ['empty-target-segment',link('../slides//slide1.xml'),/Unsafe OPC relationship/u],
  ['absolute',link('https://example.invalid/file.xml'),/absolute URI/u],
  ['authority',link('//example.invalid/file.xml'),/Unsafe OPC relationship/u],
  ['terminal-parent',link('../..'),/Unsafe OPC relationship/u],
  ['bad-percent',link('./slide1.xml#bad%QQ'),/Unsafe OPC relationship/u],
  ['encoded-separator',link('../slides%2Fslide1.xml'),/Unsafe OPC relationship/u],
  ['encoded-parent',link('%2e%2e/slides/slide1.xml'),/Unsafe OPC relationship/u],
  ['alias',link('./%73lide1.xml'),/Unsafe OPC relationship/u],
  ['root-fragment-only',link('#local','_rels/.rels'),/Unsafe OPC relationship/u],
  ['root-query-only',link('?x=1','_rels/.rels'),/Unsafe OPC relationship/u],
  ['double-fragment',link('#a#b'),/Unsafe OPC relationship/u],
  ['override-attempt',data=>append(data,types,'<Override PartName="/a/../ppt/slides/slide1.xml" ContentType="text/xml"/>','Types'),/Unsafe OPC part/u],
  ['override-case',data=>append(data,types,'<Override PartName="/PPT/SLIDES/SLIDE1.XML" ContentType="text/xml"/>','Types'),/Duplicate OPC Override/u],
];
for(const [kind,mutate,reason] of failures) test('PK-07 reject '+kind,()=>{
  const data={...original};
  mutate(data);
  const bytes=zip(data);
  const sha256=store('invalid-'+kind,bytes);
  const load=()=>open(kind+'.pptx',readFileSync(join(out,'invalid-'+kind+'.pptx')));
  assert.throws(load,error=>{
    assert.match(error.message,reason);
    report.cases.push({kind,sha256,code:error.code,message:error.message});
    return true;
  });
});

test('PK-07 pack names are opt-in and retain existing behavior for other formats',()=>{
  const data={...original};
  add('A!b.bin')(data);
  add('A%21b.bin')(data);
  const bytes=zip(data);
  assert.throws(()=>readOoxmlArchive(bytes),/Duplicate OPC part/u);
  assert.ok(readOoxmlArchive(bytes,{packIri:true}).has('A%21b.bin'));
});
after(()=>{
  writeFileSync(join(out,'pack-iri-trace.json'),JSON.stringify(report));
  assert.equal(report.cases.length,30);
  assert.equal(report.positive.cases.length,13);
  assert.equal(report.positive.saved.length,2);
  assert.equal(sha(read(sample)),report.seed);
});
