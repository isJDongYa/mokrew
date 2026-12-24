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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'revision-standard');
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const path=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const name='docx-69-tidal-intake-headers.docx',main='word/document.xml';
const bytes=readFileSync(join(path,name));
assert.ok(sha(bytes).startsWith('94443539c57e'));
writeFileSync(join(out,name),bytes);
const source=readFileSync(join(out,name));
const report={build:buildId(),source:{name,hash:sha(bytes)},scenarios:[],schema:[]};
const dump=()=>writeFileSync(join(out,'revision-standard.json'),JSON.stringify(report,null,2)+'\n');
const text=bytes=>strFromU8(unzipSync(bytes)[main]);
const section=text(source).match(/<w:sectPr>.*?<\/w:sectPr>/u)[0];
const edit=(body,sect=section)=>{
  const parts=unzipSync(source);
  parts[main]=strToU8(text(source).replace(/<w:body>.*?<\/w:body>/su,'<w:body>'+body+sect+'</w:body>'));
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
};
const date='2026-12-16T03:40:00Z';
const attrs=id=>' w:id="'+id+'" w:author="编辑'+id+'" w:date="'+date+'"';
const node=(tag,body,fields='')=>'<w:'+tag+fields+'>'+body+'</w:'+tag+'>';
const rev=(tag,id,body='')=>node(tag,body,attrs(id));
const run=(value,props='')=>node('r',props+node('t',value));
const p=(body,props='')=>node('p',props+body);
const pair=(a,b)=>'<w:gridCol w:w="'+a+'"/><w:gridCol w:w="'+b+'"/>';
const gridOld=pair(1600,2800),gridNew=pair(2100,2300);
const gridHistory=node('tblGridChange',node('tblGrid',gridOld),' w:id="31"');
const cell=value=>node('tc',p(run(value)));
const row=(props='')=>node('tr',props+cell('甲')+cell('乙'));
const table=(grid,extra='',pr='<w:tblPr/>')=>node('tbl',pr+node('tblGrid',grid)+row(extra));
const hdr=section.match(/<w:headerReference\b[^>]*\/>/gu);
const changedSection=section.replace('</w:sectPr>',rev('sectPrChange',32,
  '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>')+'</w:sectPr>');
const history=edit(table(gridNew+gridHistory)+p(run('尾段')),changedSection);
const raw=open(name,history);
const revisions=s=>s.read({scope:'revisions',limit:100}).word.items;
const summary=w=>({page:w.sections[0].pageLayout,headers:w.sections[0].headers?.map(h=>[h.type,h.partPath]),
  rows:w.blocks[0].rows?.map(r=>r.cells.map(c=>c.blocks.map(p=>p.text))),
  grid:w.blocks[0].grid,widths:w.blocks[0].columnWidths,markers:w.blocks[0].reviewMarkers});
const details=s=>revisions(s).map(({id})=>s.read({scope:'revisions',id}).word.item);
const payload=w=>w.blocks.map(block=>block.text);
const markup=s=>text(s.save());
const issues=async(s,part=main)=>(await s.validateSchema(undefined,part)).issues.map(({xpath,detail})=>({xpath,detail}));
const metadata=(s,ids)=>{
  const rows=details(s);
  assert.deepEqual(rows.map(r=>r.id),ids.map(String));
  for(const r of rows)if(r.type!=='table-grid-format'){
    assert.equal(r.author,'编辑'+r.id);
    assert.equal(r.date,date);
  }
  return rows;
};
function projection(s,check){
  const initial=s.ast(),previous=s.state(),saved=sha(s.save());
  const original=s.reviewAst('original').word;
  const final=s.reviewAst('final').word;
  check(original,final);
  assert.equal(initial,s.ast());
  assert.deepEqual(s.state(),previous);
  assert.equal(sha(s.save()),saved);
}
async function test(label,input,inspect,checks){
  const s=open(name,input);
  assert.deepEqual(await issues(s),[],label);
  const before=inspect(s);
  assert.equal(sha(s.save()),sha(input));
  const result={label,input:sha(input),xml:text(input).match(/<w:body>.*<\/w:body>/su)[0],before,decisions:[]};
  report.scenarios.push(result);dump();
  for(const [id,resolution,verify] of checks){
    const session=open(name,input);
    const command={kind:'word.resolveRevision',revisionId:String(id),resolution};
    const initial=session.ast(),receipt=session.apply(command),changed=session.ast();
    assert.equal(receipt.changed,true,label+' '+id+' '+resolution);
    assert.deepEqual(receipt.changedParts,[main]);
    const expected=verify(session);
    assert.ok(session.undo()&&session.ast()===initial);
    assert.equal(sha(session.save()),sha(input));
    assert.ok(session.redo()&&session.ast()===changed);
    assert.deepEqual(verify(session),expected);
    const saved=Buffer.from(session.save()),cold=open(name,saved);
    assert.deepEqual(verify(cold),expected);
    assert.deepEqual(await issues(cold),[],label+' saved package');
    const a=unzipSync(input),b=unzipSync(saved);
    for(const part of Object.keys(a))if(part!==main)assert.deepEqual(a[part],b[part]);
    writeFileSync(join(out,label+'-'+id+'-'+resolution+'.docx'),saved);
    result.decisions.push({command,undoExact:true,redoExact:true,reopened:true,parts:receipt.changedParts,
      saved:sha(saved),xml:markup(cold).match(/<w:body>.*<\/w:body>/su)[0],expected});
    dump();
  }
  console.log(label,result.decisions.length);
}
const both=(id,verify)=>['accept','reject'].map(decision=>[id,decision,s=>verify(s,decision==='accept')]);
const preservedHeaders=summary(raw.ast().word).headers;
assert.equal(preservedHeaders.length,3);
const shape=(w,priorGrid,priorSection)=>{
  const data=summary(w);
  assert.deepEqual(data.widths,priorGrid?[80,140]:[105,115]);
  assert.deepEqual(data.headers,preservedHeaders);
  assert.equal(data.page.orientation,priorSection?'landscape':'portrait');
  assert.deepEqual(data.rows,[[['甲'],['乙']]]);
  return data;
};
await test('table-section',history,s=>{
  const rows=metadata(s,[31,32]);
  assert.equal(rows[0].type,'table-grid-format');
  assert.equal(rows[0].locations[0].tableId,s.ast().word.blocks[0].id);
  assert.equal(rows[0].author,undefined);
  assert.deepEqual(rows[0].previousProperties.children.map(a=>a.attributes[0].value),['1600','2800']);
  assert.equal(rows[1].previousProperties.children[0].attributes[2].value,'landscape');
  const data={rows,markup:shape(s.ast().word,false,false)};
  projection(s,(old,final)=>{data.original=shape(old,true,true); data.final=shape(final,false,false)});
  return data;
},[
  ...both(31,(s,accept)=>{
    metadata(s,[32]);
    assert.ok(!markup(s).includes('tblGridChange'));
    assert.ok(markup(s).includes(accept?gridNew:gridOld));
    assert.deepEqual(markup(s).match(/<w:headerReference\b[^>]*\/>/gu),hdr);
    return shape(s.ast().word,!accept,false);
  }),
  ...both(32,(s,accept)=>{
    metadata(s,[31]);
    assert.ok(!markup(s).includes('sectPrChange'));
    assert.ok(markup(s).includes(gridHistory));
    assert.deepEqual(markup(s).match(/<w:headerReference\b[^>]*\/>/gu),hdr);
    return shape(s.ast().word,false,!accept);
  }),
]);
const deleted=value=>node('r',node('delText',value));
const changes=edit(p(run('左')+rev('del',11,deleted('旧'))+rev('ins',12,run('新'))+run('右')));
await test('insert-delete',changes,s=>{
  const rows=metadata(s,[11,12]);
  assert.deepEqual(rows.map(a=>[a.type,a.text]),[['delete','旧'],['insert','新']]);
  projection(s,(original,final)=>{
    assert.deepEqual(payload(original),['左旧右']);
    assert.deepEqual(payload(final),['左新右']);
  });
  assert.ok(markup(s).includes('<w:delText>旧</w:delText>'));
  return rows;
},[
  ...both(11,(s,accept)=>{
    metadata(s,[12]);
    assert.equal(markup(s).includes('<w:t>旧</w:t>'),!accept);
    assert.ok(!markup(s).includes('w:delText'));
    assert.deepEqual(payload(s.ast().word),[accept?'左新右':'左旧新右']);
    return payload(s.ast().word);
  }),
  ...both(12,(s,accept)=>{
    metadata(s,[11]);
    assert.equal(markup(s).includes('<w:t>新</w:t>'),accept);
    assert.ok(markup(s).includes('<w:delText>旧</w:delText>'));
    return payload(s.ast().word);
  }),
]);
const nested=edit(p(run('前')+rev('ins',13,run('增')+rev('del',14,deleted('删'))+run('补'))+run('后')));
await test('nested',nested,s=>{
  const rows=metadata(s,[13,14]);
  projection(s,(original,final)=>{
    assert.deepEqual(payload(original),['前后']);
    assert.deepEqual(payload(final),['前增补后']);
  });
  assert.deepEqual(rows.map(a=>a.text),['增删补','删']);
  return rows;
},[
  ...both(13,(s,accept)=>{
    const rows=metadata(s,accept?[14]:[]);
    assert.equal(markup(s).includes('w:delText'),accept);
    assert.deepEqual(payload(s.ast().word),[accept?'前增删补后':'前后']);
    return rows;
  }),
  ...both(14,(s,accept)=>{
    const rows=metadata(s,[13]);
    assert.deepEqual(payload(s.ast().word),[accept?'前增补后':'前增删补后']);
    assert.ok(!markup(s).includes('w:delText'));
    return rows;
  }),
]);
for(const [tag,id] of [['ins',15],['del',16]]){
  const marked=edit(p(run('第一'),node('pPr',node('rPr',rev(tag,id))))+p(run('第二')));
  const one=['第一第二'],two=['第一','第二'];
  await test('paragraph-'+tag,marked,s=>{
    const rows=metadata(s,[id]);
    assert.equal(rows[0].type,tag==='ins'?'paragraph-insert':'paragraph-delete');
    projection(s,(old,final)=>{
      assert.deepEqual(payload(old),tag==='ins'?one:two);
      assert.deepEqual(payload(final),tag==='ins'?two:one);
    });
    return rows;
  },both(id,(s,accept)=>{
    metadata(s,[]);
    assert.deepEqual(payload(s.ast().word),(tag==='ins')===accept?two:one);
    return payload(s.ast().word);
  }));
}

// Each side of a move can drive the same decision. The range IDs and run
// revision IDs are distinct, and a different author owns each endpoint.
const move=(name,range,id,body)=>node(name+'RangeStart','',attrs(range)+' w:name="Transit"')
  +rev(name,id,body)+node(name+'RangeEnd','',' w:id="'+range+'"');
const transit=edit(p(run('一')+move('moveFrom',101,17,deleted('转'))+run('二'))+p(run('三')+move('moveTo',102,18,run('转'))+run('四')));
const moved=['一二','三转四'],stationary=['一转二','三四'];
await test('paired-move',transit,s=>{
  const rows=metadata(s,[17,18]);
  assert.deepEqual(rows.map(a=>[a.type,a.moveName,a.pairedRevisionId,a.logicalId,a.text]),
    [['move-from','Transit','18','17','转'],['move-to','Transit','17','17','转']]);
  projection(s,(old,final)=>{
    assert.deepEqual(payload(old),stationary);
    assert.deepEqual(payload(final),moved);
  });
  return rows;
},[17,18].flatMap(id=>both(id,(s,accept)=>{
  metadata(s,[]);
  assert.deepEqual(payload(s.ast().word),accept?moved:stationary);
  assert.doesNotMatch(markup(s),/w:(moveFrom|moveTo|delText)/u);
  return payload(s.ast().word);
})));
const runChange=node('rPr','<w:b/>'+rev('rPrChange',19,node('rPr','<w:i/>')));
const paraChange=node('pPr','<w:jc w:val="center"/>'+rev('pPrChange',20,node('pPr','<w:jc w:val="left"/>')));
const format=edit(p(run('格式',runChange),paraChange));
await test('format',format,s=>{
  const rows=metadata(s,[20,19]);
  assert.deepEqual(rows.map(a=>a.previousProperties.children[0].name),['jc','i']);
  projection(s,(old,final)=>{
    const before=old.blocks[0].runs[0],after=final.blocks[0].runs[0];
    assert.ok(before.italic&&!before.bold&&after.bold&&!after.italic);
    assert.equal(old.blocks[0].paragraphFormat.alignment,'left');
    assert.equal(final.blocks[0].paragraphFormat.alignment,'center');
  });
  return rows;
},[19,20].flatMap(id=>both(id,(s,accept)=>{
  metadata(s,[id===19?20:19]);
  const current=s.ast().word.blocks[0];
  assert.equal(current.text,'格式');
  assert.equal(!!current.runs[0].bold,id!==19||accept);
  assert.equal(!!current.runs[0].italic,id===19&&!accept);
  assert.equal(current.paragraphFormat.alignment,id===20&&!accept?'left':'center');
  return {alignment:current.paragraphFormat.alignment,bold:!!current.runs[0].bold,italic:!!current.runs[0].italic};
})));
const isolated=edit(p(run('一'),node('pPr','<w:jc w:val="center"/>'+node('rPr',rev('ins',22)+'<w:b/>')
  +section+rev('pPrChange',21,node('pPr','<w:jc w:val="left"/>'))))+p(run('二')),'<w:sectPr/>');
await test('paragraph-ownership',isolated,s=>metadata(s,[22,21]),both(21,(s,accept)=>{
  const rows=metadata(s,[22]);
  assert.equal(s.ast().word.sections.length,2);
  assert.deepEqual(markup(s).match(/<w:headerReference\b[^>]*\/>/gu),hdr);
  assert.equal(s.ast().word.blocks[0].paragraphFormat.alignment,accept?'center':'left');
  assert.ok(markup(s).includes('<w:b/>'));
  return rows;
}));

const rowChange=node('trPr',rev('ins',24)+rev('trPrChange',23,node('trPr','<w:cantSplit/>')));
const exceptions=node('tblPrEx','<w:tblW w:w="3100" w:type="dxa"/>'+rev('tblPrExChange',25,
  node('tblPrEx','<w:tblW w:w="2500" w:type="dxa"/>')));
const rowInput=edit(table(gridNew,exceptions+rowChange)+p(run('after')));
await test('row-ownership',rowInput,s=>{
  const rows=metadata(s,[25,24,23]);
  assert.equal(rows[0].locations[0].rowId,s.ast().word.blocks[0].rows[0].id);
  return rows;
},[
  ...both(23,(s,accept)=>{
    const rows=metadata(s,[25,24]);
    assert.equal(markup(s).includes('w:cantSplit'),!accept);
    return rows;
  }),
  ...both(25,(s,accept)=>{
    const rows=metadata(s,[24,23]);
    assert.ok(markup(s).includes(accept?'w:w="3100"':'w:w="2500"'));
    return rows;
  }),
]);
const remembered=edit(p(run('甲'),node('pPr',node('rPr','<w:b/>'+rev('rPrChange',26,
  node('rPr',rev('del',27)+'<w:i/>')))))+p(run('乙')));
await test('historical-marker',remembered,s=>{
  const rows=metadata(s,[26]);
  assert.equal(rows[0].previousProperties.children[0].name,'del');
  return rows;
},both(26,(s,accept)=>{
  const rows=metadata(s,accept?[]:[27]);
  assert.equal(markup(s).includes('<w:i/>'),!accept);
  return rows;
}));

assert.equal(sha(readFileSync(join(path,name))),report.source.hash);
report.finishBuild=buildId();
assert.equal(report.finishBuild,report.build);
dump();
console.log(report.scenarios.length,report.scenarios.reduce((n,a)=>n+a.decisions.length,0));
