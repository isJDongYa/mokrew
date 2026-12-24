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
// After check-docx-table-look.mjs, run this with the same output directory.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { tableDeclarationProbe } from '../docx-table-declarations.mjs';

const output=resolve(process.argv[2] ?? 'dist/test-results/docx-table-look');
const keys=ids=>ids.map(n=>'X-'+String(n).padStart(3,'0'));
const replace=(pattern,content)=>({transform:xml=>xml.replace(pattern,content)});
const tableBody=body=>replace(/(<w:tbl\b[^>]*>).*?<\/w:tbl>/su,(_,head)=>head+body+'</w:tbl>');
const firstRow=/<w:tr\b.*?<\/w:tr>/su;
const firstCell=/<w:tc\b.*?<\/w:tc>/su;

async function run(family){
  const {strict,report,session,check,edit,element:e,tag,rev}=tableDeclarationProbe(output,family);
  const probe=(ids,...args)=>check(keys(ids),...args);
  const tc=e('tc',tag('p')),tr=e('tr',tc);
  const props=tag('tblPr'),grid=tag('tblGrid');
  const table=children=>tableBody(props+grid+children);
  const row=children=>replace(firstRow,e('tr',children));
  const xmlNode=children=>'<w:customXml w:uri="urn:local:table" w:element="Host">'+children+'</w:customXml>';
  const control=(children,lock='')=>e('sdt',e('sdtPr',lock)+tag('sdtEndPr')+e('sdtContent',children));
  const delimited=(name,startAttrs)=>tag(name+'Start',startAttrs)+tag(name+'End','w:id="813"');
  const ranges=[
    delimited('bookmark','w:id="813" w:name="CellRange"'),
    ...['moveFromRange','moveToRange'].map(name=>delimited(name,rev+' w:date="2026-12-16T00:00:00Z" w:name="Move"')),
    delimited('commentRange','w:id="813"'),
    ...['customXmlInsRange','customXmlDelRange','customXmlMoveFromRange','customXmlMoveToRange'].map(name=>delimited(name,rev)),
  ];
  const mathNS=strict?'http://purl.oclc.org/ooxml/officeDocument/math':'http://schemas.openxmlformats.org/officeDocument/2006/math';
  const math='<m:oMath xmlns:m="'+mathNS+'"><m:r><m:t>x</m:t></m:r></m:oMath>';
  const mathPara='<m:oMathPara xmlns:m="'+mathNS+'">'+math+'</m:oMathPara>';
  const runs=[tag('proofErr','w:type="spellStart"')+tag('proofErr','w:type="spellEnd"'),
    delimited('perm','w:id="813" w:edGrp="everyone"'),...['ins','del','moveFrom','moveTo'].map(name=>tag(name,rev)),
    ranges[0],math,mathPara];

  await probe([248],'no rows',table(''));
  await probe([248],'one row',table(tr));
  await probe([248],'multiple rows',table(tr+tr));
  for (const body of ['',props,grid,grid+props,props+props+grid,props+grid+grid,props+grid+tc]) {
    await probe([248],'bad table '+body,tableBody(body),false);
  }
  for (const marker of ranges) await probe([248,429],marker,tableBody(marker+props+grid+tr));
  await probe([429],'multiple ranges',tableBody(ranges.join('')+props+grid+tr));
  await probe([429],'bad range element',tableBody(tag('unexpected')+props+grid),false);
  await probe([429],'misplaced',tableBody(props+ranges[0]+grid),false);
  await probe([201],'empty',row(''));
  await probe([201],'ordered',row(tag('tblPrEx')+tag('trPr')+tc));
  await probe([201],'all row IDs',replace(firstRow,'<w:tr w:rsidRPr="ABCDEF00" w:rsidR="ABCDEF01" w:rsidDel="ABCDEF02" w:rsidTr="ABCDEF03">'+tc+'</w:tr>'));
  for(const attr of ['rsidRPr','rsidR','rsidDel','rsidTr']) {
    await probe([201],'malformed '+attr,replace(firstRow,'<w:tr w:'+attr+'="BAD">'+tc+'</w:tr>'),false);
  }
  for (const xml of [tag('trPr')+tag('tblPrEx'),tag('tblPrEx').repeat(2),tag('trPr').repeat(2),tc+tag('trPr')]){
    await probe([201],'bad row '+xml,row(xml),false);
  }
  for(const [place,child,owner,custom,ctrl,content,group] of [
    [table,tr,248,49,222,213,415],[row,tc,201,47,209,212,414],
  ]) {
    const wrong=child===tr?tc:tr;
    await probe([custom],'empty',place(xmlNode('')));
    await probe([custom],'properties first',place(xmlNode(tag('customXmlPr')+child)));
    await probe([custom],'properties last',place(xmlNode(child+tag('customXmlPr'))),false);
    await probe([custom],'duplicate properties',place(xmlNode(tag('customXmlPr').repeat(2))),false);
    await probe([custom],'missing element',place(e('customXml',child)),false);
    await probe([ctrl],'empty',place(tag('sdt')));
    await probe([ctrl],'ordered',place(control(child)));
    for(const key of ['sdtPr','sdtEndPr','sdtContent']) await probe([ctrl],'duplicate '+key,place(e('sdt',tag(key).repeat(2))),false);
    await probe([ctrl],'bad order',place(e('sdt',tag('sdtContent')+tag('sdtPr'))),false);
    const branches=[child,child.repeat(2),xmlNode(child),control(child),...runs];
    for(const item of branches){
      await probe([owner,group],item,place(item));
      await probe([content],item,place(control(item)));
      await probe([custom],item,place(xmlNode(item)));
    }
    await probe([content],'empty',place(control('')));
    await probe([owner,group],'wrong level',place(wrong),false);
    await probe([content],'wrong level',place(control(wrong)),false);
    await probe([custom],'wrong level',place(xmlNode(wrong)),false);
  }
  const block=e('p',e('r',e('t','Block')));
  const blocks=[block,block+block,e('tbl',props+grid+tr),xmlNode(block),control(block)];
  for (const item of [...blocks,...runs]){
    const ids=[410,411,413];
    if(runs.includes(item)) ids.push(432);
    if(item===math||item===mathPara) ids.push(420);
    await probe(ids,item,{cellBody:item});
  }
  await probe([410,411,413],'empty',{cellBody:''});
  await probe([411],'altChunk repeated',{cellBody:tag('altChunk').repeat(2)});
  await probe([410,411,413,432,420],'unexpected',{cellBody:tag('unexpected')},false);
  await probe([432,420],'invalid math',{cellBody:'<m:unknown xmlns:m="'+mathNS+'"/>'},false);
  await probe([432,420],'several math groups',{cellBody:math+mathPara+math});
  console.log(family,report.cases.length,'member cases');
  const first=t=>t.rows[0].cells[0];
  const format=(s,t)=>s.apply({kind:'word.setTableCellProperties',tableId:t.id,cellId:first(t).id,properties:{verticalAlign:'bottom'}});
  const rowHeight=(s,t)=>s.apply({kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[0].id,properties:{height:27,heightRule:'exact'}});
  for (const [pattern,level,ids] of [[firstRow,'row',[201,248,415,49,222,213]],[firstCell,'cell',[201,248,414,47,209,212]]]){
    for(const [type,wrap] of [['xml',xmlNode],['control',control],['nested',inner=>control(xmlNode(inner))]]) {
      const wrapParams=replace(pattern,src=>wrap(src));
      await edit(level+'-'+type,keys(ids),wrapParams,(s,t)=>{
        assert.equal(t.rows.length,4);
        assert.equal(t.rows[0].cells.length,4);
        format(s,t);
      },(t,xml)=>{
        assert.equal(t.rows.length,4);
        assert.equal(t.rows[0].cells.length,4);
        assert.equal(first(t).verticalAlign,'bottom');
        assert.equal(t.rows[0].cells[1].verticalAlign,undefined);
        assert.equal(t.rows[1].cells[0].verticalAlign,undefined);
        if (type!=='control') assert.match(xml,/<w:customXml\b[^>]*w:element="Host"[^>]*>.*?<w:vAlign w:val="bottom"\/>.*?<\/w:customXml>/su);
        if (type!=='xml') assert.match(xml,/<w:sdtContent>.*?<w:vAlign w:val="bottom"\/>.*?<\/w:sdtContent>/su);
        return {rows:t.rows.length,cells:t.rows[0].cells.length,first:first(t).verticalAlign};
      });
    }
    for(const lock of ['contentLocked','sdtContentLocked']) {
      const s=session(replace(pattern,src=>control(xmlNode(src),tag('lock','w:val="'+lock+'"'))));
      const before=s.save();
      const t=s.ast().word.blocks.find(b=>b.type==='table');
      assert.throws(()=>format(s,t),/locked/iu);
      if(level==='row') assert.throws(()=>rowHeight(s,t),/locked/iu);
      assert.equal(s.state().cursor,0);
      assert.deepEqual(s.save(),before);
      s.close();
      (report.blocked??=[]).push({level,lock,unchanged:true});
    }
  }
  await edit('row-wrapped-height',keys([201,248,415,49,222,213]),
    replace(firstRow,src=>xmlNode(control(src))),rowHeight,
    (t,xml)=>{
      assert.equal(t.rows[0].height,27);
      assert.equal(t.rows[1].height,undefined);
      assert.match(xml,/<w:sdtContent>.*?<w:trHeight\b.*?<\/w:sdtContent>/su);
      return {height:t.rows[0].height};
    });
  await edit('cell-content',keys([410,411,413,420,429,432]),
    {cellBody:block.replace('<w:p>', '<w:p w14:paraId="6111ABCD">')+math+ranges[0]+e('tbl',props+grid+tr)+block},
    (s,t)=>{
      const p=first(t).blocks.find(b=>b.type==='paragraph');
      s.apply({kind:'word.setParagraph',paragraphId:p.id,runs:[{text:'Changed'}]});
    },(t,xml)=>{
      assert.equal(first(t).blocks[0].text,'Changed');
      assert.equal(first(t).blocks.at(-1).text,'Block');
      assert.equal(first(t).blocks.filter(b=>b.type==='table').length,1);
      assert.match(xml,/<m:oMath\b.*?<m:t>x<\/m:t>.*?<w:bookmarkStart\b.*?<w:bookmarkEnd\b/su);
      return {first:'Changed',last:'Block',nestedTables:1};
    });
  const ids=[...new Set(report.cases.flatMap(c=>c.id))].sort();
  for(const id of ids) {
    assert.ok(report.cases.some(c=>c.id.includes(id)&&c.valid),id+' positive');
    assert.ok(report.cases.some(c=>c.id.includes(id)&&!c.valid),id+' negative');
    assert.ok(report.edits.some(e=>e.ids.includes(id)),id+' targeted edit');
  }
  writeFileSync(join(output,'table-members-'+family+'.json'),JSON.stringify({...report,ids},null,2)+'\n');
  console.log(family,report.edits.length,'edits,',ids.length,'IDs');
}
for(const family of ['strict','transitional']) await run(family);
