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
// ISO/IEC 29500-1 §17.13.6.2. Endpoints are in source order. The range
// can skip cells between the two ends, including a field in the excluded cell.
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {select,xmlPart} from './docx-session-command.mjs';

const start=(id,name,extra='')=>`<w:bookmarkStart w:id="${id}" w:name="${name}"${extra}/>`;
const end=id=>`<w:bookmarkEnd w:id="${id}"/>`;
const run=text=>`<w:r><w:t>${text}</w:t></w:r>`;
const field=code=>`<w:fldSimple w:instr="${code}">${run('stale')}</w:fldSimple>`;
const tc=text=>`<w:tc><w:p>${text}</w:p></w:tc>`;
function sample(input) {
  const parts=unzipSync(input),main='word/document.xml';
  const text=[
    `<w:p>${run('ab')}${start(1,'Cross')}${run('ONE')}</w:p>`,
    `<w:p>${run('TWO')}${end(1)}${start(2,'Zero')}${end(2)}${run('Cross')}</w:p>`,
    `<w:p>${start(3,'Same')}${run('first')}${end(3)}${start(4,'Same')}${run('second')}${end(4)}</w:p>`,
    `<w:p>${end(5)}${start(5,'Wrong')}${run('invalid')}</w:p>`,
    '<w:tbl><w:tblPr/><w:tblGrid>'+ '<w:gridCol w:w="970"/>'.repeat(3) + '</w:tblGrid>',
    '<w:tr>'+start(6,'Meter',' w:colFirst="1" w:colLast="1"') + start(7,'Wide',' w:colFirst="3" w:colLast="1"')
      +start(8,'Half',' w:colFirst="1"')+tc(run('L1'))+tc(run('north'))+tc(field('REF Meter'))+'</w:tr>',
    '<w:tr>'+tc(run('L2'))+tc(run('south'))+tc(run('R2'))+end(8)+end(7)+end(6)+'</w:tr></w:tbl>',
    `<w:p>${field('REF Same')}</w:p><w:p>${field('REF Zero')}</w:p>`,
    `<w:p>${field('REF cRoSs')}</w:p><w:p>${field('PAGEREF Cross')}</w:p>`,
    `<w:p><w:hyperlink w:anchor="cRoss">${run('Cross')}</w:hyperlink></w:p>`,
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> RE</w:instrText></w:r>'
      +'<w:r><w:instrText>F Cross </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
      +run('stale')+'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
  ].join('');
  const original=strFromU8(parts[main]),section=original.lastIndexOf('<w:sectPr');
  assert.ok(section>0);
  parts[main]=strToU8(original.slice(0,original.indexOf('<w:body>')+8)+text+original.slice(section));
  return zipSync(parts);
}
function model(w) {
  const plain=w.blocks.filter(b=>b.type==='paragraph'),table=w.blocks.find(b=>b.type==='table');
  const byId=id=>w.bookmarks.find(b=>b.id===String(id));
  assert.equal(w.bookmarks.length,8);
  assert.deepEqual([byId(1).startParagraphId,byId(1).startOffset,byId(1).endParagraphId,byId(1).endOffset],
    [plain[0].id,2,plain[1].id,3]);
  assert.deepEqual([byId(2).startParagraphId,byId(2).startOffset,byId(2).endParagraphId,byId(2).endOffset],
    [plain[1].id,3,plain[1].id,3]);
  assert.equal(byId(3).shadowedBy,undefined);
  assert.equal(byId(4).shadowedBy,'3');
  assert.equal(byId(5).endParagraphId,undefined);
  assert.deepEqual(byId(6).columns,{tableId:table.id,first:1,last:1});
  assert.deepEqual([byId(6).startParagraphId,byId(6).endParagraphId],table.rows.map(row=>row.cells[1].blocks[0].id));
  assert.equal(byId(7).columnIssue,'out-of-range');
  assert.equal(byId(8).columnIssue,'incomplete');
  return {names:w.bookmarks.map(b=>b.name),links:plain[8].text,unchanged:plain[1].text,
    fields:w.fields.filter(f=>f.sourcePartPath==='word/document.xml').map(f=>[f.instruction.trim(),f.result])};
}
const shared={
  archive:true,
  async read({w,ui,query}) {
    const data=model(w);
    assert.deepEqual(model(ui),data);
    const items=(await query('bookmarks',{limit:40})).items;
    for(const [i,item] of items.entries()){
      const {item:b}=await query('bookmarks',{id:item.id});
      for(const k of ['name','startParagraphId','endParagraphId','startOffset','endOffset','shadowedBy','columns','columnIssue'])
        assert.deepEqual(b[k],w.bookmarks[i][k]);
    }
    assert.equal(items.length,8);
    const fields=(await query('fields',{limit:20})).items.filter(f=>f.sourcePartPath==='word/document.xml');
    assert.deepEqual(fields.map(f=>[f.instruction.trim(),f.result]),data.fields);
    return data;
  },
  full(ast,b){assert.deepEqual(model(ast.word),b)}
};
select('columnRef','D008','ranges',(s,w)=>{
  const ids=w.fields.filter(f=>f.instruction.trim().startsWith('REF ')).map(f=>f.id);
  const command={kind:'word.refreshFields',report:true,fieldIds:ids};
  return {...shared,command,invalid:[{...command,fieldIds:['missing']}],
    verify(a,b){
      const fields=b.value.fields;
      assert.deepEqual(fields.map(f=>f[1]),['north\nsouth','first','','ONE\nTWO','stale','ONE\nTWO']);
      assert.deepEqual(a.value.fields.map(f=>f[1]),fields.map(()=>'stale'));
      return b.value;
    },
    inspect(bytes){
      const xml=xmlPart(bytes,'word/document.xml');
      assert.match(xml,/w:colFirst="1" w:colLast="1"/u);assert.match(xml,/w:colFirst="3" w:colLast="1"/u);
      return {retained:true};
    }};
},sample);
select('rangeRename','D008','targets',()=>{
  const command={kind:'word.renameBookmark',bookmarkId:'1',name:'Renamed'};
  return {...shared,command,invalid:[{...command,name:'zERO'},{...command,name:'3invalid'},{...command,bookmarkId:'4'},{...command,bookmarkId:'5'}],
    verify(a,b){
      assert.deepEqual(b.value.names,['Renamed',...a.value.names.slice(1)]);
      assert.equal(b.value.links,'Cross');
      assert.equal(b.value.unchanged,'TWOCross');
      assert.deepEqual(b.value.fields.map(f=>f[0]),['REF Meter','REF Same','REF Zero','REF Renamed','PAGEREF Renamed','REF Renamed']);
      return b.value;
    },
    inspect(bytes) {
      const xml=xmlPart(bytes,'word/document.xml');
      assert.match(xml,/<w:hyperlink w:anchor="Renamed"><w:r><w:t>Cross<\/w:t>/u);
      return {link:'Renamed',ordinary:'Cross'};
    }};
},sample);
