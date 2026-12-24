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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {compatibilitySample,files} from './docx-table-compatibility.mjs';

import {installed} from './document-check.mjs';
const {compileDocxArchive}=await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const {readOoxmlArchive}=await installed('document/dist/opc/opc/package.js');

const bits=['firstRow','lastRow','firstColumn','lastColumn','oddVBand','evenVBand','oddHBand','evenHBand',
  'firstRowLastColumn','firstRowFirstColumn','lastRowLastColumn','lastRowFirstColumn'];
const flags=member=>bits.filter(key=>member.conditionalRegion?.flags[key]);
const rows=t=>t.rows.map(flags);
const cells=t=>t.rows.map(row=>row.cells.map(flags));
const table=s=>s.ast().word.blocks.find(b=>b.type==='table');
const main='word/document.xml';
const set=(s,look,styleId=table(s).styleId)=>({kind:'word.setTableProperties',tableId:table(s).id,properties:{styleId,look}});
const insert=s=>({kind:'word.insertTableRow',tableId:table(s).id,referenceRowId:table(s).rows[1].id,position:'after'});
const enabled=Object.freeze({firstRow:true,lastRow:true,firstColumn:true,lastColumn:true,horizontalBanding:true,verticalBanding:true});
const disabled=Object.fromEntries(Object.keys(enabled).map(key=>[key,false]));

// Derive an isolated style hierarchy on the actual newly inserted 4 x 4
// tables. These are input controls only. No writes to the edited output.
function seed(output,family,conditions,change=x=>x){
  const parts=unzipSync(readFileSync(join(output,'table-'+family+'.docx')));
  const strict=family==='strict',part=strict?'brief.xml':main;
  const style=strict?'base.xml':'word/styles.xml';
  if(strict){
    parts[style]=strToU8('<w:styles xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"></w:styles>');
    const rels='_rels/brief.xml.rels';
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
      '<Relationship Id="rStyles" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/styles" Target="base.xml"/></Relationships>'));
    const types='[Content_Types].xml';
    parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>',
      '<Override PartName="/base.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'));
  }
  parts[style]=strToU8(strFromU8(parts[style]).replace('</w:styles>',
    '<w:style w:type="table" w:styleId="BaseGrid"><w:name w:val="BaseGrid"/>'+
    '<w:tblPr><w:tblStyleRowBandSize w:val="2"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>'+conditions+'</w:style>'+
    '<w:style w:type="table" w:styleId="LocalGrid"><w:name w:val="LocalGrid"/><w:basedOn w:val="BaseGrid"/></w:style></w:styles>'));
  parts[part]=strToU8(change(strFromU8(parts[part])));
  return zipSync(parts);
}

export async function verifyTableSelectors({open,output,file,handbook,standard,conditions,digest}){
  const report=[];
  async function trial(s,label,command,check,part=main){
    const prev=s.ast(), original=s.save();
    const previous=(await s.validateSchema(undefined,part)).issues;
    s.apply(command);
    const next=s.ast();
    assert.notEqual(prev,next);
    check(table(s));
    s.undo();
    assert.equal(s.ast(),prev);
    assert.deepEqual(s.save(),original);
    s.redo();
    assert.equal(s.ast(),next);
    const bytes=s.save();
    const path=join(output,'selectors-'+label+'.docx');
    writeFileSync(path,bytes);
    const reopened=open('selectors.docx',readFileSync(path));
    check(table(reopened));
    const t=table(s);
    for(const doc of [s,reopened]){
      const batch=[];
      while(batch.length<t.rows.length){
        const {items}=doc.read({scope:'table',id:table(doc).id,offset:batch.length,limit:100,explainFormat:true}).word;
        assert.ok(items.length);
        batch.push(...items);
      }
      assert.deepEqual(batch.map(flags),rows(t));
      assert.deepEqual(batch.map(row=>row.cells.map(flags)),cells(t));
    }
    assert.deepEqual((await reopened.validateSchema(undefined,part)).issues,previous,label);
    const saved=unzipSync(bytes), old=unzipSync(original);
    assert.deepEqual(saved,unzipSync(compileDocxArchive(next,readOoxmlArchive(original))),label+' compiled from AST');
    assert.deepEqual(Object.keys(old).sort(),Object.keys(saved).sort());
    for(const path of Object.keys(old))if(path!==part)assert.deepEqual(saved[path],old[path],label+' '+path);
    const xml=strFromU8(saved[part]);
    const outside=value=>value.replace(/<w:tbl\b[\s\S]*?<\/w:tbl>/u,'');
    const prior=outside(strFromU8(old[part])), after=outside(xml);
    // The first edit assigns missing paragraph identities. Preserve all
    // existing identities and check all other source text byte for byte.
    const normalized=prior.includes('xmlns:mkid=')?after:
      after.replace(' mkid" xmlns:mkid="urn:mokrew:word-identifiers:2026"','"').replace(/ mkid:id="E[0-9A-F]{7}"/gu,'');
    assert.equal(normalized,prior,label);
    assert.doesNotMatch(xml.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/u)[0],/<w:shd\b/u);
    for(const match of xml.matchAll(/<w:cnfStyle\b[^>]*\/>/gu)){
      if(part==='brief.xml')assert.doesNotMatch(match[0],/w:val=/u);
      else if(bits.every(key=>match[0].includes('w:'+key+'='))){
        const mask=bits.map(key=>match[0].includes('w:'+key+'="1"')?'1':'0').join('');
        assert.ok(match[0].includes('w:val="'+mask+'"'),match[0]);
      }
    }
    report.push({label,command,before:digest(original),after:digest(bytes),rows:rows(t),cells:cells(t)});
    reopened.close();
    return xml;
  }

  const original=file(handbook);
  {
    const s=open(handbook,original);
    const painted=(t,total)=>{
      assert.equal(t.rows.length,total);
      for(const [i,row] of t.rows.entries()){
        assert.deepEqual(flags(row),i===0?['firstRow']:i%2?['oddHBand']:[]);
        assert.deepEqual(flags(row.cells[0]),['firstColumn']);
        for(const cell of row.cells)assert.equal(cell.shading?.fill,i%2?'#D3DFEE':undefined);
      }
    };
    await trial(s,'apply',set(s,standard),t=>painted(t,9));
    await trial(s,'after-two',insert(s),t=>painted(t,10));
    const t=table(s);
    await trial(s,'delete',{kind:'word.deleteTableRow',tableId:t.id,rowId:t.rows[2].id},t=>painted(t,9));
    await trial(s,'disable',set(s,disabled),t=>{
      assert.deepEqual(rows(t).flat(),[]);
      assert.deepEqual(cells(t).flat(2),[]);
    });
    s.close();
  }
  for(const family of ['transitional','strict']){
    const part=family==='strict'?'brief.xml':main;
    const s=open(handbook,seed(output,family,conditions));
    assert.deepEqual(rows(table(s)).flat(),[]);
    const colors=[['firstRow'],['oddHBand'],['oddHBand'],['lastRow','evenHBand']];
    await trial(s,family,set(s,enabled,'LocalGrid'),t=>{
      assert.deepEqual(rows(t),colors);
      const c=cells(t);
      assert.deepEqual(c[0],[['firstColumn','firstRowFirstColumn'],['oddVBand'],['evenVBand'],['lastColumn','oddVBand','firstRowLastColumn']]);
      assert.deepEqual(c[3],[['firstColumn','lastRowFirstColumn'],['oddVBand'],['evenVBand'],['lastColumn','oddVBand','lastRowLastColumn']]);
    },part);
    const t=table(s),cellIds=t.rows[0].cells.slice(2).map(c=>c.id);
    await trial(s,family+'-span',{kind:'word.mergeTableCells',tableId:t.id,cellIds,startCellId:cellIds[0],endCellId:cellIds[1]},t=>{
      assert.deepEqual(rows(t),colors);
      assert.equal(t.rows[0].cells.length,3);
      assert.deepEqual(cells(t)[0][2],['lastColumn','evenVBand','firstRowLastColumn']);
    },part);
    await trial(s,family+'-column',{kind:'word.insertTableColumn',tableId:table(s).id,referenceCellId:table(s).rows[1].cells[0].id,gridOffset:1},t=>{
      assert.deepEqual(cells(t)[1],[['firstColumn'],['oddVBand'],['evenVBand'],['oddVBand'],['lastColumn','evenVBand']]);
      assert.deepEqual(cells(t)[0].at(-1),['lastColumn','oddVBand','firstRowLastColumn']);
    },part);
    s.close();
  }
  // Complete, partial and conflicting declarations are distinct inputs.
  // Direct opt-outs remain authored even while the style enables that region.
  {
    const forced=['<w:cnfStyle w:firstRow="0"/>','<w:cnfStyle w:val="000000000000"/>',
      '<w:cnfStyle w:val="000000100000" w:oddHBand="0"/>','<w:cnfStyle w:evenHBand="0"/>'];
    const input=seed(output,'transitional',conditions,xml=>{
      let index=0;
      return xml.replace(/<w:tr\b[^>]*>/gu,tag=>index<4?tag+'<w:trPr>'+forced[index++]+'</w:trPr>':tag);
    });
    const s=open(handbook,input);
    const xml=await trial(s,'opt-out',set(s,enabled,'LocalGrid'),t=>{
      assert.deepEqual(rows(t),[[],[],[],[]]);
      assert.equal(t.rows[0].conditionalRegion.flags.firstRow,false);
      assert.equal(t.rows[2].conditionalRegion.flags.oddHBand,false);
    });
    for(const raw of forced)assert.ok(xml.includes(raw));
    s.close();
  }
  {
    const s=open(handbook,seed(output,'transitional',conditions,xml=>
      xml.replace(/<w:tr\b[^>]*>/u,tag=>tag+'<w:tblPrEx><w:tblLook w:noHBand="1" w:noVBand="1"/></w:tblPrEx>')));
    await trial(s,'exception',set(s,enabled,'LocalGrid'),t=>{
      assert.deepEqual(rows(t)[0],[]);
      assert.deepEqual(cells(t)[0].flat(),[]);
      assert.deepEqual(rows(t)[1],['oddHBand']);
    });
    s.close();
  }
  {
    // A real leading header pair can be styled as a single header region
    // or as header + first band. Neither action modifies the source styles.
    for(const on of [true,false]){
      const bytes=unzipSync(file(files[0]));
      bytes[main]=strToU8(compatibilitySample({headers:on?'1':'0'})(strFromU8(bytes[main]),bytes));
      for(const path of ['word/styles.xml','word/stylesWithEffects.xml'])
      bytes[path]=strToU8(strFromU8(bytes[path]).replace(
        /<w:style w:type="table" w:styleId="LedgerBand">[\s\S]*?<\/w:style>/u,style=>
          style.replace('<w:tblStylePr','<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr><w:tblStylePr')));
      const s=open(files[0],zipSync(bytes));
      await trial(s,'multi-'+on,set(s,standard),t=>{
        assert.deepEqual(rows(t).slice(0,3),[['firstRow'],...(on?[['firstRow'],['oddHBand']]:[['oddHBand'],['evenHBand']])]);
      });
      if(on){
        const t=table(s);
        await trial(s,'header-remove',{kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[1].id,properties:{repeatHeader:false}},
          t=>assert.deepEqual(rows(t).slice(0,3),[['firstRow'],['oddHBand'],['evenHBand']]));
      }
      s.close();
    }
  }
  {
    const s=open(handbook,original);
    s.apply({kind:'word.setTrackChanges',enabled:true});
    const bytes=s.save(), t=table(s);
    await trial(s,'tracked',{revisionAuthor:'Reviewer',revisionDate:'2026-10-18T10:00:00Z',kind:'word.setTableProperties',tableId:t.id,properties:{look:{...standard,lastRow:true}}},current=>{
      assert.deepEqual(rows(current),rows(t));
      assert.deepEqual(cells(current),cells(t));
    });
    assert.doesNotMatch(strFromU8(unzipSync(bytes)[main]),/<w:cnfStyle\b/u);
    s.close();
  }
  {
    const parts=unzipSync(original);
    const settings='word/settings.xml';
    parts[settings]=strToU8(strFromU8(parts[settings]).replace(/<w:settings\b[^>]*>/u,
      tag=>tag+'<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'));
    const input=zipSync(parts),s=open(handbook,input),prev=s.ast();
    assert.equal(prev.word.settings.documentProtection.enforcement,true);
    assert.throws(()=>s.apply(insert(s)),/protect|read.?only|保护|只读/iu);
    assert.equal(s.ast(),prev);
    assert.deepEqual(Buffer.from(s.save()),Buffer.from(input));
    report.push({label:'protected',before:digest(input),after:digest(s.save())});
    s.close();
  }
  {
    // Existing row and paragraph selectors must track their own position,
    // including the transition between a zero paragraph mask and oddHBand.
    const parts=unzipSync(original);
    let n=0;
    parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:tr>[\s\S]*?<\/w:tr>/gu,row=>{
      const mask=++n===1?'100000000000':n%2?'000000000000':'000000100000';
      const marker='<w:cnfStyle w:val="'+mask+'"/>';
      if(mask.includes('1'))row=row.replace('<w:trPr>','<w:trPr>'+marker);
      let cell=0;
      return row.replace(/<w:tc>[\s\S]*?<\/w:tc>/gu,c=>++cell===1?
        c.replace('<w:tcPr>','<w:tcPr><w:cnfStyle w:val="001000000000"/>'):
        c.replace('<w:p/>','<w:p></w:p>').replace('<w:p>','<w:p><w:pPr>'+marker+'</w:pPr>'));
    }));
    assert.equal(n,9);
    const s=open(handbook,zipSync(parts));
    const xml=await trial(s,'prior',insert(s),t=>assert.deepEqual(rows(t),
      [['firstRow'],['oddHBand'],[],['oddHBand'],[],['oddHBand'],[],['oddHBand'],[],['oddHBand']]));
    for(const [i,row] of xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/gu).entries()){
      const masks=[...row.matchAll(/<w:pPr><w:cnfStyle w:val="([01]+)"/gu)].map(m=>m[1]);
      if(i===2)assert.deepEqual(masks,[]);
      else assert.deepEqual(masks,Array(i===5?2:3).fill(i===0?'100000000000':i%2?'000000100000':'000000000000'));
    }
    s.close();
  }
  // UI-B081/083/085 transition: Medium Grid 2 uses theme font refs in
  // the first row. Structural selector projection must not resolve them.
  {
    const s=open(handbook,original);
    const apply=(style,look)=>set(s,{...disabled,...look},style+'-Accent1');
    s.apply(apply('MediumShading2',{firstColumn:true}));
    s.apply(apply('MediumGrid3',{verticalBanding:true}));
    s.apply({kind:'word.insertTableColumn',tableId:table(s).id,referenceCellId:table(s).rows[8].cells[1].id,gridOffset:0});
    const reopened=open(handbook,s.save());
    s.close();
    const verify=(t,column)=>{
      assert.equal(t.rows[8].cells.length,column+1);
      assert.equal(t.rows[0].cells[column].shading.fill,'#EDF2F8');
      assert.equal(t.rows[8].cells[column].shading.fill,'#DBE5F1');
      assert.deepEqual(flags(t.rows[8].cells[column]),['lastColumn']);
      assert.ok(!flags(t.rows[8].cells[column-1]).includes('lastColumn'));
    };
    await trial(reopened,'theme-columns',set(reopened,{...disabled,firstRow:true,lastColumn:true},'MediumGrid2-Accent1'),t=>verify(t,4));
    await trial(reopened,'theme-add-last',{kind:'word.insertTableColumn',tableId:table(reopened).id,
      referenceCellId:table(reopened).rows[8].cells[4].id,gridOffset:1},t=>verify(t,5));
    reopened.close();
  }
  assert.deepEqual(file(handbook),original);
  return report;
}
