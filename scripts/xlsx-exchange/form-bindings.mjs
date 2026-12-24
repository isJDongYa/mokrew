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
import { documentCheck, installed } from '../document-check.mjs';
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxReference } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {formCheckboxFixture} from '../check-xlsx-form-controls.mjs';

const {fixtures,output}=documentCheck('xlsx','form-bindings');
const {inspectOoxmlRelationshipGraph}=await installed('document/dist/opc/ooxml/relationships.js');
const {sheetDrawingBox,sheetDrawingHit,sheetAxes}=await installed('document/dist/sheet-layout.js');
const fixture=join(fixtures,formCheckboxFixture);
const sample=readFileSync(fixture), sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const evidence={fixture:formCheckboxFixture,sha256:sha(sample),rounds:[],hits:[]};
after(()=>{writeFileSync(join(output,'report.json'),JSON.stringify(evidence,null,2)+'\n')});
const sheet='workbook:sheet:1',second='workbook:sheet:2',page='xl/worksheets/sheet1.xml';
const controlPart='xl/ctrlProps/ctrlProp.xml',features='xl/featurePropertyBag/featurePropertyBag.xml';
const model=(book,s=sheet)=>book.ast().worksheets.get(s);
const drawings=(book,s)=>model(book,s).drawings;
const control=(book,id)=>drawings(book).find(item=>item.control?.id===id).control;
const cell=(book,ref,s)=>model(book,s).cells.find(item=>item.reference===ref);
const agent=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId:sheet,...selector}}).xlsx.items;
const current=book=>agent(book,{scope:'range',range:'A1:A4'}).map(c=>c.cellControl?.checked);
const apply=(book,name,edit={})=>book.apply({kind:'sheet.'+name,sheetId:sheet,...edit});
const check=(book,name='Approve',cell='D2')=>{
  apply(book,'addFormCheckbox',{cell,name});
  return drawings(book).find(d=>d.control?.name===name).control.id;
};
const type=(book,cell,value,sheetId=sheet)=>apply(book,'setTypedCell',{sheetId,cell,content:{kind:typeof value,value}});
const zip=parts=>Buffer.from(zipSync(parts));
const text=(parts,name)=>strFromU8(parts[name]);
const legacy=parts=>Object.keys(parts).find(name=>name.endsWith('.vml'));
const fresh=(bytes=sample,preview=false)=>open('controls.xlsx',bytes,{preview});
const protect=(book,sheetId)=>apply(book,'setProtection',{sheetId,protection:{sheet:true,objects:true}});
const mutate=(parts,path,from,to)=>{
  const before=text(parts,path),after=before.replace(from,to);
  assert.notEqual(before,after);
  parts[path]=strToU8(after);
};

function round(book,name,inspect) {
  for(const mode of ['incremental','full']){
    const {bytes,report}=book.compile({mode});
    if(mode==='incremental') assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    assert.deepEqual(inspectOoxmlRelationshipGraph(new Map(Object.entries(parts))).issues,[]);
    const copy=fresh(bytes,true);
    try{
      assert.deepEqual(copy.ast().parseDiagnostics,[]);
      inspect(copy,parts);
      evidence.rounds.push({name,mode});
    } finally {copy.close()}
  }
}

test('a stale checked property cannot make agent, worksheet and workbench disagree on a linked boolean',()=>{
  const seed=fresh(),id=check(seed);
  apply(seed,'setFormControlLink',{controlId:id,linkedCell:'F21'});
  type(seed,'F21',true);
  const parts=unzipSync(seed.compile({mode:'full'}).bytes);
  seed.close();
  mutate(parts,page,'<x:c r="F21" t="b"><x:v>1</x:v>', '<x:c r="F21" t="b"><x:v>0</x:v>');
  const bytes=zip(parts),book=fresh(bytes,true),authored=control(book,id).propertyPartPath;
  const verify=(b,expected)=>{
    const ast=control(b,id);
    const view=b.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings.find(d=>d.control?.id===id);
    assert.equal(ast.checked,expected);
    assert.equal(agent(b,{scope:'objects'}).find(d=>d.control?.id===id).control.checked,expected);
    assert.equal(view.control.checked,expected);
    assert.equal(cell(b,'F21').content.value,expected);
  };
  verify(book,false);
  assert.equal(control(book,id).sourceState.checked,true);
  assert.equal(sha(book.compile({mode:'incremental'}).bytes),sha(bytes));
  type(book,'H28',17);
  round(book,'stale-unrelated',(copy,archive)=>{
    verify(copy,false);
    assert.equal(text(archive,authored),text(parts,authored));
    assert.equal(text(archive,legacy(archive)),text(parts,legacy(parts)));
  });
  apply(book,'setFormCheckboxState',{controlId:id,checked:true});
  verify(book,true);
  assert.ok(book.undo());verify(book,false);
  assert.ok(book.redo());verify(book,true);
  type(book,'F21',false);
  round(book,'stale-refresh',(copy,archive)=>{
    verify(copy,false);
    assert.equal(control(copy,id).sourceState,undefined);
    assert.ok(!text(archive,authored).includes('checked="Checked"'));
    assert.ok(text(archive,legacy(archive)).includes('<x:Checked>0</x:Checked>'));
  });
  book.close();
});

test('the live linked position of a spinner and a list is available without modifying the saved cache',()=>{
  const seed=fresh();
  const cases=[['spin','D4','J21',6,8],['combo','D9','H21',2,3]];
  for (const [kind,cellRef,link,old] of cases){
    apply(seed,'addFormControl',{controlType:kind,cell:cellRef,name:'Option '+kind});
    const controlId=drawings(seed).at(-1).control.id;
    const spec=kind==='combo'?{items:['One','Two','Three']}:{min:2,max:14,step:2};
    apply(seed,'setFormControlProperties',{controlId,...spec,value:old});
    apply(seed,'setFormControlLink',{controlId,linkedCell:link});
  }
  const parts=unzipSync(seed.compile({mode:'full'}).bytes);
  for(const [,,link,old,next] of cases) {
    const start='<x:c r="'+link+'"><x:v>';
    mutate(parts,page,start+old+'</x:v>',start+next+'</x:v>');
  }
  seed.close();
  const bytes=zip(parts),book=fresh(bytes,true);
  const values=list=>list.filter(d=>d.control).map(d=>d.control.value);
  assert.deepEqual(values(drawings(book)),[8,3]);
  assert.deepEqual(values(agent(book,{scope:'objects'})),[8,3]);
  assert.deepEqual(values(book.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings),[8,3]);
  assert.equal(sha(book.compile({mode:'incremental'}).bytes),sha(bytes));
  type(book,'J21',12);
  round(book,'live-position',copy=>assert.deepEqual(values(drawings(copy)),[12,3]));
  book.close();
});

test('cell shifts relocate only controls inside the edited band, through both compilers and history',()=>{
  const book=fresh(),a=check(book),b=check(book,'Unaffected','D6');
  for(const [controlId,link] of [[a,'F20'],[b,'H20']]){
    apply(book,'setFormControlLink',{controlId,linkedCell:link});
    type(book,link,true);
  }
  const verify=(b1,ref)=>{
    assert.deepEqual([a,b].map(id=>control(b1,id).linkedCell),[ref,'$H$20']);
    assert.deepEqual([a,b].map(id=>control(b1,id).checked),[true,true]);
    assert.equal(cell(b1,ref.replaceAll('$','')).content.value,true);
  };
  apply(book,'insertCells',{range:'F19',direction:'down'});
  verify(book,'$F$21');
  assert.ok(book.undo());verify(book,'$F$20');
  assert.ok(book.redo());verify(book,'$F$21');
  apply(book,'insertCells',{range:'E21',direction:'right'});
  round(book,'partial-insert',(copy,parts)=>{
    verify(copy,'$G$21');
    assert.ok(text(parts,legacy(parts)).includes('<x:FmlaLink>$G$21</x:FmlaLink>'));
  });
  apply(book,'deleteCells',{range:'E21',direction:'left'});
  verify(book,'$F$21');
  apply(book,'deleteCells',{range:'F19',direction:'up'});
  round(book,'partial-delete',copy=>verify(copy,'$F$20'));
  book.close();
});

test('a partial shift cannot split a control list source across columns',()=>{
  const book=fresh();
  apply(book,'setRange',{sheet:second,sheetId:second,startCell:'H2',values:[['Elm'],['Oak'],['Pine']]});
  apply(book,'addFormControl',{controlType:'combo',name:'Rows',cell:'E4'});
  const controlId=drawings(book).at(-1).control.id;
  apply(book,'setFormControlProperties',{controlId,inputRange:"'Survey return'!H2:H4",value:2});
  const before=sha(book.compile({mode:'incremental'}).bytes);
  assert.throws(()=>apply(book,'insertCells',{sheetId:second,range:'G3',direction:'right'}),/控件引用/);
  assert.equal(sha(book.compile({mode:'incremental'}).bytes),before);
  apply(book,'insertCells',{sheetId:second,range:'G2:G4',direction:'right'});
  round(book,'partial-source',copy=>{
    assert.equal(control(copy,controlId).inputRange,"'Survey return'!$I$2:$I$4");
    assert.deepEqual(control(copy,controlId).items,['Elm','Oak','Pine']);
  });
  book.close();
});

test('whole-column edits move the drawing, control host and fallback by the same column count',()=>{
  const book=fresh(),id=check(book,'Traveller','G11');
  apply(book,'setFormControlLink',{controlId:id,linkedCell:'H20'});
  const shape=b=>drawings(b).find(d=>d.control?.id===id);
  const first=shape(book);
  const verify=(copy,shift)=>{
    const d=shape(copy);
    assert.equal(d.hidden,first.hidden);
    assert.equal(d.control.linkedCell,shift?'$I$20':'$H$20');
    for (const end of ['from','to']) {
      assert.equal(d.anchor[end].column,first.anchor[end].column+shift);
      assert.equal(d.control.anchor[end].column,d.anchor[end].column-1);
      assert.equal(d.control.anchor[end].columnOffset,d.anchorSource[end].columnOffsetEmu);
      assert.equal(d.control.anchor[end].rowOffset,d.anchorSource[end].rowOffsetEmu);
    }
  };
  apply(book,'insertColumns',{beforeColumn:5,count:1});
  verify(book,1);
  assert.ok(book.undo());verify(book,0);
  assert.ok(book.redo());verify(book,1);
  round(book,'control-follow-insert',(copy,parts)=>{
    verify(copy,1);
    const raw=text(parts,legacy(parts)).split('_x0000_s'+id+'"').at(-1);
    const anchor=raw.match(/<x:Anchor>([^<]+)<\/x:Anchor>/u)[1].split(',').map(Number);
    assert.equal(anchor[0],first.anchor.from.column);
    assert.equal(anchor[4],first.anchor.to.column);
  });
  apply(book,'deleteColumns',{startColumn:5,count:1});
  round(book,'control-follow-delete',copy=>verify(copy,0));
  book.close();
});

test('row insertion follows the linked cell in the model, the worksheet, the property and the fallback',()=>{
  const book=fresh(),id=check(book);
  apply(book,'setFormControlLink',{controlId:id,linkedCell:'F20'});
  type(book,'F20',true);
  const binding=(b,ref)=>{
    assert.equal(control(b,id).linkedCell,ref);
    assert.equal(control(b,id).checked,true);
    assert.equal(agent(b,{scope:'objects'}).find(d=>d.control?.id===id).control.linkedCell,ref);
    assert.equal(cell(b,ref.replaceAll('$','')).content.value,true);
  };
  apply(book,'insertRows',{beforeRow:19,count:1});
  binding(book,'$F$21');
  assert.ok(book.undo());binding(book,'$F$20');
  assert.ok(book.redo());binding(book,'$F$21');
  round(book,'form-insert-row',(copy,parts)=>{
    binding(copy,'$F$21');
    assert.ok(text(parts,page).includes('linkedCell="$F$21"'));
    assert.ok(text(parts,control(copy,id).propertyPartPath).includes('fmlaLink="$F$21"'));
    assert.ok(text(parts,legacy(parts)).includes('<x:FmlaLink>$F$21</x:FmlaLink>'));
    type(copy,'F20',false);binding(copy,'$F$21');
    type(copy,'F21',false);assert.equal(control(copy,id).checked,false);
  });
  book.close();
});

test('a foreign sheet column edit moves a qualified list and checkbox while the local return cell stays put',()=>{
  const book=fresh(),flag=check(book);
  apply(book,'setFormControlLink',{controlId:flag,linkedCell:"'Survey return'!B4"});
  apply(book,'setRange',{sheet:second,sheetId:second,startCell:'H2',values:[['Elm'],['Pine']]});
  apply(book,'addFormControl',{name:'Species',controlType:'combo',cell:'C9'});
  const id=drawings(book).at(-1).control.id;
  apply(book,'setFormControlProperties',{controlId:id,inputRange:"'Survey return'!H2:H3",value:2});
  apply(book,'setFormControlLink',{controlId:id,linkedCell:'G17'});
  apply(book,'insertColumns',{sheetId:second,beforeColumn:2,count:2});
  round(book,'foreign-column',(copy,parts)=>{
    assert.equal(control(copy,flag).linkedCell,"'Survey return'!$D$4");
    assert.equal(control(copy,id).inputRange,"'Survey return'!$J$2:$J$3");
    assert.equal(control(copy,id).linkedCell,'$G$17');
    assert.deepEqual(control(copy,id).items,['Elm','Pine']);
    assert.ok(text(parts,legacy(parts)).includes('!$J$2:$J$3'));
    apply(copy,'setRange',{sheet:second,sheetId:second,startCell:'J3',values:[['Oak']]});
    assert.deepEqual(control(copy,id).items,['Elm','Oak']);
  });
  book.apply({kind:'workbook.renameSheet',sheetId:second,name:"Seller's list"});
  round(book,'foreign-title',(copy,parts)=>{
    assert.equal(control(copy,flag).linkedCell,"'Seller''s list'!$D$4");
    assert.equal(control(copy,id).inputRange,"'Seller''s list'!$J$2:$J$3");
    assert.deepEqual(control(copy,id).items,['Elm','Pine']);
    assert.equal(control(copy,id).linkedCell,'$G$17');
  });
  book.close();
});

test('removing the only return cell cannot redirect the control to a neighbour',()=>{
  const book=fresh(),id=check(book);
  apply(book,'setFormControlLink',{controlId:id,linkedCell:'F20'});
  type(book,'F20',true);type(book,'F21',false);
  assert.throws(()=>apply(book,'deleteRows',{startRow:20,count:1}),/控件引用/);
  assert.equal(control(book,id).linkedCell,'$F$20');
  assert.equal(cell(book,'F20').content.value,true);
  assert.equal(cell(book,'F21').content.value,false);
  apply(book,'deleteRows',{startRow:18,count:1});
  assert.equal(control(book,id).linkedCell,'$F$19');
  assert.equal(control(book,id).checked,true);
  book.close();
});

test('a conflicting fallback blocks only a change that would move its bound cell',()=>{
  const seed=fresh(),id=check(seed);
  apply(seed,'setFormControlLink',{controlId:id,linkedCell:'F20'});
  const parts=unzipSync(seed.compile({mode:'full'}).bytes);
  seed.close();
  mutate(parts,legacy(parts),'<x:FmlaLink>$F$20</x:FmlaLink>','<x:FmlaLink>$G$20</x:FmlaLink>');
  const book=fresh(zip(parts));
  apply(book,'insertRows',{beforeRow:25,count:1});
  const before=sha(book.compile({mode:'full'}).bytes);
  assert.throws(()=>apply(book,'insertRows',{beforeRow:18,count:1}),/绑定来源不一致/);
  assert.equal(sha(book.compile({mode:'full'}).bytes),before);
  assert.equal(control(book,id).linkedCell,'$F$20');
  book.close();
});

test('C-108 two floating checkboxes follow one linked cell with preview disabled and keep the dependent formula',()=>{
  const book=fresh(),one=check(book),two=check(book,'Second','D5');
  for (const controlId of [one,two]) apply(book,'setFormControlLink',{controlId,linkedCell:"'Survey return'!B4"});
  type(book,'B4',true,second);
  assert.deepEqual([control(book,one).checked,control(book,two).checked],[true,true]);
  apply(book,'setFormCheckboxState',{controlId:one,checked:false});
  assert.deepEqual([control(book,two).checked,cell(book,'B4',second).content.value],[false,false]);
  apply(book,'setRange',{sheet:second,sheetId:second,startCell:'B4',values:[[true]]});
  round(book,'cross-sheet-checkboxes',(copy,parts)=>{
    assert.equal(cell(copy,'B4',second).content.value,true);
    assert.equal(cell(copy,'C4',second).content.value,'Accepted');
    assert.deepEqual(agent(copy,{scope:'objects'}).filter(d=>d.control).map(d=>d.control.checked),[true,true]);
    assert.equal(text(parts,legacy(parts)).match(/<x:Checked>1<\/x:Checked>/gu)?.length,2);
    assert.equal(model(copy).comments.length,1);
  });
  book.close();
});

test('C-108 unbinding removes the three links without clearing the previous cell or the disabled state',()=>{
  const book=fresh(),controlId=check(book);
  apply(book,'setFormControlLink',{controlId,linkedCell:'H19'});
  apply(book,'setFormControlProperties',{controlId,disabled:true});
  apply(book,'setFormControlProperties',{controlId,name:'A & B'});
  assert.throws(()=>apply(book,'setFormCheckboxState',{controlId,checked:true}));
  apply(book,'setFormControlLink',{controlId,linkedCell:''});
  assert.equal(cell(book,'H19').content.value,false);
  type(book,'H19',true);
  round(book,'unlink',(copy,parts)=>{
    const drawing=drawings(copy)[0];
    assert.deepEqual([drawing.name,drawing.tree.text,drawing.control.name],['A & B','A & B','A & B']);
    assert.deepEqual([drawing.control.disabled,drawing.control.checked,drawing.control.linkedCell],[true,false,undefined]);
    assert.doesNotMatch(text(parts,page)+text(parts,controlPart)+text(parts,legacy(parts)),/fmlaLink|linkedCell|FmlaLink/u);
    assert.match(text(parts,legacy(parts)),/A &amp; B/u);
  });
  book.close();
});

test('C-108 only synchronized control names change their VML display id, preserving unrelated text and IDs',()=>{
  const source=blank('captions.xlsx');
  const names=['Delta','Base','Review','Site'];
  for(const [i,controlType] of ['group','group','checkbox','combo'].entries())
    apply(source,'addFormControl',{cell:['D3','K3','D9','D19'][i],name:names[i],controlType});
  const ids=drawings(source).map(o=>o.control.id);
  const parts=unzipSync(source.serialize()),vml=legacy(parts),path='xl/drawings/drawing1.xml';
  source.close();
  // Distinct stable spids. The third host has an independent local identifier.
  for(const [i,alias] of ['Delta','Base','Host 52','Site'].entries())
    mutate(parts,vml,'id="_x0000_s'+ids[i]+'"','id="'+alias+'" o:spid="_x0000_s'+ids[i]+'"');
  mutate(parts,vml,'<div>Delta</div>','<div><font face="Arial"><b>De</b><span>lta</span></font><z:meta xmlns:z="urn:extra">keep</z:meta></div>');
  mutate(parts,path,'<a:t>Delta</a:t>','<a:t>De</a:t></a:r><a:r><a:rPr b="1"/><a:t>lta</a:t>');
  mutate(parts,path,'</xdr:spPr>','<a:extLst><a:ext uri="urn:extra"><z:meta xmlns:z="urn:extra"><a:t>keep</a:t></z:meta></a:ext></a:extLst></xdr:spPr>');
  const book=fresh(zip(parts));
  const rename=(i,name)=>apply(book,'setFormControlProperties',{controlId:ids[i],name});
  for(const conflict of ['Base','base','Host 52','_x0000_s'+ids[1]]) {
    const original=book.serialize();
    assert.throws(()=>rename(0,conflict),/图形标识冲突/u);
    assert.deepEqual(book.serialize(),original);
  }
  rename(0,'North');
  assert.ok(book.undo());assert.equal(control(book,ids[0]).name,'Delta');
  assert.ok(book.redo());assert.equal(control(book,ids[0]).name,'North');
  rename(2,'Approved');rename(3,'Read status');
  round(book,'host-names',(copy,after)=>{
    assert.deepEqual(drawings(copy).map(d=>d.control.name),['North','Base','Approved','Read status']);
    const legacyText=text(after,vml),drawing=text(after,path);
    for(const [i,alias] of ['North','Base','Host 52','Read status'].entries())
      assert.ok(legacyText.includes('id="'+alias+'" o:spid="_x0000_s'+ids[i]+'"'));
    assert.match(legacyText,/<font face="Arial"><b>No<\/b><span>rth<\/span><\/font>/u);
    assert.match(legacyText,/<z:meta[^>]*>keep<\/z:meta>/u);
    assert.match(legacyText,/<div>Approved<\/div>/u);
    assert.match(drawing,/<a:t>No<\/a:t><\/a:r><a:r><a:rPr b="1"\/><a:t>rth<\/a:t>/u);
    assert.match(drawing,/<z:meta[^>]*><a:t>keep<\/a:t><\/z:meta>/u);
    assert.doesNotMatch(drawing,/<a:t>Read status<\/a:t>/u);
  });
  book.close();
});

test('C-108 selector names stay accessible without covering choices or arrows',()=>{
  const book=blank('selectors.xlsx');
  const kinds=['list','combo','scroll','spin'];
  const items=['One & two','Same','Same','Two words'];
  for(const [i,name] of kinds.entries()) {
    apply(book,'addFormControl',{controlType:name,name,cell:'D'+(2+i*5)});
  }
  round(book,'selector-defaults',(copy,parts)=>{
    const vml=text(parts,legacy(parts));
    assert.equal(vml.match(/<x:ListItem>1<\/x:ListItem><x:ListItem>2<\/x:ListItem>/gu)?.length,2);
    assert.match(vml,/<x:DropLines>8<\/x:DropLines>/u);
    assert.doesNotMatch(vml,/<v:textbox/u);
    assert.doesNotMatch(text(parts,'xl/drawings/drawing1.xml'),/<xdr:txBody/u);
  });
  for(const [i,name] of kinds.entries()) {
    const controlId=drawings(book)[i].control.id;
    apply(book,'setFormControlProperties',{controlId,name:'Select '+name,...(i<2?{items,value:3}:{})});
    assert.ok(book.undo());assert.equal(control(book,controlId).name,name);
    assert.ok(book.redo());assert.equal(control(book,controlId).name,'Select '+name);
  }
  round(book,'selector-names',(copy,parts)=>{
    const vml=text(parts,legacy(parts));
    assert.doesNotMatch(vml,/<v:textbox/u);
    assert.doesNotMatch(text(parts,'xl/drawings/drawing1.xml'),/<xdr:txBody/u);
    assert.deepEqual(drawings(copy).map(d=>[d.name,d.control.name]),kinds.map(name=>['Select '+name,'Select '+name]));
    assert.deepEqual(drawings(copy).slice(0,2).map(d=>[d.control.value,d.control.items]),[[3,items],[3,items]]);
    const encoded=['One &amp; two','Same','Same','Two words'];
    assert.deepEqual([...vml.matchAll(/<x:ListItem>(.*?)<\/x:ListItem>/gu)].map(m=>m[1]),[...encoded,...encoded]);
  });
  book.close();
});

test('C-108 enabling removes both disabled markers and keeps the checkbox caption',()=>{
  const book=fresh(),controlId=check(book);
  apply(book,'setFormControlProperties',{controlId,disabled:true});
  const flag=(copy,parts,off)=>{
    assert.equal(control(copy,controlId).disabled,off);
    const xml=text(parts,page),vml=text(parts,legacy(parts));
    assert.match(vml,/Approve/u);
    if(off){
      assert.match(xml,/disabled="1"/u);assert.match(vml,/<x:Disabled>True<\/x:Disabled>/u);
      assert.throws(()=>apply(copy,'setFormCheckboxState',{controlId,checked:true}));
    }else{
      assert.doesNotMatch(xml,/\bdisabled=/u);assert.doesNotMatch(vml,/<x:Disabled/u);
      apply(copy,'setFormCheckboxState',{controlId,checked:true});assert.equal(control(copy,controlId).checked,true);
    }
  };
  apply(book,'setFormControlProperties',{controlId,disabled:false});
  assert.ok(book.undo());round(book,'disable',(copy,parts)=>flag(copy,parts,true));
  assert.ok(book.redo());round(book,'enable',(copy,parts)=>flag(copy,parts,false));
  book.close();
});

test('C-108 list and combo track row and column input ranges, selected positions and manual items',()=>{
  const book=fresh();
  apply(book,'setRange',{sheet:second,sheetId:second,startCell:'H2',values:[['red','green'],['blue','yellow']]});
  for(const [name,range,items] of [['list','H2:H3',['red','blue']],['combo','H2:I2',['red','green']]]) {
    apply(book,'addFormControl',{name,controlType:name,cell:name==='list'?'E5':'B8'});
    const controlId=drawings(book).at(-1).control.id;
    for(const bad of ["'[external.xlsx]test'!B4","'Survey return'!A1:Z2",'A1:A257'])
      assert.throws(()=>apply(book,'setFormControlProperties',{controlId,inputRange:bad}));
    apply(book,'setFormControlProperties',{controlId,inputRange:"'Survey return'!"+range,value:2});
    assert.deepEqual(control(book,controlId).items,items);
    apply(book,'setFormControlLink',{controlId,linkedCell:name==='list'?'G15':'G16'});
  }
  apply(book,'setRange',{sheet:second,sheetId:second,startCell:'H2',values:[['pink']]});
  type(book,'G15',1);
  assert.equal(control(book,drawings(book)[0].control.id).value,1);
  apply(book,'setFormControlValue',{controlId:drawings(book)[1].control.id,value:1});
  assert.equal(cell(book,'G16').content.value,1);
  round(book,'list-input',(copy,parts)=>{
    const controls=drawings(copy).map(d=>d.control);
    assert.deepEqual(controls.map(c=>[c.inputRange,c.value,c.items]),[
      ["'Survey return'!$H$2:$H$3",1,['pink','blue']],["'Survey return'!$H$2:$I$2",1,['pink','green']]]);
    assert.match(text(parts,legacy(parts)),/FmlaRange/u);
    assert.match(text(parts,page),/listFillRange/u);
    assert.match(text(parts,controlPart),/fmlaRange/u);
  });
  const controlId=drawings(book)[0].control.id;
  apply(book,'setFormControlProperties',{controlId,items:['A','B']});
  const checkSource=(copy,parts,inline)=>{
    assert.equal(control(copy,controlId).inputRange,inline?undefined:"'Survey return'!$H$2:$H$3");
    const xml=text(parts,legacy(parts));
    assert.equal(xml.match(/<x:FmlaRange>/gu)?.length,inline?1:2);
    assert.deepEqual([...xml.matchAll(/<x:ListItem>(.*?)<\/x:ListItem>/gu)].map(m=>m[1]),inline?['A','B']:[]);
  };
  assert.ok(book.undo());round(book,'list-range-restored',(copy,parts)=>checkSource(copy,parts,false));
  assert.ok(book.redo());round(book,'list-manual',(copy,parts)=>checkSource(copy,parts,true));
  apply(book,'setFormControlProperties',{controlId,inputRange:"'Survey return'!H2:H3"});
  round(book,'list-range-again',(copy,parts)=>checkSource(copy,parts,false));
  book.close();
});

test('a new scrollbar has one orientation in the AST, properties and legacy drawing after a linked edit',()=>{
  for (const [name,size,horizontal] of [
    ['default',null,true],['landscape',[240,20],true],['portrait',[20,240],false],
  ]) {
    const book=blank('track-'+name+'.xlsx');
    const anchor=size?{kind:'oneCell',from:{column:4,row:3},width:size[0],height:size[1]}:undefined;
    apply(book,'addFormControl',{name,controlType:'scroll',cell:'D3',...(anchor?{anchor}:{})});
    const id=drawings(book)[0].control.id;
    assert.equal(control(book,id).horizontal,horizontal);
    apply(book,'setFormControlProperties',{controlId:id,min:2,max:14,step:2,value:6});
    apply(book,'setFormControlLink',{controlId:id,linkedCell:'B16'});
    apply(book,'setFormControlValue',{controlId:id,value:8});
    round(book,'track-'+name,(copy,parts)=>{
      const c=control(copy,id);
      assert.deepEqual([c.kind,c.horizontal,c.value,c.step],['scroll',horizontal,8,2]);
      assert.equal(cell(copy,'B16').content.value,8);
      assert.equal(text(parts,controlPart).includes(' horiz="1"'),horizontal);
      assert.equal(text(parts,legacy(parts)).includes('<x:Horiz'),horizontal);
    });
    book.close();
  }
});

test('a new list retains its visible rows and scrollbar across choice edits and duplicate entries',()=>{
  const book=blank('list-host.xlsx');
  apply(book,'addFormControl',{name:'Sites',controlType:'list',cell:'D3'});
  const id=drawings(book)[0].control.id;
  const items=['Green','West','North','South','East','West','Canal','Hill'];
  apply(book,'setFormControlProperties',{controlId:id,items,value:2});
  apply(book,'setFormControlLink',{controlId:id,linkedCell:'B16'});
  apply(book,'setFormControlValue',{controlId:id,value:6});
  round(book,'list-host',(copy,parts)=>{
    const c=control(copy,id);
    assert.deepEqual([c.options.page,c.options.dx,c.value,c.items],[4,14,6,items]);
    assert.equal(cell(copy,'B16').content.value,6);
    const host=text(parts,legacy(parts));
    assert.equal(c.options.max,4);
    assert.match(host,/<x:Max>4<\/x:Max>/u);
    assert.equal(host.match(/<x:Inc>1<\/x:Inc>/gu)?.length,1);
    assert.match(host,/<x:Page>4<\/x:Page>/u);
    assert.match(host,/<x:Dx>14<\/x:Dx>/u);
    assert.equal(host.match(/<x:ListItem>West<\/x:ListItem>/gu).length,2);
  });
  book.close();
});

test('list scroll limits follow the input size without confusing selection with the saved top row',()=>{
  const seed=blank('viewport.xlsx');
  apply(seed,'addFormControl',{name:'North',controlType:'list',cell:'D3'});
  const controlId=drawings(seed)[0].control.id;
  const items=['one','same','three','four','five','same','seven','eight'];
  apply(seed,'setFormControlProperties',{controlId,items,value:3});
  const parts=unzipSync(seed.compile({mode:'full'}).bytes);
  seed.close();
  // A saved program may leave page size only on the drawing.
  mutate(parts,controlPart,'page="4"','val="3"');
  mutate(parts,legacy(parts),'<x:Page>4','<x:Val>3</x:Val><x:Page>4');
  const book=fresh(zip(parts));
  const check=(b,files,value,top,max)=>{
    const c=control(b,controlId);
    assert.deepEqual([c.value,c.scrollPosition,c.options.max],[value,top,max]);
    const xml=text(files,legacy(files));
    for(const [key,n] of [['Val',top],['Max',max],['Sel',value]]){
      assert.equal(xml.split('<x:'+key+'>').length,2);
      assert.ok(xml.includes('<x:'+key+'>'+n+'</x:'+key+'>'));
    }
  };
  assert.equal(control(book,controlId).page,4);
  apply(book,'setFormControlProperties',{controlId,name:'South'});
  round(book,'list-caption',(b,f)=>check(b,f,3,3,4));
  apply(book,'setFormControlValue',{controlId,value:8});
  round(book,'list-last-choice',(b,f)=>check(b,f,8,4,4));
  apply(book,'setFormControlProperties',{controlId,items:items.slice(0,5),value:5});
  round(book,'list-shorter',(b,f)=>check(b,f,5,1,1));
  assert.ok(book.undo());round(book,'list-restore',(b,f)=>check(b,f,8,4,4));
  assert.ok(book.redo());round(book,'list-redo',(b,f)=>check(b,f,5,1,1));
  apply(book,'setRange',{sheet,startCell:'B14',values:[items]});
  apply(book,'setFormControlProperties',{controlId,inputRange:'B14:I14',value:6});
  round(book,'list-range-grow',(b,f)=>check(b,f,6,2,4));
  apply(book,'setFormControlProperties',{controlId,items:items.slice(0,3),value:2});
  round(book,'list-fits',(b,f)=>check(b,f,2,0,0));
  book.close();
});

test('a legacy list viewport survives a fresh read and follows nonadjacent selections',()=>{
  const seed=blank('scroll-selection.xlsx');
  apply(seed,'addFormControl',{name:'Numbers',controlType:'list',cell:'D3'});
  const controlId=drawings(seed)[0].control.id;
  const items=['a','same','c','d','e','same','g','h'];
  apply(seed,'setFormControlProperties',{controlId,items,value:8});
  const parts=unzipSync(seed.compile({mode:'full'}).bytes);
  seed.close();
  mutate(parts,controlPart,'page="4"','');
  mutate(parts,controlPart,'val="4"','');
  const input=zip(parts),book=fresh(input);
  assert.deepEqual([control(book,controlId).value,control(book,controlId).scrollPosition],[8,4]);
  assert.deepEqual(sha(book.compile({mode:'incremental'}).bytes),sha(input));
  for(const [choice,top] of [[6,4],[2,1],[4,1],[1,0],[6,2],[8,4]]){
    const prior=control(book,controlId);
    apply(book,'setFormControlValue',{controlId,value:choice});
    assert.ok(book.undo());
    assert.deepEqual(control(book,controlId),prior);
    assert.ok(book.redo());
    round(book,'list-window-'+choice+'-'+top,(copy,files)=>{
      const c=control(copy,controlId);
      assert.deepEqual([c.value,c.scrollPosition,c.page],[choice,top,4]);
      assert.ok(text(files,legacy(files)).includes('<x:Val>'+top+'</x:Val>'));
      assert.ok(text(files,legacy(files)).includes('<x:Sel>'+choice+'</x:Sel>'));
    });
  }
  book.close();
});

test('C-108 numeric bounds and input direction for spin and scroll',()=>{
  const book=blank('numeric.xlsx');
  for(const [i,name] of ['scroll','spin'].entries()) {
    const linkedCell='B'+(12+i);
    apply(book,'addFormControl',{name,controlType:name,cell:'D'+(3+i)});
    const controlId=drawings(book)[i].control.id;
    apply(book,'setFormControlProperties',{controlId,min:2,max:12,step:2,value:6});
    type(book,linkedCell,10);
    apply(book,'setFormControlLink',{controlId,linkedCell});
    assert.equal(control(book,controlId).value,10);
    assert.throws(()=>apply(book,'setFormControlValue',{controlId,value:13}));
    apply(book,'setFormControlValue',{controlId,value:8});
    assert.equal(cell(book,linkedCell).content.value,8);
    type(book,linkedCell,4);
  }
  round(book,'numbers',(copy,parts)=>{
    for(const {control:c} of drawings(copy))assert.deepEqual([c.min,c.max,c.step,c.value],[2,12,2,4]);
    assert.equal(text(parts,legacy(parts)).match(/<x:Val>4<\/x:Val>/gu)?.length,2);
  });
  book.close();
});

test('C-108 control deletion detaches the verified object only and preserves unrelated VML notes',()=>{
  const book=fresh(),id=check(book),keep=check(book,'Keep','D9');
  apply(book,'setFormControlLink',{controlId:id,linkedCell:"'Survey return'!B4"});
  const drawingId=drawings(book)[0].id;
  assert.throws(()=>apply(book,'deleteDrawing',{drawingId}));
  assert.throws(()=>apply(book,'deleteFormControl',{controlId:'1025'}));
  apply(book,'deleteFormControl',{controlId:id});
  round(book,'delete-one',(copy,parts)=>{
    assert.equal(drawings(copy)[0].control.id,keep);
    assert.equal(cell(copy,'B4',second).content.value,false);
    assert.ok(!(controlPart in parts));
    assert.ok(!text(parts,legacy(parts)).includes('_x0000_s'+id));
    assert.equal(model(copy).comments.length,1);
  });
  apply(book,'deleteFormControl',{controlId:keep});
  round(book,'delete-last',(copy,parts)=>{
    assert.equal(drawings(copy).length,0);
    assert.equal(model(copy).comments.length,1);
    assert.ok(!Object.keys(parts).some(path=>path.startsWith('xl/ctrlProps/')));
    assert.match(text(parts,legacy(parts)),/ObjectType="Note"/u);
  });
  book.close();
});

test('C-108 locked return value and locked worksheet reject changes atomically',()=>{
  const book=fresh(),controlId=check(book);
  for (const linkedCell of ["'Survey return'!C4","'[External.xlsx]Sheet'!B4",'B4:C4'])
    assert.throws(()=>apply(book,'setFormControlLink',{controlId,linkedCell}));
  apply(book,'setFormControlLink',{controlId,linkedCell:"'Survey return'!B4"});
  protect(book,second);
  assert.throws(()=>apply(book,'setFormCheckboxState',{controlId,checked:true}),/保护/u);
  protect(book,sheet);
  for (const [kind,fields] of [['deleteFormControl',{}],['setFormControlProperties',{name:'Bad'}],['setFormControlLink',{linkedCell:''}],
    ['setFormCheckboxState',{checked:true}],['setCellCheckbox',{cell:'F1',checked:true}]])
    assert.throws(()=>apply(book,kind,{controlId,...fields}),/保护/u);
  round(book,'locked',(copy)=>{
    assert.equal(control(copy,controlId).checked,false);
    assert.equal(cell(copy,'B4',second).content.value,false);
  });
  book.close();
});

test('C-108 equal and nonzero worksheet z-order control hits survive movement and both compilers',()=>{
  const original=blank('stack.xlsx'),first=check(original,'Front'),last=check(original,'Rear');
  function hit(book) {
    const outline=book.readWorkbookView({view:'workbench'}).workbook.sheets[0];
    const axes=sheetAxes(outline.layout),frozen={row:0,column:0};
    const viewport={frozen,zoom:1,width:1400,height:850,scrollX:0,scrollY:0};
    const box=sheetDrawingBox(axes,outline.drawings[0].anchor,frozen);
    const point={x:box.start.x+box.width/2,y:box.start.y+box.height/2};
    const hits=outline.drawings.filter(obj=>sheetDrawingHit(axes,obj.anchor,obj.rotation??0,viewport,point));
    assert.equal(hits.length,2);
    evidence.hits.push(hits.map(o=>[o.control.id,o.control.anchor.zOrder]));
    return hits.at(-1).control.id;
  }
  assert.equal(hit(original),last);
  const parts=unzipSync(original.serialize());
  mutate(parts,page,'<anchor moveWithCells="1"','<anchor z-order="7" moveWithCells="1"');
  original.close();
  const book=fresh(zip(parts),true);
  assert.equal(hit(book),first);
  for (const {id} of drawings(book)) apply(book,'setDrawingAnchor',{drawingId:id,anchor:{
    kind:'twoCell',from:{column:5,row:9},to:{column:7,row:11}}});
  assert.equal(hit(book),first);
  round(book,'stack',(copy,parts)=>{
    assert.equal(hit(copy),first);
    assert.equal(text(parts,page).match(/z-order="7"/gu)?.length,1);
    assert.ok(drawings(copy).every(d=>d.control.anchor.from.row===8 && d.anchor.from.row===9));
  });
  book.close();
});

test('C-108 cell controls have independent values, shared styles, three defaults and no floating drawing',()=>{
  const book=blank('cell.xlsx');
  for (const [index,checked] of [true,false,null,false].entries())
    apply(book,'setCellCheckbox',{cell:'A'+(index+1),checked});
  assert.deepEqual(current(book),[true,false,null,false]);
  assert.equal(cell(book,'A2').styleIndex,cell(book,'A4').styleIndex);
  type(book,'A2',true);
  assert.deepEqual(current(book),[true,true,null,false]);
  apply(book,'setRangeStyle',{range:'A1',style:{font:{bold:true}}});
  round(book,'cell-controls',(copy,parts)=>{
    assert.deepEqual(current(copy),[true,true,null,false]);
    assert.deepEqual(agent(copy,{scope:'range',range:'A1:A4'}).map(c=>c.cellControl.defaultChecked),[true,false,null,false]);
    assert.equal(drawings(copy).length,0);
    assert.equal(model(copy).cellPresentations.get('A1').resolvedStyle.font.bold,true);
    assert.equal(text(parts,features).match(/type="Checkbox"/gu)?.length,3);
    assert.doesNotMatch(text(parts,page),/<controls|<drawing/u);
  });
  apply(book,'setCellCheckbox',{cell:'A2',remove:true});
  assert.equal(cell(book,'A2').content.value,true);
  round(book,'cell-remove',copy=>assert.deepEqual(current(copy),[true,undefined,null,false]));
  book.close();
});

test('C-108 cell controls preserve unrelated values and cannot replace a formula',()=>{
  const book=fresh();
  type(book,'A1',123);
  assert.throws(()=>apply(book,'setCellCheckbox',{cell:'A1',checked:true}));
  assert.throws(()=>apply(book,'setCellCheckbox',{sheetId:second,cell:'C4',checked:false}));
  assert.equal(cell(book,'A1').content.value,123);
  assert.equal(cell(book,'C4',second).formula.text,'IF(B4,"Accepted","Pending")');
  book.close();
});

test('C-108 independently produced cell checkboxes retain their existing feature property bag',()=>{
  const original=readFileSync(xlsxReference('checkboxes','controls.xlsx')),book=fresh(original);
  evidence.external={sha256:sha(original)};
  assert.deepEqual(current(book).slice(0,2),[true,false]);
  apply(book,'setCellCheckbox',{cell:'A2',checked:true});
  round(book,'xlsxwriter',(copy,parts)=>{
    assert.deepEqual(current(copy).slice(0,2),[true,true]);
    assert.deepEqual(parts[features],unzipSync(original)[features]);
  });
  book.close();
});

test('C-108 a cross-sheet list source wins over stale and missing cached items',()=>{
  const source=fresh();
  apply(source,'setRange',{sheet:second,sheetId:second,startCell:'H2',values:[['today'],['tomorrow']]});
  apply(source,'addFormControl',{name:'Days',controlType:'list',cell:'D5'});
  const controlId=drawings(source)[0].control.id;
  apply(source,'setFormControlProperties',{controlId,inputRange:"'Survey return'!H2:H3"});
  for(const replacement of ['', '<itemLst><item val="yesterday"/></itemLst>']) {
    const parts=unzipSync(source.serialize());
    mutate(parts,controlPart,/<itemLst>.*?<\/itemLst>/u,replacement);
    const book=fresh(zip(parts));
    assert.deepEqual(control(book,controlId).items,['today','tomorrow']);
    apply(book,'setFormControlValue',{controlId,value:2});
    round(book,'foreign-list',copy=>{
      assert.deepEqual(control(copy,controlId).items,['today','tomorrow']);
      assert.equal(control(copy,controlId).value,2);
    });
    book.close();
  }
  source.close();
});

test('C-108 a checked value is editable on an unlocked protected cell, the style and locked cell stay protected',()=>{
  const book=blank('lock.xlsx');
  for (const cell of ['A1','A2']) apply(book,'setCellCheckbox',{cell,checked:false});
  apply(book,'setRangeStyle',{range:'A1',style:{protection:{locked:false}}});
  protect(book,sheet);
  apply(book,'setCellCheckbox',{cell:'A1',checked:true});
  assert.throws(()=>apply(book,'setCellCheckbox',{cell:'A1',remove:true}),/保护/u);
  assert.throws(()=>apply(book,'setCellCheckbox',{cell:'A2',checked:true}),/保护/u);
  round(book,'cell-protection',copy=>assert.deepEqual(current(copy).slice(0,2),[true,false]));
  book.close();
});

test('C-108 an aliased control property cannot be changed through a different drawing or deleted with its sibling',()=>{
  const source=fresh(),first=check(source),last=check(source,'Other','E9');
  const parts=unzipSync(source.serialize());
  const rels='xl/worksheets/_rels/sheet1.xml.rels';
  mutate(parts,rels,'ctrlProp1.xml','ctrlProp.xml');
  const book=fresh(zip(parts));
  assert.throws(()=>apply(book,'setFormCheckboxState',{controlId:first,checked:true}),/共用/u);
  apply(book,'deleteFormControl',{controlId:first});
  round(book,'shared-control',(copy,compiled)=>{
    assert.equal(control(copy,last).checked,false);
    assert.deepEqual(compiled[controlPart],parts[controlPart]);
  });
  book.close();source.close();
});

test('C-108 a link cannot overwrite unrelated data and removing the sole control releases its private VML',()=>{
  const book=blank('single.xlsx'),controlId=check(book);
  apply(book,'setCell',{sheet,cell:'A1',value:'Existing text'});
  assert.throws(()=>apply(book,'setFormControlLink',{controlId,linkedCell:'A1'}),/其他数据/u);
  assert.equal(cell(book,'A1').content.value.text,'Existing text');
  assert.equal(control(book,controlId).linkedCell,undefined);
  apply(book,'deleteFormControl',{controlId});
  round(book,'private-vml',(copy,parts)=>{
    assert.equal(drawings(copy).length,0);
    assert.equal(legacy(parts),undefined);
    assert.doesNotMatch(text(parts,page),/legacyDrawing|<controls/u);
    assert.equal(cell(copy,'A1').content.value.text,'Existing text');
  });
  book.close();
});

function addChoice(book,name,cell,anchor,controlType='radio'){
  apply(book,'addFormControl',{name,cell,controlType,...(anchor?{anchor}:{})});
  return drawings(book).find(d=>d.control?.name===name).control.id;
}
const choose=(book,controlId,checked=true)=>apply(book,'setFormControlValue',{controlId,checked,
  argumentProfile:'checked='+checked+',controlId=string,sheetId=string'});
const choices=book=>drawings(book).filter(d=>d.control?.kind==='radio'&&d.control.checked).map(d=>d.control.id);

test('Radio groups isolate two boxes and the sheet default through history and both compilers',t=>{
  const book=fresh();t.after(()=>book.close());
  const a=addChoice(book,'West','B4',undefined,'group'),b=addChoice(book,'East','E4',undefined,'group');
  const a1=addChoice(book,'A1','B5'),a2=addChoice(book,'A2','B7');
  const b1=addChoice(book,'B1','E5'),b2=addChoice(book,'B2','E7');
  const u1=addChoice(book,'Outside','H5'),u2=addChoice(book,'Partial','C6');
  // The A2 bottom and right edges coincide exactly with the group. The
  // partial control starts inside its box but extends past its right edge.
  assert.deepEqual([a1,a2,b1,b2,u1,u2].map(id=>control(book,id).groupControlId),[a,a,b,b,undefined,undefined]);
  choose(book,a1);choose(book,b1);choose(book,u1);
  assert.deepEqual(choices(book),[a1,b1,u1]);
  choose(book,a2);
  assert.deepEqual(choices(book),[a2,b1,u1]);
  assert.ok(book.undo());assert.deepEqual(choices(book),[a1,b1,u1]);
  assert.ok(book.redo());assert.deepEqual(choices(book),[a2,b1,u1]);
  choose(book,u2);choose(book,b1,false);choose(book,b2);
  assert.deepEqual(choices(book),[a2,b2,u2]);
  const before=book.serialize();choose(book,u2);
  assert.deepEqual(book.serialize(),before);
  round(book,'radio-groups',(copy,parts)=>{
    assert.deepEqual(choices(copy),[a2,b2,u2]);
    assert.deepEqual(agent(copy,{scope:'objects'}).filter(d=>d.control?.checked).map(d=>d.control.id),[a2,b2,u2]);
    assert.equal(text(parts,legacy(parts)).match(/<x:Checked>1<\/x:Checked>/gu)?.length,3);
  });
});

test('A single numeric radio link handles direct cell writes, rebinding, disabled peers and rollback',t=>{
  const book=fresh();t.after(()=>book.close());
  addChoice(book,'Survey','B4',undefined,'group');
  const one=addChoice(book,'First','B5'),two=addChoice(book,'Second','B6'),other=addChoice(book,'Other','I5');
  choose(book,two);choose(book,other);
  const bind=linkedCell=>apply(book,'setFormControlLink',{controlId:two,linkedCell});
  bind('H14');
  const state=(value,expected)=>{
    assert.equal(cell(book,'H14').content.kind,'number');
    assert.equal(cell(book,'H14').content.value,value);
    assert.deepEqual(choices(book),expected);
  };
  state(2,[two,other]);choose(book,one);state(1,[one,other]);
  type(book,'H14',0);state(0,[other]);
  type(book,'H14',3);state(3,[other]);
  type(book,'H14',2);state(2,[two,other]);
  assert.ok(book.undo());state(3,[other]);assert.ok(book.redo());state(2,[two,other]);
  apply(book,'setFormControlProperties',{controlId:two,disabled:true});
  const locked=book.serialize();
  assert.throws(()=>choose(book,one),/禁用/u);
  assert.throws(()=>type(book,'H14',1),/禁用/u);
  assert.deepEqual(book.serialize(),locked);
  choose(book,other,false);state(2,[two]);
  apply(book,'setFormControlProperties',{controlId:two,disabled:false});
  type(book,'H15',2);bind('H15');choose(book,one);
  state(2,[one]);assert.equal(cell(book,'H15').content.value,1);
  round(book,'radio-link',(copy,parts)=>{
    for(const id of [one,two])assert.equal(control(copy,id).linkedCell,'$H$15');
    assert.equal(cell(copy,'H14').content.value,2);
    assert.equal(cell(copy,'H15').content.value,1);
    assert.deepEqual(choices(copy),[one]);
    assert.match(text(parts,control(copy,one).propertyPartPath),/fmlaLink="\$H\$15"/u);
    assert.doesNotMatch(text(parts,control(copy,two).propertyPartPath),/fmlaLink=/u);
  });
});

test('A control return shares scalar completion, history and dependency chain rules',t=>{
  const keep=book=>{t.after(()=>book.close());return book};
  const seed=keep(blank('returns.xlsx',{preview:false}));
  const one=addChoice(seed,'First','B5'),two=addChoice(seed,'Second','B6');
  choose(seed,two);
  apply(seed,'setFormControlLink',{controlId:one,linkedCell:'H14'});
  apply(seed,'setCell',{sheet,cell:'I14',value:null,formula:{kind:'normal',text:'H14+100'}});
  type(seed,'H15',2);
  seed.apply({kind:'workbook.rebuildCalculationChain'});
  seed.apply({kind:'workbook.setCalculation',calculationId:76,calculationCompleted:true,
    fullCalculationOnLoad:false,forceFullCalculation:false,calculateOnSave:false});
  const bytes=seed.serialize(),parts=unzipSync(bytes),chain='xl/calcChain.xml',workbook='xl/workbook.xml';
  assert.match(text(parts,chain),/r="I14"/u);
  const verify=(b,rank,formulaValue=rank+100)=>{
    assert.deepEqual(choices(b),[rank===2?two:one]);
    const workbench=b.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings;
    assert.deepEqual(workbench.filter(d=>d.control?.checked).map(d=>d.control.id),choices(b));
    assert.equal(cell(b,'H14').content.value,rank);
    assert.equal(cell(b,'I14').formula.text,'H14+100');
    assert.equal(cell(b,'I14').content.value,formulaValue);
  };
  for(const [kind,settings] of Object.entries({
    completed:{},unchanged:{},pending:{calculationCompleted:false},forced:{forceFullCalculation:true},
    reload:{fullCalculationOnLoad:true},manual:{mode:'manual'}
  })){
    const book=keep(fresh(bytes,true));
    if(Object.keys(settings).length)book.apply({kind:'workbook.setCalculation',...settings});
    verify(book,2);
    const before=book.historyInfo().undo;
    const receipt=kind==='unchanged' ? apply(book,'setFormControlLink',{controlId:one,linkedCell:'H15'}) : choose(book,one);
    const rank=kind==='unchanged'?2:1;
    assert.equal(receipt.changedNodeIds.includes('xlsx:cell:'+sheet+':H14'),rank===1);
    assert.ok(!receipt.changedNodeIds.includes('xlsx:cell:'+sheet+':H15'));
    if(kind==='unchanged')assert.equal(control(book,one).linkedCell,'$H$15');
    assert.equal(book.historyInfo().undo,before+1);
    const next=b=>verify(b,rank,kind==='manual'?102:rank+100);
    next(book);
    assert.ok(book.undo());verify(book,2);
    assert.ok(book.redo());next(book);
    round(book,'linked-calculation-'+kind,(copy,archive)=>{
      next(copy);
      const calc=copy.ast().workbook.calculation;
      if(kind==='completed'||kind==='unchanged') {
        assert.equal(text(archive,chain),text(parts,chain));
        assert.equal(text(archive,workbook),text(parts,workbook));
      } else {
        assert.equal(archive[chain],undefined);
        assert.equal(calc.mode,kind==='manual'?'manual':'auto');
        assert.equal(calc.calculationCompleted,false);
        assert.equal(calc.fullCalculationOnLoad,true);
      }
    });
  }
});

test('Deleting a radio keeps the return cell tied to the surviving option through history and file recovery',t=>{
  const seed=fresh();t.after(()=>seed.close());
  for(const column of [12,15])apply(seed,'addShape',{name:'Peer '+column,geometry:'rect',text:'Keep '+column,
    anchor:{kind:'oneCell',from:{row:2,column},width:120,height:80}});
  apply(seed,'groupDrawings',{drawingIds:drawings(seed).filter(d=>d.name?.startsWith('Peer ')).map(d=>d.id)});
  const owner=addChoice(seed,'Survey','B4',undefined,'group');
  const ids=['First','Second','Third'].map((name,i)=>addChoice(seed,name,'B'+(5+i)));
  addChoice(seed,'Independent','F4',undefined,'group');
  const peer=addChoice(seed,'Keep','F5');
  choose(seed,ids[1]);choose(seed,peer);
  apply(seed,'setFormControlLink',{controlId:ids[1],linkedCell:'H14'});
  apply(seed,'setCell',{sheet,cell:'I14',value:null,formula:{kind:'normal',text:'H14+100'}});
  const original=seed.serialize();
  function verify(book,keep,rank) {
    const group=drawings(book).find(d=>d.kind==='group');
    assert.deepEqual(group.tree.children.map(d=>d.text),['Keep 12','Keep 15']);
    assert.deepEqual(choices(book),[...(rank && keep.length?[keep[rank-1]]:[]),peer]);
    assert.equal(cell(book,'H14').content.value,rank);
    assert.equal(cell(book,'I14').formula.text,'H14+100');
    assert.equal(cell(book,'I14').content.value,rank+100);
    const members=drawings(book).map(d=>d.control).filter(c=>c?.groupControlId===owner);
    assert.deepEqual(members.map(c=>[c.id,c.radioIndex,c.radioLinkId,c.linkedCell]),
      keep.map((id,i)=>[id,i+1,keep[0],'$H$14']));
  }
  for(const [i,rank] of [1,0,2].entries()) {
    const book=fresh(original,true);t.after(()=>book.close());
    const keep=ids.filter(id=>id!==ids[i]);
    const command={kind:'sheet.deleteFormControl',sheetId:sheet,controlId:ids[i]};
    verify(book,ids,2);
    const change=book.apply(command);
    assert.equal(change.changedNodeIds.includes('xlsx:cell:'+sheet+':H14'),rank!==2);
    if(i===0)for(const id of keep)assert.ok(change.changedNodeIds.includes('xlsx:worksheet:'+sheet+':control:'+id));
    verify(book,keep,rank);
    assert.ok(book.undo());verify(book,ids,2);
    assert.ok(book.redo());verify(book,keep,rank);
    round(book,'radio-delete-'+i,(copy,parts)=>{
      verify(copy,keep,rank);
      assert.match(text(parts,control(copy,keep[0]).propertyPartPath),/fmlaLink="\$H\$14"/u);
      assert.doesNotMatch(text(parts,control(copy,keep[1]).propertyPartPath),/fmlaLink=/u);
      assert.equal(text(parts,legacy(parts)).match(/<x:FmlaLink>\$H\$14<\/x:FmlaLink>/gu)?.length,1);
    });
    const replay=fresh(original,true);t.after(()=>replay.close());
    replay.replay(command);verify(replay,keep,rank);
    if(i===0) {
      apply(book,'deleteFormControl',{controlId:ids[2]});verify(book,[ids[1]],1);
      apply(book,'deleteFormControl',{controlId:ids[1]});verify(book,[],1);
      assert.ok(book.undo());verify(book,[ids[1]],1);
      assert.ok(book.redo());round(book,'radio-delete-last',copy=>verify(copy,[],1));
    }
  }
});

test('A radio deletion cannot overwrite a formula, a protected cell, or another group binding',t=>{
  const book=fresh();t.after(()=>book.close());
  const owner=addChoice(book,'Survey','B4',undefined,'group');
  const a=addChoice(book,'First','B5'),b=addChoice(book,'Second','B6'),peer=addChoice(book,'Independent','J5');
  choose(book,b);choose(book,peer);
  const link=(controlId,linkedCell)=>apply(book,'setFormControlLink',{controlId,linkedCell});
  const reject=(controlId,reason)=>{
    const before=book.serialize(),history=book.historyInfo();
    assert.throws(()=>apply(book,'deleteFormControl',{controlId}),reason);
    assert.deepEqual(book.serialize(),before);
    assert.deepEqual(book.historyInfo(),history);
  };
  reject(owner,/分组/u);
  link(a,'H14');link(peer,'H14');
  reject(a,/共用/u);
  link(peer,'');
  apply(book,'setCell',{sheet,cell:'H14',value:null,formula:{kind:'normal',text:'1+1'}});
  reject(a,/formula/u);
  type(book,'H14',2);
  link(a,"'"+model(book,second).name+"'!F16");
  protect(book,second);
  reject(a,/保护/u);
  protect(book,sheet);
  reject(b,/保护/u);
});

test('Overlapping radio owners are isolated until the control is moved to an unambiguous box',t=>{
  const book=fresh();t.after(()=>book.close());
  const first=addChoice(book,'Left','B4',undefined,'group');
  addChoice(book,'Right','C4',undefined,'group');
  const from={column:3,row:5,columnOffset:2,rowOffset:2};
  const overlap=addChoice(book,'Overlap','C5',{kind:'oneCell',from,width:23,height:10});
  const free=addChoice(book,'Free','G6');
  assert.equal(control(book,overlap).readOnly,true);
  const original=book.serialize();
  assert.throws(()=>choose(book,overlap),/多个分组框/u);
  assert.throws(()=>apply(book,'deleteFormControl',{controlId:overlap}),/多个分组框/u);
  assert.throws(()=>apply(book,'deleteFormControl',{controlId:first}),/分组/u);
  assert.deepEqual(book.serialize(),original);
  choose(book,free);
  const target=drawings(book).find(d=>d.control?.id===overlap);
  apply(book,'setDrawingAnchor',{drawingId:target.id,anchor:{kind:'twoCell',from:{column:2,row:5},to:{column:3,row:6}}});
  assert.equal(control(book,overlap).groupControlId,first);
  choose(book,overlap);
  round(book,'radio-move',copy=>assert.deepEqual(choices(copy),[overlap,free]));
});

test('Control markers keep exact offsets across fractional rows and reject reversed or oversized regions',t=>{
  const book=blank('offsets.xlsx');t.after(()=>book.close());
  apply(book,'setRowProperties',{row:4,height:23});
  const from={column:2,row:4,columnOffset:12,rowOffset:5};
  const to={column:3,row:5,columnOffset:16,rowOffset:11};
  const draw=end=>addChoice(book,'Anchored','B4',{kind:'twoCell',from,to:end},'label');
  for(const bad of [{...to,column:1},{...to,row:1},{...to,row:1048577},{...to,columnOffset:-1},{...to,rowOffset:2.5},null])
    assert.throws(()=>draw(bad),/区域/u);
  draw(to);
  const anchor={kind:'oneCell',from:{...from,row:10},width:100,height:37};
  addChoice(book,'Sized','B10',anchor,'group');
  round(book,'radio-anchors',copy=>{
    const [start,extent]=drawings(copy);
    assert.deepEqual(start.anchor,{kind:'twoCell',from,to});
    assert.equal(start.control.anchor.to.rowOffset,to.rowOffset*9525);
    assert.equal(start.control.anchor.to.columnOffset,to.columnOffset*9525);
    const axes=sheetAxes({...model(copy).format,columnDigitWidth:copy.ast().columnDigitWidth});
    const box=sheetDrawingBox(axes,extent.anchor);
    assert.equal(box.width,anchor.width);
    assert.equal(box.height,anchor.height);
  });
});

test('Only verified visible forms can use a hidden drawing choice as their placeholder',()=>{
  const source=blank('choices.xlsx');
  const types=['checkbox','label','group','button','radio','list','combo','scroll','spin'];
  for(const [i,kind] of types.entries()){
    const address='D'+(2+i*10);
    if(kind==='checkbox')check(source,'Permit',address);
    else addChoice(source,kind,address,undefined,kind);
  }
  const [permit]=drawings(source),id=permit.control.id;
  const parts=unzipSync(source.compile({mode:'incremental'}).bytes);
  source.close();
  const drawing=permit.drawingPartPath,vml=legacy(parts);
  const wrap='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">';
  const end='</mc:Choice><mc:Fallback/></mc:AlternateContent>';
  mutate(parts,drawing,/<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/gu,anchor=>
    wrap+anchor.replace('<xdr:cNvPr ','<xdr:cNvPr hidden="1" ')+end);
  const input=zip(parts),book=fresh(input,true);
  try {
    assert.deepEqual(drawings(book).map(d=>d.control.kind),types);
    for(const d of drawings(book)){
      assert.equal(d.tree.hidden,true);
      assert.equal(d.hidden,false);
    }
    apply(book,'setFormControlValue',{controlId:id,checked:true});
    assert.equal(control(book,id).checked,true);
    round(book,'passive-drawing',(copy,saved)=>{
      assert.equal(control(copy,id).checked,true);
      assert.ok(drawings(copy).every(d=>!d.hidden&&d.tree.hidden));
      assert.deepEqual(saved[drawing],parts[drawing]);
    });
  } finally {book.close()}
  function variant(path,from,to,check){
    const copy=unzipSync(input);
    mutate(copy,path,from,to);
    const b=fresh(zip(copy),true);
    try {check(b)} finally {b.close()}
  }
  const hidden=b=>{
    const [first,...other]=drawings(b);
    assert.equal(first.control.id,id);
    assert.equal(first.hidden,true);
    assert.ok(other.every(d=>!d.hidden));
  };
  variant(drawing,/<mc:AlternateContent[^>]*><mc:Choice[^>]*>([\s\S]*?)<\/mc:Choice><mc:Fallback\/><\/mc:AlternateContent>/u,'$1',hidden);
  variant(drawing,'<mc:Fallback/>','<mc:Fallback><xdr:sp/></mc:Fallback>',hidden);
  variant(drawing,'<xdr:sp>','<xdr:sp macro="unavailable">',hidden);
  variant(drawing,'{63B3BB69-23CF-44E3-9099-C40C66FF867C}','{00000000-0000-0000-0000-000000000000}',hidden);
  variant(drawing,'<xdr:colOff>0</xdr:colOff>','<xdr:colOff>1</xdr:colOff>',hidden);
  for(const css of ['visibility:hidden','display:none'])variant(vml,'position:absolute',css+';position:absolute',hidden);
  variant(vml,'_x0000_s'+id,'_x0000_s4100',hidden);
  variant(vml,'ObjectType="Checkbox"','ObjectType="Radio"',hidden);
  for(const extra of ['<x:Visible>False</x:Visible>','<x:FmlaMacro>unavailable</x:FmlaMacro>'])
    variant(vml,'<x:MoveWithCells/>',extra+'<x:MoveWithCells/>',hidden);
  variant(page,'<controlPr ','<controlPr disabled="1" ',b=>{
    assert.equal(drawings(b)[0].hidden,false);
    assert.equal(control(b,id).disabled,true);
    const original=b.serialize();
    assert.throws(()=>apply(b,'setFormControlValue',{controlId:id,checked:true}),/^Error: 此控件不能更改状态。$/u);
    assert.deepEqual(b.serialize(),original);
  });
});

test('C-108 shared control type survives reload and removal of a sibling, retaining unknown VML data',()=>{
  const book=blank('hosts.xlsx');
  const first=check(book),second=check(book,'Second','D5');
  const again=fresh(book.serialize());
  book.close();
  apply(again,'deleteFormControl',{controlId:first});
  round(again,'still-shared',(copy,parts)=>{
    assert.equal(control(copy,second).id,second);
    assert.match(text(parts,legacy(parts)),/id="_x0000_t201"/u);
  });
  const parts=unzipSync(again.serialize());
  apply(again,'deleteFormControl',{controlId:second});
  round(again,'last-private',(copy,parts)=>assert.equal(legacy(parts),undefined));
  again.close();
  const path=legacy(parts);
  mutate(parts,path,'id="_x0000_t201"','id="_x0000_t201" xmlns:custom="urn:example" custom:owner="author"');
  const foreign=fresh(zip(parts));
  apply(foreign,'deleteFormControl',{controlId:second});
  round(foreign,'foreign',(copy,parts)=>{
    assert.equal(drawings(copy).length,0);
    assert.match(text(parts,path),/custom:owner="author"/u);
  });
  foreign.close();
});

test('A pathless custom shape retains its anchor but never covers the worksheet or a control',()=>{
  const path='xl/drawings/drawing1.xml';
  const original=blank('surface.xlsx');
  check(original,'Underlying','D2');
  apply(original,'addShape',{name:'Overlay',anchor:{kind:'oneCell',from:{row:1,column:1},width:640,height:350}});
  const parts=unzipSync(original.serialize());
  original.close();
  mutate(parts,path,/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/su,fragment=>fragment.replace(
    /<a:prstGeom\b.*?<\/a:prstGeom>/su,'<a:custGeom><a:avLst/><a:pathLst/></a:custGeom>'));
  const source=fresh(zip(parts),true);
  function verify(book){
    const view=request=>book.readWorkbookView({sheet,...request});
    const outline=view({view:'workbench'}).workbook.sheets[0];
    const [button,overlay]=outline.drawings;
    assert.equal(overlay.name,'Overlay');
    assert.equal(overlay.emptyGeometry,true);
    assert.equal(drawings(book)[1].hidden,false);
    const frozen={row:0,column:0};
    const viewport={frozen,zoom:1,width:1400,height:850,scrollX:0,scrollY:0};
    const box=sheetDrawingBox(sheetAxes(outline.layout),button.anchor,frozen);
    const point={x:box.start.x+box.width/2,y:box.start.y+box.height/2};
    assert.equal(view({view:'drawing-hit',viewport,point}).hit?.id,button.id);
    assert.equal(view({view:'drawing-hit',viewport,point:{x:10,y:10}}).hit,null);
    const print=view({view:'print',page:1});
    assert.ok(!print.objects?.some(o=>o.id===overlay.id));
    const camera=view({view:'camera',source:"'"+outline.name+"'!A1:M20"});
    assert.ok(!camera.cameraDrawings.some(o=>o.drawing.id===overlay.id));
  }
  verify(source);
  type(source,'H14',2);
  round(source,'pathless',(copy,after)=>{
    verify(copy);
    assert.deepEqual(after[path],parts[path]);
  });
  source.close();
  mutate(parts,path,'</xdr:spPr></xdr:sp>','</xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></xdr:txBody></xdr:sp>');
  const label=fresh(zip(parts),true);
  assert.equal(drawings(label)[1].tree.text,'Caption');
  assert.ok(!drawings(label)[1].tree.emptyGeometry);
  label.close();
});

test('Notes, controls and copied radio boxes keep their worksheet-specific shape identities',t=>{
  const book=blank('grouped.xlsx',{preview:false});
  t.after(()=>book.close());
  const note=(sheetId,cell)=>apply(book,'setComment',{sheetId,cell,author:'Station',text:{kind:'plain',text:'Inspect'}});
  note(sheet,'C10');
  book.apply({kind:'workbook.addSheet',name:'Survey'});
  const add=(name,cell,controlType)=>apply(book,'addFormControl',{sheetId:second,name,cell,controlType});
  add('Day','B4','group'); add('Night','E4','group');
  for(const [name,cell] of [['AM','B5'],['PM','B6'],['Low','E5'],['High','E6']])add(name,cell,'radio');
  const members=(b,id)=>drawings(b,id).map(d=>d.control).filter(Boolean);
  const ids=(b,id)=>members(b,id).map(c=>c.id);
  const originals=ids(book,second);
  assert.deepEqual(originals,['2049','2050','2051','2052','2053','2054']);
  apply(book,'setFormControlLink',{sheetId:second,controlId:originals[2],linkedCell:'H4'});
  apply(book,'setFormControlValue',{sheetId:second,controlId:originals[2],checked:true});
  apply(book,'setFormControlValue',{sheetId:second,controlId:originals[5],checked:true});
  note(second,'K4');
  const before=book.serialize();
  book.apply({kind:'workbook.copySheet',sheetId:second,name:'Survey copy',position:0});
  const twin=book.ast().workbook.sheets[0].id;
  const copies=ids(book,twin);
  assert.deepEqual(copies,['3073','3074','3075','3076','3077','3078']);
  assert.ok(book.undo());
  // A sheet ID is never reused, even after undo. All other parts, including
  // every pre-existing drawing and relationship, must be byte-identical.
  const original=unzipSync(before),rolledBack=unzipSync(book.serialize());
  const workbook='xl/workbook.xml';
  assert.match(text(rolledBack,workbook),/sheetIdentity\b[^>]*maximumId="3"/u);
  assert.equal(text(rolledBack,workbook).replace(/<extLst><ext uri="urn:mokrew:xlsx:sheet-identity:1"><mkSheet:sheetIdentity [^>]*\/><\/ext><\/extLst>/u,''),text(original,workbook));
  delete original[workbook];delete rolledBack[workbook];
  assert.deepEqual(rolledBack,original);
  assert.ok(book.redo());assert.deepEqual(ids(book,twin),copies);
  book.apply({kind:'workbook.moveSheet',sheetId:second,position:0});
  book.apply({kind:'workbook.addSheet',name:'New intake',position:1});
  const inserted=book.ast().workbook.sheets[1].id;
  apply(book,'addFormCheckbox',{sheetId:inserted,cell:'B5',name:'Inspector'});
  apply(book,'setFormControlValue',{sheetId:twin,controlId:copies[3],checked:true});
  round(book,'legacy-clusters',(b,parts)=>{
    assert.deepEqual(ids(b,inserted),['4097']);
    const checkRadio=(id,list,selected)=>{
      const buttons=members(b,id);
      assert.deepEqual(buttons.map(c=>c.id),list);
      assert.deepEqual(buttons.slice(2).map(c=>c.groupControlId),[list[0],list[0],list[1],list[1]]);
      assert.deepEqual(buttons.filter(c=>c.checked).map(c=>c.id),[list[selected+1],list[5]]);
      assert.equal(cell(b,'H4',id).content.value,selected);
      assert.equal(model(b,id).comments[0].reference,'K4');
      const host=text(parts,drawings(b,id)[0].drawingPartPath);
      for(const key of list){
        assert.ok(text(parts,model(b,id).partPath).includes('shapeId="'+key+'"'));
        assert.ok(host.includes('cNvPr id="'+key+'"'));
        assert.ok(host.includes('spid="_x0000_s'+key+'"'));
      }
    };
    checkRadio(second,originals,1);checkRadio(twin,copies,2);
    const groups=Object.keys(parts).filter(k=>k.endsWith('.vml')).map(k=>{
      const xml=text(parts,k),cluster=Number(xml.match(/<o:idmap\b[^>]*data="(\d+)"/u)?.[1]);
      const shapes=[...xml.matchAll(/<v:shape id="_x0000_s(\d+)"/gu)].map(m=>Number(m[1]));
      assert.equal(shapes.length,cluster===2||cluster===3?7:1);
      assert.ok(shapes.every(id=>Math.floor((id-1)/1024)===cluster));
      return cluster;
    });
    assert.deepEqual(groups.sort(),[1,2,3,4]);
  });
});

test('A full legacy cluster skips neighboring owners and local drawing IDs without renumbering them',t=>{
  const seed=blank('limits.xlsx',{preview:false});
  t.after(()=>seed.close());
  const keep=check(seed,'Existing','D3');
  seed.apply({kind:'workbook.addSheet',name:'Other'});
  apply(seed,'addFormCheckbox',{sheetId:second,cell:'D3',name:'Existing'});
  apply(seed,'addShape',{name:'Chart key',anchor:{kind:'oneCell',from:{row:1,column:1},width:100,height:60}});
  const drawing=drawings(seed)[0].drawingPartPath,parts=unzipSync(seed.serialize());
  const first=legacy(parts),full=Array.from({length:1023},(_,i)=>'<v:rect id="_x0000_s'+(1026+i)+'"/>').join('');
  mutate(parts,first,'</xml>',full+'</xml>');
  mutate(parts,drawing,'id="1026" name="Chart key"','id="3073" name="Chart key"');
  const book=fresh(zip(parts));t.after(()=>book.close());
  assert.equal(check(book,'Current','G4'),'3074');
  round(book,'legacy-cluster-limit',(b,saved)=>{
    assert.equal(keep,'1025');
    assert.equal(control(b,keep).name,'Existing');
    assert.equal(control(b,'3074').name,'Current');
    assert.equal(drawings(b,second)[0].control.id,'2049');
    assert.ok(text(saved,first).includes(full));
    assert.match(text(saved,first),/<o:idmap\b[^>]*data="1,3"/u);
    assert.match(text(saved,drawing),/id="3073" name="Chart key"/u);
  });
});

test('A copied foreign caption keeps its spelling, source IDs and unrelated objects; inconsistent hosts refuse atomically',t=>{
  const seed=blank('foreign.xlsx',{preview:false});t.after(()=>seed.close());
  const id=check(seed,'Read 1025','D3');
  assert.equal(id,'1025');
  const parts=unzipSync(seed.serialize()),vml=legacy(parts),drawing=drawings(seed)[0].drawingPartPath;
  mutate(parts,vml,'<v:shape id="_x0000_s1025"','<v:shape id="Read 1025" o:spid="_x0000_s1025"');
  mutate(parts,vml,'</xml>','<v:rect id="Badge 1025" title="_x0000_s1025"/></xml>');
  const book=fresh(zip(parts));t.after(()=>book.close());
  const command={kind:'workbook.copySheet',sheetId:sheet,name:'Details'};
  book.apply(command);
  const newId=drawings(book,second)[0].control.id;
  assert.equal(newId,'2049');
  apply(book,'setFormControlValue',{sheetId:second,controlId:newId,checked:true});
  round(book,'legacy-caption',(b,archive)=>{
    assert.equal(control(b,id).checked,false);
    const target=drawings(b,second)[0].control;
    assert.deepEqual([target.id,target.name,target.checked],['2049','Read 1025',true]);
    const copied=Object.keys(archive).find(k=>k.endsWith('.vml')&&k!==vml);
    assert.match(text(archive,copied),/id="Read 1025" o:spid="_x0000_s2049"/u);
    assert.match(text(archive,copied),/id="Badge 1025" title="_x0000_s1025"/u);
    assert.deepEqual(archive[vml],parts[vml]);
    assert.deepEqual(archive[drawing],parts[drawing]);
  });
  mutate(parts,drawing,'spid="_x0000_s1025"','spid="_x0000_s1026"');
  const conflict=fresh(zip(parts));t.after(()=>conflict.close());
  const state=conflict.ast(),bytes=conflict.serialize(),before=conflict.historyInfo();
  assert.throws(()=>conflict.apply(command),/编号不一致/u);
  assert.equal(conflict.ast(),state);
  assert.deepEqual(conflict.historyInfo(),before);
  assert.deepEqual(conflict.serialize(),bytes);
});

test('Adding a new control leaves existing cross-sheet collisions and foreign idmap attributes intact',t=>{
  const seed=blank('overlap.xlsx',{preview:false});t.after(()=>seed.close());
  check(seed,'North');
  seed.apply({kind:'workbook.addSheet',name:'Other'});
  apply(seed,'addFormCheckbox',{sheetId:second,cell:'D2',name:'South'});
  const archive=unzipSync(seed.serialize()),files=Object.keys(archive).filter(k=>k.endsWith('.vml'));
  const south=files.find(k=>text(archive,k).includes('_x0000_s2049'));
  const north=files.find(k=>k!==south);
  const host=drawings(seed,second)[0].drawingPartPath;
  for(const path of [south,host,model(seed,second).partPath])mutate(archive,path,/2049/gu,'1025');
  mutate(archive,south,'data="2"','data="1" xmlns:test="urn:shape-data" test:source="retained"');
  const book=fresh(zip(archive));t.after(()=>book.close());
  apply(book,'addFormCheckbox',{sheetId:second,cell:'D4',name:'Added'});
  round(book,'legacy-overlap',(b,parts)=>{
    assert.deepEqual(drawings(b).map(d=>[d.control.id,d.name]),[['1025','North']]);
    assert.deepEqual(drawings(b,second).map(d=>[d.control.id,d.name]),[['1025','South'],['2049','Added']]);
    assert.deepEqual(parts[north],archive[north]);
    assert.match(text(parts,south),/data="1,2" xmlns:test="urn:shape-data" test:source="retained"/u);
    assert.match(text(parts,south),/id="_x0000_s1025"/u);
  });
});
