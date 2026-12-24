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
// Run after check-docx-table-look.mjs, using its newly created T and S files.
// node scripts/docx-checks/cell-declarations.mjs <table-look output directory>
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { tableDeclarationProbe } from '../docx-table-declarations.mjs';

const output=resolve(process.argv[2] ?? 'dist/test-results/docx-table-look');
const x=n=>'X-'+String(n).padStart(3,'0');

async function run(family) {
  const {strict,report,check,edit,sequence,value,lengths,measure,table,style,change,rev,sides,element,tag,attribute,attrString}=
    tableDeclarationProbe(output,family);
  const cell=items=>({cell:items.join('')});
  const row=items=>({row:element('trPr',items.join(''))});
  const node=(key,items=[])=>cell([element(key,items.join(''))]);
  const probe=(numbers,label,input,valid=true)=>check(numbers.map(x),label,input,valid);
  const allValues=async(numbers,place,values,required=true)=>{
    await probe(numbers,'omitted',place(undefined),!required);
    for(const token of values) await probe(numbers,token,place(token));
    await probe(numbers,'invalid',place('INVALID'),false);
  };
  const maybeVal=(key,val)=>val===undefined?tag(key):value(key,val);
  const directions=['tb','rl','lr','tbV','rlV','lrV'];
  const extended=['lrTb','tbRl','btLr','lrTbV','tbRlV','tbLrV'];
  const regionNames=['firstRow','lastRow','firstColumn','lastColumn','oddVBand','evenVBand','oddHBand','evenHBand',
    'firstRowFirstColumn','firstRowLastColumn','lastRowFirstColumn','lastRowLastColumn'];
  const region=Object.fromEntries(regionNames.map((name,i)=>[name,i%2]));
  const cellBase=[tag('cnfStyle',attrString(region)),measure('tcW'),value('gridSpan',1),...(strict?[]:[tag('hMerge')]),
    value('vMerge','restart'),tag('tcBorders'),value('shd','clear'),tag('noWrap'),tag('tcMar'),value('textDirection','tb'),
    tag('tcFitText'),value('vAlign','center'),tag('hideMark'),tag('headers')];
  const rowBase=[tag('cnfStyle',attrString(region)),value('divId',1),value('gridBefore',0),value('gridAfter',0),
    measure('wBefore'),measure('wAfter'),tag('cantSplit'),tag('trHeight',attribute('val',lengths)),tag('tblHeader'),
    measure('tblCellSpacing'),value('jc','center'),tag('hidden')];
  const width=(val,type)=>cell([tag('tcW',attrString({...val!==undefined&&{w:val},...type!==undefined&&{type}}))]);
  await probe([266],'empty',width());
  await probe([266],'width only',width(lengths));
  await probe([266],'type only',width(undefined,'dxa'));
  await probe([266],'unexpected child',node('tcW',[tag('unexpected')]),false);
  await probe([266],'unexpected attribute',cell([tag('tcW','w:unexpected="1"')]),false);
  for (const type of ['nil','pct','dxa','auto','INVALID']) await probe([266,391],'type '+type,
    width(type==='pct'?'25%':lengths,type),type!=='INVALID');
  for (const lexeme of ['0pt','1.5mm','12cm','1in','3pc','2pi','0%','100%','100.5%','-1%'])
    await probe([266,357],lexeme,width(lexeme,lexeme.endsWith('%')?'pct':'dxa'));
  for (const invalid of ['','%','1.2','12 px','one','10px']) await probe([266,357],invalid,width(invalid,'dxa'),false);
  for (const token of ['0','1250','-1','+42']) await probe([266,357],'unitless '+token,width(token,'pct'),!strict);
  await probe([266],'table and row widths',{
    ...table([measure('tblW'),measure('tblCellSpacing'),measure('tblInd'),element('tblCellMar',sides.map(measure).join(''))]),
    ...row([measure('wBefore'),measure('wAfter'),measure('tblCellSpacing')]),
    ...cell([measure('tcW'),element('tcMar',sides.map(measure).join(''))]),
  });

  const block='<w:p><w:r><w:t>Nested</w:t></w:r></w:p>';
  const nested=element('tbl',tag('tblPr')+tag('tblGrid')+element('tr',element('tc',tag('p'))));
  const grouped=[
    ['paragraph',block],['table',nested],['custom XML','<w:customXml w:element="Node">'+block+'</w:customXml>'],
    ['content control',element('sdt',element('sdtContent',block))],
    ['run group',tag('proofErr','w:type="spellStart"')+block+tag('proofErr','w:type="spellEnd"')],
    ['altChunk',tag('altChunk')],
  ];
  // The nested group in CT_Tc is nullable, even though its outer use has minOccurs=1.
  await probe([267],'empty',{cellBody:''});
  for(const [label,body] of grouped) await probe([267],label,{cellBody:body,cellId:'Header1'});
  await probe([267],'mixed', {cellBody:tag('tcPr')+block+nested+block});
  await probe([267],'duplicate tcPr',{cellBody:tag('tcPr')+tag('tcPr')+block},false);
  await probe([267],'late tcPr',{cellBody:block+tag('tcPr')},false);
  await probe([267],'unexpected',{cellBody:tag('unexpected')},false);
  await sequence([x(268)],items=>node('tcBorders',items),[...sides,'insideH','insideV','tl2br','tr2bl'].map(s=>value(s,'single')));
  await sequence([x(269)],items=>node('tcMar',items),sides.map(measure));
  if(strict) {
    await probe([268],'legacy left',node('tcBorders',[value('left','single')]),false);
    await probe([269],'legacy right',node('tcMar',[measure('right')]),false);
    await probe([271],'legacy hMerge',cell([tag('hMerge')]),false);
  }
  await sequence([x(271)],cell,cellBase);
  for(const [id,changeId,key,place,base] of [[270,272,'tcPr',cell,cellBase],[281,283,'trPr',row,rowBase]]) {
    const entry=change(key,element(key,base.join('')),rev);
    await probe([id],'empty',place([]));
    await probe([id],'with change',place([...base,entry]));
    await probe([id],'change first',place([entry,...base]),false);
    await probe([id],'duplicate change',place([entry,entry]),false);
    await probe([id],'unexpected',place([tag('unexpected')]),false);
    await probe([changeId],'one snapshot',place([entry]));
    await probe([changeId],'two snapshots',place([change(key,tag(key)+tag(key),rev)]),false);
    await probe([changeId],'no snapshot',place([change(key,'',rev)]),false);
    await probe([changeId],'recursive',place([change(key,element(key,entry),rev)]),false);
    for(const required of rev.split(' ')) await probe([changeId],'missing '+required.split('=')[0],
      place([change(key,tag(key),rev.replace(required,''))]),false);
  }
  const markup=['cellIns','cellDel','cellMerge'].map(name=>tag(name,rev));
  for(const candidate of markup) {
    await probe([273,412],candidate,cell([...cellBase,candidate]));
    await probe([273,412],'duplicate '+candidate,cell([candidate,candidate]),false);
    await probe([273],'change snapshot '+candidate,cell([change('tcPr',element('tcPr',candidate),rev)]));
  }
  await probe([273,412],'none',cell([]));
  await probe([273,412],'conflicting',cell(markup),false);
  await probe([273,412],'misplaced',cell([markup[0],tag('shd','w:val="clear"')]),false);
  for(const field of ['vMerge','vMergeOrig']){
    const placed=token=>cell([tag('cellMerge',rev+(token?' '+attribute(field,token):''))]);
    await allValues([33,300],placed,['cont','rest'],false);
  }
  for(const token of rev.split(' ')) await probe([33],'missing '+token.split('=')[0],cell([tag('cellMerge',rev.replace(token,''))]),false);
  await probe([33],'both attributes',cell([tag('cellMerge',rev+' w:vMerge="rest" w:vMergeOrig="cont"')]));
  await probe([282],'empty',row([]));
  await probe([282],'all',row(rowBase));
  await probe([282],'out of schema listing order',row([...rowBase].reverse()));
  for (const item of rowBase) await probe([282],'repeated choice '+item,row([item,item]));
  await probe([282],'unknown choice',row([tag('unknown')]),false);
  const additions=[tag('ins',rev),tag('del',rev),change('trPr',tag('trPr'),rev)];
  await probe([281],'ins del change',row([...rowBase,...additions]));
  for(const item of additions) await probe([281],'duplicate '+item,row([item,item]),false);
  await probe([281],'reverse',row([...additions].reverse()),false);
  const rules=['auto','exact','atLeast'];
  await allValues([120,337],v=>row([tag('trHeight',v?attribute('hRule',v):'')]),rules,false);
  await probe([120],'explicit',row([tag('trHeight','w:val="'+lengths+'" w:hRule="exact"')]));
  await probe([120],'bad height',row([value('trHeight','bad')]),false);
  await probe([120],'unexpected',row([element('trHeight',tag('unexpected'))]),false);
  for(const place of [row,cell]) {
    await probe([36],'empty',place([tag('cnfStyle')]));
    await probe([36],'all flags',place([tag('cnfStyle',attrString(region))]));
    for(const name of regionNames) await probe([36],'invalid '+name,place([tag('cnfStyle',attribute(name,'x'))]),false);
    await probe([36],'unexpected',place([element('cnfStyle',tag('unexpected'))]),false);
  }
  for(const bits of ['000000000000','111111111111','010101010101','11111111111','1000000000000','11111111111x'])
    await probe(strict?[36]:[36,307],bits,cell([value('cnfStyle',bits)]),!strict&&/^[01]{12}$/u.test(bits));
  const header=value('header','Header1');
  for(const count of [0,1,3]) await probe([119],String(count),node('headers',Array(count).fill(header)));
  await probe([119],'no header ID',node('headers',[tag('header')]),false);
  await probe([119],'unexpected',node('headers',[tag('unexpected')]),false);
  await allValues([126,345],v=>table([maybeVal('jc',v)]),strict?['start','center','end']:['start','left','center','right','end']);
  if(strict) await probe([126,345],'physical right',table([value('jc','right')]),false);
  await allValues([276,393],v=>cell([maybeVal('textDirection',v)]),strict?directions:[...directions,...extended]);
  if(strict) for(const v of extended) await probe([276,393],'long '+v,cell([value('textDirection',v)]),false);
  await allValues([294,405],v=>cell([maybeVal('vAlign',v)]),['top','center','both','bottom']);
  await allValues([292,358],v=>cell([maybeVal('vMerge',v)]),['continue','restart'],false);
  if(!strict) await allValues([116,358],v=>cell([maybeVal('hMerge',v)]),['continue','restart'],false);
  const patterns='nil clear solid horzStripe vertStripe reverseDiagStripe diagStripe horzCross diagCross thinHorzStripe thinVertStripe thinReverseDiagStripe thinDiagStripe thinHorzCross thinDiagCross pct5 pct10 pct12 pct15 pct20 pct25 pct30 pct35 pct37 pct40 pct45 pct50 pct55 pct60 pct62 pct65 pct70 pct75 pct80 pct85 pct87 pct90 pct95'.split(' ');
  await allValues([231,379],v=>cell([maybeVal('shd',v)]),patterns);
  await allValues([388],v=>table([tag('tblLayout',v?attribute('type',v):'')]),['fixed','autofit'],false);
  await allValues([389],v=>table([maybeVal('tblOverlap',v)]),['never','overlap']);
  const slots='wholeTable firstRow lastRow firstCol lastCol band1Vert band2Vert band1Horz band2Horz neCell nwCell seCell swCell'.split(' ');
  await allValues([390],v=>({condition:tag('tblStylePr',v?attribute('type',v):'')}),slots);
  const firstCell=t=>t.rows[0].cells[0];
  const metadata={revisionAuthor:'Test',revisionDate:'2026-12-16T01:00:00Z'};
  const setCell=(s,t,properties)=>s.apply({kind:'word.setTableCellProperties',tableId:t.id,cellId:firstCell(t).id,properties,...metadata});
  const setTable=(s,t,properties)=>s.apply({kind:'word.setTableProperties',tableId:t.id,properties});
  const edits=(ids,label,...args)=>edit(label,ids.map(x),...args);
  const borders={top:{style:'single',color:'#225577',size:1},diagonalDown:{style:'single',color:'#112233'}};
  await edits([266,267,268,269,270,271,272,276,294,393,405,231,379,357,391],'cell-format',
    {cellId:'Header1',...cell([measure('tcW'),value('textDirection','tb'),value('vAlign','both')])},
    (s,t)=>{
      assert.equal(firstCell(t).verticalAlign,'both');
      s.apply({kind:'word.setTrackChanges',enabled:true});
      setCell(s,t,{width:{type:'percent',value:37.5},verticalAlign:'center',textDirection:'tbRl',
        margins:{left:5.25,right:7},borders,shading:{pattern:'clear',fill:'#BBCCEE'}});
    },(t,xml)=>{
      const c=firstCell(t);
      assert.deepEqual(c.width,{type:'percent',value:37.5});
      assert.equal(c.textDirection,strict?'rl':'tbRl');
      assert.equal(c.verticalAlign,'center');
      assert.equal(c.margins.left,5.25);
      assert.equal(c.borders.diagonalDown.color,'#112233');
      assert.equal(c.shading.fill,'#BBCCEE');
      assert.match(xml,/<w:tcPrChange\b[^>]*><w:tcPr>.*?<w:vAlign w:val="both"/su);
      assert.match(xml,/w:id="Header1"/u);
      return {width:c.width,verticalAlign:c.verticalAlign,textDirection:c.textDirection,margins:c.margins,borders:c.borders,fill:c.shading.fill};
    });
  for(const [idx,direction] of extended.entries()) {
    await edits([276,393],'cell-direction-'+direction,{},(s,t)=>setCell(s,t,{textDirection:direction}),
      t=>{
        const token=firstCell(t).textDirection;
        assert.equal(token,strict?directions[idx]:direction);
        return token;
      });
  }
  for(const rtl of [false,true]) await edits([126,345,388],'table-alignment-'+(rtl?'rtl':'ltr'),
    table([...(rtl?[tag('bidiVisual')]:[]),value('jc',rtl?'end':'start'),tag('tblLayout','w:type="fixed"')]),
    (s,t)=>{
      assert.equal(t.alignment,'left');
      setTable(s,t,{alignment:'right',layout:'autofit'});
    },(t,xml)=>{
      assert.equal(t.alignment,'right');
      assert.equal(t.layout,'autofit');
      const jc=xml.match(/<w:tblPr>.*?<w:jc w:val="(\w+)"/su)[1];
      assert.equal(jc,strict?(rtl?'start':'end'):'right');
      return {jc,alignment:t.alignment,layout:t.layout};
    });
  await edits([281,282,283,120,337,36,...(strict?[]:[307])],'row-height',
    row([tag('cnfStyle',strict?'w:firstRow="1"':'w:val="100000000000"'),tag('trHeight','w:hRule="auto" w:val="'+lengths+'"')]),
    (s,t)=>{
      assert.equal(t.rows[0].conditionalRegion.flags.firstRow,true);
      s.apply({kind:'word.setTrackChanges',enabled:true});
      s.apply({kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[0].id,
        properties:{height:21.5,heightRule:'exact',cantSplit:true},...metadata});
    },(t,xml)=>{
      const r=t.rows[0];
      assert.equal(r.height,21.5);
      assert.equal(r.heightRule,'exact');
      assert.equal(r.conditionalRegion.flags.firstRow,true);
      assert.match(xml,/<w:trPrChange\b[^>]*><w:trPr>.*?<w:trHeight\b/su);
      return {height:r.height,rule:r.heightRule,flags:r.conditionalRegion.flags};
    });
  const retained=[...(strict?[]:[value('hMerge','restart')]),element('headers',header),
    tag('cellMerge',rev+' w:vMerge="cont" w:vMergeOrig="rest"')];
  await edits([273,412,33,300,119,...(strict?[]:[116])],'cell-markup',cell(retained),
    (s,t)=>setCell(s,t,{verticalAlign:'bottom'}),(t,xml)=>{
      const tcPr=xml.match(/<w:tcPr>.*?<\/w:tcPr>/su)[0];
      assert.equal(firstCell(t).verticalAlign,'bottom');
      assert.match(tcPr,/<w:vAlign w:val="bottom"\/>.*<w:headers>.*<w:cellMerge\b/su);
      for(const token of retained) assert.ok(tcPr.includes(token),token);
      return tcPr;
    });
  await edits([292,358],'vertical-merge',{},(s,t)=>{
    const two=t.rows.slice(0,2).map(r=>r.cells[0].id);
    s.apply({kind:'word.mergeTableCells',tableId:t.id,cellIds:two,startCellId:two[0],endCellId:two[1]});
  },t=>{
    const values=t.rows.slice(0,2).map(r=>r.cells[0].verticalMerge);
    assert.deepEqual(values,['restart','continue']);
    return values;
  });
  await edits([389],'clear-overlap',table([tag('tblpPr','w:horzAnchor="page"'),value('tblOverlap','never')]),
    (s,t)=>s.apply({kind:'word.positionTable',tableId:t.id,position:null}),
    (t,xml)=>{
      assert.equal(t.floatingPosition,undefined);
      assert.doesNotMatch(xml,/<w:tblOverlap\b/u);
      return {inline:true};
    });
  await edits([390],'remove-conditional-style',style([element('tcPr',tag('shd','w:val="clear" w:fill="BB2266"'))]),
    (s,t)=>{
      assert.equal(firstCell(t).shading.fill,'#BB2266');
      setTable(s,t,{styleId:null});
    },t=>{
      assert.equal(firstCell(t).shading?.fill,undefined);
      return {styleRemoved:true};
    });
  const ids=[...new Set(report.cases.flatMap(c=>c.id))].sort();
  for(const id of ids) {
    assert.ok(report.cases.some(c=>c.id.includes(id)&&c.valid),id+' positive');
    assert.ok(report.cases.some(c=>c.id.includes(id)&&!c.valid),id+' negative');
    assert.ok(report.edits.some(e=>e.ids.includes(id)),id+' targeted edit');
  }
  writeFileSync(join(output,'cell-cases-'+family+'.json'),JSON.stringify({...report,ids},null,2)+'\n');
  console.log(family,report.cases.length,'cell declarations,',report.edits.length,'edits verified',ids.length,'IDs');
}
for(const family of ['strict','transitional']) await run(family);
