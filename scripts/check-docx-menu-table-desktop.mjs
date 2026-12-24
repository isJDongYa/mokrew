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
// Trigger actual macOS table menu entries on working copies. The menu state
// reported from the desktop process is used only for assertions.
import assert from 'node:assert/strict';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {launch,ribbonFixtures,cell,member,prose,appearance,signature,pop,splitSubmit,formValues} from './check-docx-table-ribbon-desktop.mjs';
import {tables,texts,para,q,tab,item,checkAuto,checkDistribute} from './check-docx-table-surface-desktop.mjs';
export {ribbonFixtures};
const ops={
  Left:[239,'插入','在左侧插入列',2,2],
  Right:[240,'插入','在右侧插入列',4,2],
  Above:[241,'插入','在上方插入行',1,0],
  Below:[242,'插入','在下方插入行',8,2],
  Drop:[244,'删除','表格',2,2],
  DropColumn:[245,'删除','列',2,2],
  DropRow:[246,'删除','行',2,2],
  SplitRow:[252,'拆分表格','按行拆分',4,2],
  SplitMerged:[113,'拆分表格','按列拆分',4,2],
  SplitColumn:[253,'拆分表格','按列拆分',1,1],
};
const sections=['插入','删除','选择','拆分表格','自动调整','快速计算','表格工具'];
const enabled=entries=>entries.filter(row=>row.enabled).map(row=>row.route.at(-1));
async function titleMenu(c,d,rows){
  const title=para(d.original.blocks.find(p=>p.type==='paragraph'&&p.text.length>=5));
  await d.clickGlyph(title,2);await d.select(title,title,2,5,true);await d.idle();
  const items=await c.until(()=>rows('插入').length===6&&rows('插入'),'table menu at title');
  const state=Object.fromEntries(sections.map(group=>[group,rows(group)]));
  d.note('title',{state,text:await c.evaluate('getSelection().toString()')});
  assert.deepEqual(enabled(items),['表格…']);
  for(const group of sections.slice(1,-1))assert.deepEqual(enabled(state[group]),[],group);
  return state;
}
export async function checkNativeTable(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,mode=key.substring('nativeGrid'.length);
  if(['Draw','Rectangle','Diagonal','Headers','Guides','Properties'].includes(mode)){
    const {gridTools}=await import('./check-docx-grid-tools-desktop.mjs');
    return gridTools(c,mode);
  }
  if(mode==='Fit'||mode==='Distribute'){
    const ids=mode==='Fit'?{'UI-B060':259,'UI-B061':260}:{'UI-B063':262,'UI-B064':263};
    return runNativeMenu(c,key,(press,rows)=>(mode==='Fit'?checkAuto:checkDistribute)({...c,
      tableMenu:{press,title:d=>titleMenu(c,d,rows)},
      passed:id=>{assert.ok(ids[id]);c.passed('UI-N'+ids[id])},
    }));
  }
  const d=await (['SplitColumn','Merge','Split','Shift','ShiftDown','ShiftDrop','ShiftUp'].includes(mode)?launch(c,31,1):launch(c,8));
  const t=await d.table(),source=texts(t),start=(await d.status()).cursor;
  const ids=[];
  await runNativeMenu(c,key,async(press,rows)=>{
    await titleMenu(c,d,rows);
    if(mode==='Status'){
      for(const group of ['插入','删除','选择','拆分表格'])await press(group,'dismiss');
      const look=async(label,r,col)=>{
        await d.choose(r,col);
        await c.until(()=>enabled(rows('删除')).length===4,'available table commands');
        const state=Object.fromEntries(sections.map(group=>[group,rows(group)]));
        d.note(label,{state});await c.shot(label);
        assert.equal(enabled(state.插入).length,6);
        assert.deepEqual(enabled(state.删除),['表格','列','行','单元格…']);
        assert.deepEqual(enabled(state.选择),['表格','列','行','单元格']);
        assert.deepEqual(enabled(state.拆分表格),['按行拆分','按列拆分']);
        const before=await d.cursor();
        for(const group of ['插入','删除','选择','拆分表格'])await press(group,'dismiss');
        await d.idle();assert.deepEqual(await d.cursor(),before);
      };
      await look('ordinary',2,2);await look('merged',4,2);
      await d.choose(2,3);
      await c.until(()=>!enabled(rows('拆分表格')).includes('按列拆分'),'reject split through the horizontal span');
      d.note('crossing-span',{state:rows('拆分表格')});
      assert.equal((await d.status()).cursor,start);
      assert.equal(signature(await d.word()),signature(d.original));
      ids.push(107,108,113);
    }else if(mode==='Select'){
      const choose=async(label,r,col,expected)=>{
        const selector=await d.choose(r,col);
        if(label==='单元格'){
          await d.select(selector,selector,1,3,true);await d.idle();
          assert.deepEqual(await d.selected(),[]);assert.equal(await c.evaluate('getSelection().toString()'),source[r][col].slice(1,3));
        }
        await press('选择',label);await c.until(async()=>(await d.selected()).length>0,label+' range');
        const cells=await d.selected();d.note('select-'+label,{cells});assert.deepEqual(cells,expected);
        await d.right(selector);assert.deepEqual(await d.selected(),expected);await c.shot('selected-'+label+'-'+r);
        await d.press('Escape');await d.idle();
        assert.deepEqual(await d.selected(),expected);
        await d.clickGlyph(para(d.original.blocks.find(p=>p.type==='paragraph'&&p.text)),2);await d.idle();
        assert.deepEqual(await d.selected(),[]);
      };
      await choose('表格',2,2,source.flat().filter(Boolean));
      await choose('列',2,2,source.map(r=>r[2]));
      await choose('行',2,2,source[2]);
      await choose('行',3,2,source[3].filter(Boolean));
      await choose('单元格',2,2,[source[2][2]]);
      await choose('单元格',4,2,[source[4][2]]);
      assert.equal((await d.status()).cursor,start);assert.equal(signature(await d.word()),signature(d.original));
      ids.push(109,248,249,250,251);
    }else if(mode==='Create'){
      const p=d.original.blocks[3];
      await d.clickGlyph(para(p),p.text.length);await d.idle();
      const at=await d.cursor();d.note('after-heading',{at,pid:p.id});
      assert.equal(at?.id,p.id);assert.equal(at.offset,p.text.length);
      await d.run('new-blank',()=>d.press('Enter','Enter',13));
      const blank=(await d.word()).blocks[4];assert.equal(blank.text,'');
      await d.click(para(blank));await press('插入','表格…');
      const picker='.word-table-picker button[aria-label="3 行 × 2 列"]';
      await d.observe(picker);await c.shot('N238-picker');
      await d.run('N238',()=>d.click(picker),async (table,result,w)=>{
        assert.deepEqual(texts(table),[['',''],['',''],['','']]);
        assert.equal(result.cursor?.id,member(table,0,0).blocks[0].id);
        const next=w.blocks[w.blocks.indexOf(table)+1];
        assert.equal(next.type,'paragraph');assert.equal(next.text,d.original.blocks[4].text);
        await d.clickGlyph(para(next),2);assert.equal((await d.cursor()).id,next.id);
      });
      const after=await d.word(),tail=after.blocks[after.blocks.indexOf(d.get(after))+1];
      await d.clickGlyph(para(tail),2);
      await d.run('type-after',()=>d.typing('表后仍可输入'),(_,__,w)=>{
        assert.equal(w.blocks.find(b=>b.id===tail.id).text,tail.text.slice(0,2)+'表后仍可输入'+tail.text.slice(2));
      });
      await d.save('N238');ids.push(238);
    }else if(mode==='Convert'){
      const delimiter='tab';
      const data=[['甲','','丙'],['丁',' 戊 ','己']];
      const content=data.map(r=>r.join('\t'));
      await c.until(()=>enabled(rows('转换')).includes('文本转换成表格…'),'conversion available in body text');
      assert.deepEqual(enabled(rows('转换')),['文本转换成表格…']);
      const selectors=[4,5].map(i=>para(d.original.blocks[i]));
      for(let i=0;i<2;i++){
        const p=selectors[i],text=d.original.blocks[i+4].text;
        await d.clickGlyph(p,1);await d.select(p,p,0,text.length);
        await d.run('source-'+i,()=>d.typing(content[i]));
      }
      const range=async()=>{
        await d.clickGlyph(selectors[0],1);await d.select(selectors[0],selectors[1],0,content[1].length);await d.idle();
      };
      const before=await d.word(),start=signature(before);
      const target=()=>c.evaluate('(()=>{const s=getSelection();return {text:s.toString(),a:s.anchorNode?.parentElement?.closest("[data-paragraph]")?.dataset.paragraph,f:s.focusNode?.parentElement?.closest("[data-paragraph]")?.dataset.paragraph}})()');
      await range();const originalTarget=await target();
      const open=async()=>{
        await range();await press('转换','文本转换成表格…');await d.observe(splitSubmit);
        const preview=pop+'.word-table-conversion-preview';
        await d.observe(preview+' strong');await formValues(c,{0:delimiter});
        const state=await c.evaluate('(()=>{const p='+q(preview)+';return {label:p.querySelector("strong").textContent,empty:p.querySelector("div")?.textContent,grid:Array.from(p.querySelector("table").rows,row=>Array.from(row.cells,cell=>cell.hasAttribute("aria-label")?"":cell.textContent))}})()');
        d.note('convert-preview',{state,delimiter});
        assert.deepEqual(state.grid,data);
        assert.equal(state.label,'2 行 × '+data[0].length+' 列');
        if(delimiter!=='paragraph')assert.equal(state.empty,'保留 1 个空单元格');
      };
      await open();await d.press('Escape','Escape',27);await d.idle();
      assert.equal(signature(await d.word()),start);
      d.note('restored-text-range',{originalTarget,current:await target()});assert.deepEqual(await target(),originalTarget);
      await open();await c.shot('N264-preview');
      await d.run('N264',()=>d.click(splitSubmit),async(table,_result,w)=>{
        assert.deepEqual(texts(table),data);assert.equal(w.blocks[4],table);
        assert.deepEqual(texts(tables(w)[1]),source);
        for(let i=0;i<2;i++){
          const first=member(table,i,0).blocks[0],old=before.blocks[4+i];
          d.note('formatted-first-'+i,{from:appearance(old),to:appearance(first)});
          assert.equal(first.runs[0].bold,old.runs[0].bold);
          assert.equal(first.runs[0].fontSize,old.runs[0].fontSize);
        }
      });
      await d.save('N264',1,0);await d.edit();
      const base=await d.word();
      const back=async()=>{
        await d.choose(1,1);await press('选择','表格');
        await c.until(async()=>(await d.selected()).length===6,'whole table selected');
        await c.until(()=>enabled(rows('转换')).includes('表格转换成文本…'),'table to text');
        assert.deepEqual(enabled(rows('转换')),['表格转换成文本…']);
        await press('转换','表格转换成文本…');await d.observe(splitSubmit);await formValues(c,{0:'tab'});
      };
      await back();await d.press('Escape','Escape',27);await d.idle();
      assert.equal(signature(await d.word()),signature(base));
      const selected=await d.selected();d.note('restored-cell-range',{selected});
      assert.equal(selected.length,data.flat().length);
      await back();await c.shot('N265-preview');
      await d.run('N265',()=>d.click(splitSubmit),async(_t,_result,w)=>{
        assert.deepEqual(w.blocks.slice(4,6).map(p=>p.text),content);
        assert.deepEqual(texts(tables(w)[0]),source);
      });
      await d.save('N265',1,0);
      assert.deepEqual((await d.word()).blocks.slice(4,6).map(p=>p.text),content);
      ids.push(120,264,265);
    }else if(mode==='Layout'||mode==='Narrow'||mode==='Transpose'||mode==='PlainGrid'){
      const data=mode==='PlainGrid'?[['A','B','C','D'],['E','F','G','H']]:[['A','B','C'],['D','E','F']];
      await d.choose(8,2);
      assert.equal(enabled(rows('自动调整')).includes('行列互换'),false);
      const heading=d.original.blocks.find(p=>p.type==='paragraph'&&p.text);
      await d.clickGlyph(para(heading),heading.text.length);
      await d.clip.write({'text/plain':data.map(row=>row.join('\t')).join('\n')});await d.click(tab('home'));
      const seeded=await d.run('matrix',()=>d.tool('粘贴为表格'));
      assert.deepEqual(texts(seeded),data);
      await d.save('matrix',1,1);await d.edit();
      const basis=await d.word();
      await d.choose(1,1);
      if(mode==='Layout'||mode==='Narrow'){
        await c.until(()=>enabled(rows('自动调整')).includes('行列互换'),'transpose available in single cell');
        const fit=rows('自动调整');
        assert.deepEqual(enabled(fit),['表格自动布局','根据窗口调整表格','根据内容调整表格','行列互换']);
        await d.drag(0,0,1,2,6);
        await c.until(()=>enabled(rows('自动调整')).includes('平均分布各行'),'multiple selection');
        const region=rows('自动调整');
        assert.deepEqual(enabled(region),['表格自动布局','根据窗口调整表格','根据内容调整表格','行列互换','平均分布各行','平均分布各列']);
        const geometry=()=>c.evaluate('(()=>{const t=document.querySelector(".document-body table[data-word-table]"),p=t.closest(".office-page"),s=getComputedStyle(p);return {w:t.getBoundingClientRect().width,area:p.getBoundingClientRect().width-parseFloat(s.paddingLeft)-parseFloat(s.paddingRight),columns:[...t.rows[0].cells].map(c=>c.getBoundingClientRect().width)}})()');
        const before=await geometry();
        await press('自动调整','dismiss');await d.idle();
        assert.deepEqual(await d.selected(),data.flat());
        assert.deepEqual(await geometry(),before);assert.equal(signature(await d.word()),signature(basis));
        await press('自动调整','表格自动布局');
        await d.observe(item('根据窗口调整'));await d.observe(item('根据内容调整'));await c.shot('N258-dropdown');
        await d.press('Escape');await d.idle();assert.equal(signature(await d.word()),signature(basis));
        await d.choose(1,1);
        if(mode==='Layout')await press('自动调整','表格自动布局');
        const fitted=await d.run('N258',()=>mode==='Narrow'?press('自动调整','根据窗口调整表格'):d.click(item('根据窗口调整')));
        const after=await geometry();d.note('fit-window',{before,after,fit,region});
        assert.ok(after.w>before.w+20);assert.ok(Math.abs(after.w-after.area)<2);
        assert.ok(after.columns.every((x,i)=>Math.abs(x/after.w-before.columns[i]/before.w)<.01));
        assert.equal(fitted.width.type,'percent');assert.equal(fitted.width.value,100);
        assert.deepEqual(texts(fitted),data);
        await d.save('N258');if(mode==='Narrow')ids.push(259);else ids.push(116,258);
      }else if(mode==='Transpose'){
        await d.drag(0,0,1,2,6);await press('自动调整','行列互换');await d.observe(d.modal);await c.shot('N261-preview');
        const next=await d.run('N261',()=>d.submit());
        assert.deepEqual(texts(next),[['A','D'],['B','E'],['C','F']]);
        await d.save('N261');ids.push(261);
      }else{
        await d.choose(1,0);assert.equal(enabled(rows('拆分表格')).includes('按列拆分'),false);
        await d.choose(1,2);
        await d.run('B058',()=>press('拆分表格','按列拆分'),(left,_result,w)=>{
          assert.deepEqual(texts(left),[['A','B'],['E','F']]);
          assert.deepEqual(texts(tables(w)[1]),[['C','D'],['G','H']]);
          assert.deepEqual(texts(tables(w)[2]),source);
        });
        await d.save('B058');ids.push('UI-B058');
      }
    }else if(['Quick','Average','Maximum','Minimum','Formula'].includes(mode)){
      const data=[['编号','测量','邻列'],['甲','2','101'],['乙','4','102'],['丙','9','103'],['合计','','']];
      const title=d.original.blocks.find(p=>p.type==='paragraph'&&p.text);
      await d.clickGlyph(para(title),title.text.length);
      await d.clip.write({'text/plain':data.map(r=>r.join('\t')).join('\n')});
      await d.click(tab('home'));
      const seeded=await d.run('values',()=>d.tool('粘贴为表格'));
      assert.deepEqual(texts(seeded),data);
      await d.save('values',4,1);await d.edit();
      const verify=async(result,formula)=>{
        const w=await d.word(),grid=d.get(w),id=member(grid,4,1).blocks[0].id;
        const field=w.fields.find(f=>f.paragraphId===id&&f.instruction.startsWith('='));
        d.note('formula',{instruction:field?.instruction,value:field?.result,position:id});
        assert.ok(field?.instruction.includes(formula));assert.equal(field.result,result);
        assert.equal(await c.evaluate(q(cell(grid,4,1))+'.textContent'),result);
        assert.deepEqual(texts(grid),data.map((r,i)=>i===4?[r[0],result,'']:r));
        return field;
      };
      if(mode==='Formula'){
        await d.choose(4,1);await press('表格工具','公式…');await d.observe(splitSubmit);
        assert.equal(await c.evaluate(q(pop+'input')+'.value'),'=SUM(ABOVE)');
        await formValues(c,{1:'0.00',2:'SUM'});
        assert.match(await c.evaluate(q(pop+'output')+'.textContent'),/B1:B4 → B5.*15\.00/);
        await c.shot('N114-preview');await d.run('N114',()=>d.click(splitSubmit));
        await verify('15.00','SUM(ABOVE)');
        const src=await d.choose(1,1);assert.equal(await d.select(src,src,0,1),'2');
        await d.run('N114-source',()=>d.typing('7'));data[1][1]='7';
        if(texts(await d.table())[4][1]==='15.00'){
          const field=await verify('15.00','SUM(ABOVE)');
          await d.choose(4,1);await d.click(tab('reference'));await d.tool('更新选定域');
          await d.observe(splitSubmit);await formValues(c,{0:field.id});
          assert.match(await c.evaluate(q(pop+'select')+'.selectedOptions[0].textContent'),/SUM\(ABOVE\)/);
          await c.shot('N114-update');await d.run('N114-update',()=>d.click(splitSubmit));
        }
        await verify('20.00','SUM(ABOVE)');
        await d.save('N114',4,1);await verify('20.00','SUM(ABOVE)');ids.push(114);
      }else{
        const [id,label,op,result]={
          Quick:[254,'求和','SUM','15'],Average:[255,'平均值','AVERAGE','5'],
          Maximum:[256,'最大值','MAX','9'],Minimum:[257,'最小值','MIN','2'],
        }[mode];
        await d.drag(1,1,3,1,3);assert.deepEqual(await d.selected(),['2','4','9']);
        await c.until(()=>enabled(rows('快速计算')).length===4,'all aggregate operations enabled');
        assert.deepEqual(enabled(rows('快速计算')),['求和','平均值','最大值','最小值']);
        await c.shot('N'+id+'-selection');
        await d.run('N'+id,()=>press('快速计算',label));
        await verify(result,op+'(B2:B4)');await d.save('N'+id,4,1);await verify(result,op+'(B2:B4)');
        await d.edit();await titleMenu(c,d,rows);
        ids.push(id,115);
      }
    }else if(mode==='Merge'){
      assert.equal(enabled(rows('表格工具')).includes('合并单元格'),false);
      const width=selector=>c.evaluate(q(selector)+'.closest("td").getBoundingClientRect().width');
      await d.drag(1,0,1,1,2);await c.shot('N111-range');
      const before=await width(cell(t,1,0))+await width(cell(t,1,1));
      await d.run('N111',()=>press('表格工具','合并单元格'),async(after,result)=>{
        const lead=member(after,1,0);assert.equal(lead.colSpan,2);
        assert.deepEqual(lead.blocks.map(b=>b.text),source[1].slice(0,2));
        const measured=await width(cell(after,1,0));
        d.note('merged-width',{before,measured});
        assert.ok(Math.abs(before-measured)<1);
        assert.ok(lead.blocks.some(p=>p.id===result.cursor.id));
        assert.equal(texts(after)[1][1],source[1][2]);
      });
      await d.save('N111',1,0);ids.push(111);
    }else if(mode==='Split'){
      assert.equal(enabled(rows('表格工具')).includes('拆分单元格…'),false);
      await d.choose(1,1);await press('表格工具','拆分单元格…');await d.observe(splitSubmit+':enabled');
      const preview=()=>c.evaluate(q(pop.trim())+'.textContent');
      const set=async(cols,rs)=>c.evaluate('Array.from(document.querySelectorAll("'+pop+'input[type=number]"),(el,i)=>{el.value=['+cols+','+rs+'][i];el.dispatchEvent(new Event("input",{bubbles:true}))})');
      await set(0,2);await d.observe(splitSubmit+':disabled');
      assert.match(await preview(),/至少拆成两个单元格/);await c.shot('N112-invalid');
      await set(2,1);await d.observe(splitSubmit+':enabled');
      assert.match(await preview(),/1 行 × 2 列，原文字保留在左上格/);await c.shot('N112-preview');
      await d.run('N112',()=>d.click(splitSubmit),async after=>{
        const expected=source.map(r=>r.slice());expected[1].splice(2,0,'');
        assert.deepEqual(texts(after),expected);
        assert.equal(after.columnWidths.length,4);
        assert.equal(after.columnWidths[1]+after.columnWidths[2],t.columnWidths[1]);
        assert.equal(member(after,0,1).colSpan,2);
      });
      await d.save('N112',1,1);ids.push(112);
    }else if(mode.startsWith('Shift')){
      const isInsert=mode==='Shift'||mode==='ShiftDown',id=isInsert?'N243':'N247',group=isInsert?'插入':'删除';
      let formCount=0;
      const directions=isInsert?['insertRight','insertDown']:['deleteLeft','deleteUp'];
      const open=async direction=>{
        await d.choose(1,1);await press(group,'单元格…');await d.observe(d.modal);
        assert.equal(await c.evaluate(q(d.modal+' [name=direction]')+'.value'),directions[0]);
        await d.fill('direction',direction);await c.shot(id+'-'+direction+'-'+(await d.status()).cursor+'-'+(++formCount));
      };
      await open(directions[1]);await d.cancel();assert.equal(signature(await d.word()),signature(d.original));
      assert.equal((await d.status()).cursor,start);
      const dir=directions[mode==='ShiftDown'||mode==='ShiftUp'?1:0];
      await open(dir);
      const expected=source.map(r=>r.slice());
      if(dir==='insertRight')expected.forEach((r,i)=>r.splice(i===1?1:r.length,0,''));
      if(dir==='insertDown'){
        expected.push(source[0].map((_,c)=>c===1?source.at(-1)[1]:''));
        for(let i=2;i<source.length;i++)expected[i][1]=source[i-1][1];
        expected[1][1]='';
      }
      if(dir==='deleteUp'){
        for(let i=1;i<source.length-1;i++)expected[i][1]=source[i+1][1];
        expected.at(-1)[1]='';
      }
      if(dir==='deleteLeft'){expected[1].splice(1,1);expected[1].push('')}
      await d.run(id+'-'+dir,()=>d.submit(),after=>{
        assert.deepEqual(texts(after),expected);
        const total=cols=>cols.reduce((sum,v)=>sum+Math.round(v*20),0);
        assert.equal(total(after.columnWidths),total(t.columnWidths));
      });
      await d.save(id+'-'+dir,1,1);
      ids.push(isInsert?243:247);
    }else if(ops[mode]){
      const [id,group,title,r,col]=ops[mode],name='N'+id;
      await d.choose(r,col);await c.shot(name+'-before');
      await d.run(name,()=>press(group,title),async(after,result,w)=>{
        assert.deepEqual(prose(w).filter(Boolean),prose(d.original).filter(Boolean));
        const next=after&&texts(after);
        switch(mode){
          case 'Left':
            assert.deepEqual(next,source.map(row=>[...row.slice(0,2),'',...row.slice(2)]));
            assert.equal(member(after,4,3).colSpan,2);break;
          case 'Right':
            assert.deepEqual(next,source.map(row=>[...row,'','']));
            assert.equal(member(after,4,2).colSpan,2);assert.equal(member(after,4,3).gridColumnIndex,4);assert.equal(member(after,4,4).gridColumnIndex,5);break;
          case 'Above':
            assert.deepEqual(next,[source[0],['','','',''],...source.slice(1)]);
            assert.deepEqual(after.rows.map((row,i)=>row.repeatHeader?i:null).filter(i=>i!==null),[0]);break;
          case 'Below': {
            assert.deepEqual(next,[...source,['','','','']]);
            const style=row=>row.cells.map(({width,borders,shading,verticalAlign,margins})=>({width,borders,shading,verticalAlign,margins}));
            // The handbook uses a banded style, so the new odd row follows
            // the preceding odd band while the adjacent even row stays clear.
            assert.deepEqual(style(after.rows[9]),style(t.rows[7]));
            assert.deepEqual(style(after.rows[8]),style(t.rows[8]));
            assert.equal(after.rows[9].cells[0].shading?.fill,'#D3DFEE');
            d.note('last-band',{odd:style(after.rows[9]),even:style(after.rows[8])});
            assert.equal(w.blocks[w.blocks.indexOf(after)+1].type,'paragraph');
            const p=cell(after,9,2);await d.show(p,'added-row');await d.click(p);
            assert.equal((await d.cursor()).id,member(after,9,2).blocks[0].id);break;
          }
          case 'Drop':
            assert.deepEqual(tables(w).map(appearance),tables(d.original).slice(1).map(appearance));
            assert.ok([w.blocks[d.original.blocks.indexOf(t)-1],w.blocks[d.original.blocks.indexOf(t)]].some(p=>p?.id===result.cursor.id));break;
          case 'DropColumn':
            assert.deepEqual(next,source.map((row,i)=>i===4?row:row.filter((_,c)=>c!==2)));
            assert.equal(member(after,4,2).colSpan??1,1);assert.deepEqual(after.columnWidths,t.columnWidths.filter((_,i)=>i!==2));break;
          case 'DropRow':
            assert.deepEqual(next,[...source.slice(0,2),source[3].map((s,i)=>i===1?source[2][1]:s),...source.slice(4)]);break;
          case 'SplitMerged':
          case 'SplitColumn':
          case 'SplitRow': {
            const b=tables(w)[mode==='SplitColumn'?2:1];
            const p=w.blocks[w.blocks.indexOf(after)+1];assert.equal(p.type,'paragraph');assert.equal(p.text,'');
            assert.equal(w.blocks[w.blocks.indexOf(after)+2],b);
            if(mode==='SplitRow'){
              assert.deepEqual(next,source.slice(0,r));assert.deepEqual(texts(b),source.slice(r));
            }else{
              assert.deepEqual(next,source.map(a=>a.slice(0,col)));assert.deepEqual(texts(b),source.map(a=>a.slice(col)));
              assert.deepEqual([...after.columnWidths,...b.columnWidths],t.columnWidths);
              if(mode==='SplitMerged'){
                assert.equal(member(after,2,1).verticalMerge,'restart');assert.equal(member(after,3,1).verticalMerge,'continue');
                assert.equal(member(b,4,0).colSpan,2);
              }
            }
            await d.show(para(p),name+'-separator');await d.click(para(p));assert.equal((await d.cursor()).id,p.id);
            break;
          }
        }
      });
      await d.save(name);ids.push(id);
    }else assert.fail(mode);
  });
  c.passed(...ids.map(id=>typeof id==='string'?id:'UI-N'+id));
}
