// Exercise equivalent worksheet gestures and authorized AST commands on the built workbench.
import assert from 'node:assert/strict';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
const scalar={
  remote:['row-pages-078d53cfc936','A1048576',1048576,4],
  row:['rich-pair-b5a43a48196c','C3',12,27],
  shared:['rich-pair-b5a43a48196c','A1',' ALPHA  417 ','revised'],
  blank:['blank-kinds-8805625f6144','A3',null,25],
};
const tag=process.env.MOKREW_XLSX_STORAGE;
const intents={
  copy:['A6',null,17,'A3*2',34,35],
  move:['A6',null,17,'A6*2',34,35],
  insert:['A4',25,17,'A4*2',34,35],
  delete:['A3',17,25,'#REF!*2','#REF!','#REF!'],
  clear:['A3',17,null,'A3*2',0,1],
};
const [key,ref,initial,changed]=scalar[tag]??['row-intent-63e12eadf285',...(intents[tag]??[])];
export const storageFixtures=['arch07-'+key+'.xlsx'];
export async function checkStorage(ctx){
  const {until,pressEnter,evaluate,ui,gridValue,hit,mouseClick,call}=ctx;
  const select=async cell=>{
    await pressEnter('.worksheet-formula > input:first-child',cell);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(cell)),'select '+cell);
  };
  const send=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  assert.ok(scalar[tag]||intents[tag]);
  await checkSessionDesktop(ctx,{
    name:storageFixtures[0],surface:'.worksheet-grid:not([hidden])',initial,changed,
    async show(expected){
      if(tag==='remote')await select(ref);
      await gridValue('Data',ref,String(expected??'').trim());
      if(tag==='row'||tag==='shared')await gridValue('Data','A2','ALPHA  417');
      if(intents[tag]){
        const [,b,c]=expected===changed?intents[tag].slice(3):['A3*2',34,35];
        await gridValue('Data','B1',String(b));
        await gridValue('Data','C1',String(c));
      }
    },
    async query(read){
      const sheetId=(await read({})).content.xlsx.items.find(v=>v.name==='Data').id;
      const query=cell=>read({xlsx:{scope:'cell',sheetId,cell}});
      const reply=await query(ref),value=reply.content.xlsx.cell.value;
      const neighbors={};
      const control=tag==='blank'?'A1 B1 C1 D1 E1 A2 B2 C2 D2 E2':intents[tag]?'A2 A3 A4 A6 B1 C1':tag==='remote'?'A1 B1048576':'A2';
      for(const cell of control.split(' ')){
        const result=await query(cell);
        assert.equal(result.document.revision,reply.document.revision);
        neighbors[cell]=result.content.xlsx.cell;
      }
      if(intents[tag])assert.deepEqual([neighbors.B1.formula.text,neighbors.B1.value,neighbors.C1.value],
        value===changed?intents[tag].slice(3):['A3*2',34,35]);
      if(tag==='blank')assert.deepEqual(Object.values(neighbors).map(n=>n.value),[null,null,'','',0,true,true,false,false,false]);
      if(tag==='row'||tag==='shared')assert.equal(neighbors.A2.value,' ALPHA  417 ');
      if(tag==='remote')assert.equal(neighbors.B1048576.value,1048577);
      return {reply,value,sheetId,neighbors};
    },
    async manual(){
      await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'editable cell');
      await select(scalar[tag]?ref:'A3');
      if(scalar[tag])return pressEnter('.worksheet-formula-input',String(changed));
      if(tag==='insert'||tag==='delete'){
        await hit('open row actions','.document-ribbon [data-office-command="插入与删除"]:not(:disabled)');
        await hit(tag,'[role=menuitem][aria-label="'+(tag==='insert'?'插入行':'删除行')+'"]:not(:disabled)');
        return;
      }
      await mouseClick('td[data-cell="A3"]');
      if(tag==='clear')return send('Delete','Delete',46);
      await evaluate(`(()=>{let items=[];Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
        write:async value=>{items=value},read:async()=>items,readText:async()=>items.length?(await items[0].getType('text/plain')).text():''
      }})})()`);
      await mouseClick('.document-ribbon button[aria-label="'+(tag==='copy'?'复制选区':'剪切选区')+'"]');
      await until(()=>evaluate("navigator.clipboard.read().then(items=>items.some(item=>item.types.includes('web application/x-mokrew-sheet-selection')))"),'sheet clipboard payload');
      await select('A6');await mouseClick('td[data-cell="A6"]');
      await send('v','KeyV',86,process.platform==='darwin'?4:2);
    },
    agent({sheetId}){
      if(scalar[tag]||tag==='clear')return {kind:'sheet.setCell',sheet:sheetId,cell:ref,value:changed};
      if(tag==='delete')return {kind:'sheet.deleteRows',sheetId,startRow:3,count:1};
      if(tag==='insert')return {kind:'sheet.insertRows',sheetId,beforeRow:3,count:1};
      return {kind:tag==='copy'?'sheet.copyRange':'sheet.moveRange',sourceSheetId:sheetId,destinationSheetId:sheetId,
        range:'A3',destinationCell:'A6',...(tag==='copy'?{paste:'all'}:{})};
    },
    compare(a,b){
      for(const ref of Object.keys(a.neighbors))assert.deepEqual(a.neighbors[ref].value,b.neighbors[ref].value);
    },
  });
}
