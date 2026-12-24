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
import { nativeImage } from 'electron';
import { readFileSync } from 'node:fs';

export const width=1080, height=880;

export const controls = {
  'ui/sheet-picture-ocr': 'sheetPictureOcr',
  'ui/office-ribbon': 'OfficeTools'
};

export function mount({ app, sheetPictureOcr, OfficeTools }) {
  Object.defineProperty(navigator,'clipboard',{value:{writeText:async value=>window.copied=value}});
  window.setup=(scope,sheet)=>{
    const tools=new OfficeTools(app,command=>app.api('document.command',{...scope,command}));
    const view={tools,localData:{scope,current:()=>({id:scope.id,name:'Review.xlsx'})}};
    const read=async fields=>(await app.api('document.preview',{...scope,...fields})).content;
    const batch=commands=>tools.dispatch({kind:'document.batch',commands});
    const selected=()=>({sheet,cell:'H12',range:'H12',writable:true});
    window.choose=label=>{
      window.request=window.failure=null;
      app.popups.menu(document.querySelector('button'),sheetPictureOcr(view,selected,read,batch));
      const action=[...document.querySelectorAll('[role=menuitem]')].find(el=>el.getAttribute('aria-label')===label);
      action.click();
    };
  };
  window.dialog=()=>document.querySelector('.sheet-picture-ocr[open]');
  window.control=name=>[...dialog().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===name);
  window.fill=(name,value)=>{const el=control(name);el.value=value;el.dispatchEvent(new Event('input',{bubbles:true}))};
  window.load=ids=>{
    const files=new DataTransfer();
    for(const id of ids){
      const bitmap=document.createElement('canvas');bitmap.width=690;bitmap.height=235;
      const ctx=bitmap.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,690,235);
      ctx.fillStyle='#142036';ctx.font='32px Arial';
      const samples={
        table:[['Key','Batch','Score'],['Zinc','A','3'],['River','B','8']],
        names:[['姓名','编号'],['张三','0012']],
        text:[['First line'],['Second line']],second:[['Page Two'],['Final line']],
      };
      samples[id].forEach((row,r)=>row.forEach((v,c)=>ctx.fillText(v,25+c*225,55+r*64)));
      files.items.add(new File([Uint8Array.from(atob(bitmap.toDataURL().split(',')[1]),c=>c.charCodeAt(0))],id+'.png',{type:'image/png'}));
    }
    const input=control('添加本机图片');input.files=files.files;input.dispatchEvent(new Event('change'));
    control('开始本机识别').click();
  };
}

export async function check({ run, api, initial, id, scope, pump: dispatch, open, file, sheet, path }) {
  await run('setup(...'+JSON.stringify([scope,sheet])+')');
  let scans=0;
  const pump = expression => dispatch(expression, {
    ready: '!dialog()||!control("开始本机识别").disabled',
    inspect({ action, params, local }) {
      assert.match(action, /^document\./u);
      if(params.view==='screenshot-ocr'){
        assert.equal(local,true);
        const {width,height}=nativeImage.createFromBuffer(Buffer.from(params.pngBase64,'base64')).getSize();
        assert.ok(width===690&&height===235||width===210&&height%64===0);
        scans++;
      }else assert.ok(!JSON.stringify(params).includes('iVBORw0K'),'Source PNG leaked beyond recognition');
    },
  });
  const choose=async(label,files)=>{
    await run('choose('+JSON.stringify(label)+')');
    assert.ok(await run('!!dialog()'));
    assert.ok(await run('!/(VIP|会员|开通)/i.test(dialog().textContent)'));
    await pump('load('+JSON.stringify(files)+')');
    assert.ok(await run('dialog().scrollWidth<=dialog().clientWidth'));
    assert.equal(await run('control("添加本机图片").files.length'),0);
  };
  const submit=async label=>{
    await pump('control('+JSON.stringify(label)+').click()');
    assert.equal(await run('!!dialog()'),false,await run('dialog()?.querySelector("output").textContent'));
  };
  if(process.platform!=='darwin'){console.log('Skipped. Local Vision requires macOS.');return}
  await choose('图片提取文字',['text']);
  assert.match(await run('control("校对文字")?.value'),/First line/i);
  await run('fill("校对文字","Checked");fill("插入位置","G24");control("复制文字").click()');
  assert.equal(await run('window.copied'),'Checked');
  assert.equal((await api('document.status',{id})).revision,initial.revision);
  await submit('确认插入');
  await choose('图片转为表格',['table']);
  assert.equal(await run('dialog().querySelectorAll("table tr").length'),3);
  assert.deepEqual(await run('[...dialog().querySelectorAll("table tr")].map(row=>[...row.querySelectorAll("input")].map(c=>c.value))'),
    [['Key','Batch','Score'],['Zinc','A','3'],['River','B','8']]);
  await run('fill("A1","Key + Batch");fill("B1","");fill("合并区域","A1:B1");control("合并").click()');
  assert.equal(await run('dialog().querySelector("td").colSpan'),2);
  await run('fill("A2","0012");fill("新工作表名","OCR")');
  await submit('写入新工作表');
  await api('document.save',{id});
  const book=open(file,readFileSync(path));
  try{
    const read=(cell,sheetId=sheet)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
    assert.equal(read('G24'),'Checked');
    const result=book.readWorkbookView({view:'workbench'}).workbook.sheets.find(s=>s.name==='OCR');
    assert.equal(result.merges[0].reference,'A1:B1');
    assert.equal(read('A2',result.id),'0012');
    assert.equal(read('C2',result.id),3);
    assert.equal(read('C3',result.id),8);
    assert.equal(read('B3',result.id),'B');
    assert.equal(result.drawings.length,0);
  }finally{book.close()}
  console.log('Local OCR and table import, clipboard isolation, merge and typed values checked. Scans',scans);
}
