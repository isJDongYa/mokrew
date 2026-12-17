// Run with node_modules/.bin/electron scripts/check-xlsx-clear-desktop.mjs
import {app,BrowserWindow} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {mkdtempSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const profile=mkdtempSync(join(tmpdir(),'mokrew-clear-'));
app.setPath('userData',profile);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const main=async()=>{
  await app.whenReady();
  const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(runtime,'session.js')).href);
  const sheet='workbook:sheet:1',doc=blank('clear.xlsx');
  const window=new BrowserWindow({show:false,width:670,height:590,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expr=>window.webContents.executeJavaScript(expr);
  const script=buildSync({stdin:{resolveDir:process.cwd(),contents:`
    import {rangeOperations} from './packages/growth.web/src/ui/sheet-range-tools.ts';
    import {OfficeTools} from './packages/growth.web/src/ui/office-ribbon.ts';
    import {Popups} from './packages/growth.web/src/ui/dom.ts';
    const app={popups:new Popups(document.querySelector('#overlays')),language:'zh',tr:key=>key,
      act:fn=>{Promise.resolve(fn()).catch(error=>window.failure=String(error))}};
    const tools=new OfficeTools(app,async command=>{window.command=command});
    const read=request=>new Promise(done=>{window.request=request;window.deliver=value=>{window.request=null;done(value)}});
    const items=()=>[...document.querySelectorAll('[role=menu]')].at(-1)?.querySelectorAll('[role=menuitem]')??[];
    window.choose=(sheet,review,ranges,locked)=>{
      app.popups.closeAll();
      window.request=window.command=window.failure=null;
      const range=ranges[0];
      window.selection={range,ranges,cell:range.split(':')[0],sheet,writable:!locked};
      const ops=rangeOperations(tools,read,[{id:sheet,review}],()=>window.selection);
      const control=ops.clear(locked,[{label:'删除图片及文本框...',run:()=>{}}]);
      document.querySelector('#tools').replaceChildren(control);
      control.click();
      return [...items()].map(n=>[n.ariaLabel,n.disabled]);
    };
    window.pick=label=>{
      const entry=[...items()].find(n=>n.ariaLabel===label);
      if(!entry||entry.disabled) throw Error('Cannot click '+label);
      entry.click();
    };
    window.panel=()=>document.querySelector('.sheet-text-dialog');
    window.preview=()=>[...panel().querySelectorAll('tr')].slice(1).map(tr=>tr.cells[3].textContent);
    window.ok=()=>panel().querySelector('button[type=submit]');
  `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
  await window.loadURL('data:text/html;charset=utf-8,'+encodeURIComponent('<!doctype html><html lang="zh-CN"><body><div id="tools"></div><div id="overlays"></div></body></html>'));
  for(const name of ['workbench','panels'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+name+'.css','utf8'));
  await run(script);
  const read=(range,book=doc)=>book.readWorkbookView({view:'foreign-clipboard',sheet,range}).content.cells;
  const values=(range,book)=>read(range,book).map(({content:c})=>c.code??c.value?.text??c.value??null);
  const review=book=>book.readWorkbookView({view:'workbench'}).workbook.sheets[0].review;
  const area=(book=doc)=>book.ast().worksheets.get(sheet);
  const format=(book=doc)=>read('A1',book)[0].style.numberFormat;
  const validation=(book=doc)=>area(book).dataValidations?.flatMap(rule=>rule.ranges)??[];
  const choose=(ranges,locked=false)=>run('choose(...'+JSON.stringify([sheet,review(doc),[ranges].flat(),locked])+')');
  const respond=async()=>{
    let request;
    while((request=await run('window.request')))await run('deliver('+JSON.stringify(doc.readWorkbookView(request))+')');
    assert.equal(await run('window.failure'),null);
  };
  const pick=async(...labels)=>{
    for(const label of labels)await run('pick('+JSON.stringify(label)+')');
    await respond();
  };
  const snapshot=()=>[read('A1:G8').map(({content,formula,style})=>[content,formula,style]),review(doc),validation()];
  const exercise=async(range,path,check,expected)=>{
    const before=snapshot();
    await choose(range);
    await pick(...[path].flat());
    if(expected!==undefined){
      assert.ok(await run('panel().scrollWidth<=panel().clientWidth'));
      assert.deepEqual(await run('preview()[0]'),expected);
      assert.equal(await run('ok().disabled'),false);
      await run('ok().click()');
      await respond();
    }
    const command=await run('window.command');
    assert.ok(command,String(path));
    const revision=doc.state().revision;
    doc.apply(command);
    assert.equal(doc.state().revision,revision+1);
    check(doc);
    check(open('clear.xlsx',doc.compile({mode:'full'}).bytes));
    doc.undo();
    assert.deepEqual(snapshot(),before);
  };
  const formula=(cell,text)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
  const row=(startCell,...data)=>({kind:'sheet.setRange',sheet,startCell,values:[data]});
  try{
    doc.apply({kind:'document.batch',commands:[
      row('A1',1,2),{kind:'sheet.setRangeStyle',sheetId:sheet,range:'A1',style:{numberFormat:'0.00'}},
      {kind:'sheet.setComment',sheetId:sheet,cell:'A1',author:'Local',text:{kind:'plain',text:'note'}},
      {kind:'sheet.addThreadedComment',sheetId:sheet,cell:'B1',text:'Discussion',createdAt:'2026-12-02T12:15:00.000Z',
        author:{displayName:'Local',userId:'Local',providerId:'None'}},
      {kind:'sheet.setDataValidation',sheetId:sheet,source:'base',type:'list',ranges:['A1:B1'],formula1:'"1,2"'},
      row('A2',2,'ABC'),formula('C2','A2+1'),formula('D2','"raw"'),formula('E2','1/0'),formula('F2','TRUE()'),
      {kind:'sheet.setRangeStyle',sheetId:sheet,range:'A2:F2',style:{numberFormat:'0.00'}},
      row('A3','a',1,'A',1,'1','a','safe'),
      row('A4','中A３1 文b!'),formula('B4','"保留9A"'),
      row('A5'," a\nb'c\u200b"),row('A6','α😀甲Z'),row('A7','007'),
      {kind:'sheet.setRangeStyle',sheetId:sheet,range:'A7',style:{quotePrefix:true}},
      {kind:'sheet.setSharedString',sheetId:sheet,cell:'A8',item:{kind:'rich',text:'甲2乙',runs:[
        {text:'甲2',properties:{bold:true}},{text:'乙',properties:{italic:true}}]}},
    ]});
    const menu=await choose('C5');
    assert.deepEqual(menu.map(([name])=>name),['清除全部','清除格式','清除内容','清除数据(保留公式)','清除公式(仅保留值)','清除重复值',
      '清除错误值','清除数据验证','清除批注','选择性清除','清除特殊字符','清除部分文本','删除图片及文本框...']);
    assert.deepEqual(menu.filter(([,disabled])=>disabled),[['清除批注',true]]);
    assert.ok((await choose('A1',true)).slice(0,12).every(([,disabled])=>disabled));
    for(const [name,contents,styles,notes,rules] of [
      ['清除全部',null,'General',0,['B1']],['清除格式',1,'General',1,['A1:B1']],['清除内容',null,'0.00',1,['A1:B1']],
      ['清除数据验证',1,'0.00',1,['B1']],['清除批注',1,'0.00',0,['A1:B1']],
    ])await exercise('A1',name,book=>{
      assert.deepEqual(values('A1:B1',book),[contents,2],name);
      assert.equal(format(book),styles);
      assert.equal(review(book).classicComments.filter(c=>c.ref==='A1').length,notes);
      assert.equal(review(book).conversations.length,1);
      assert.deepEqual(validation(book),rules);
    });
    await exercise(['C5','B1'],'清除批注',book=>{
      assert.equal(review(book).conversations.length,0);
      assert.deepEqual(values('A1:B1',book),[1,2]);
    });
    await exercise('A2:F2','清除数据(保留公式)',book=>{
      assert.deepEqual(values('A2:B2',book),[null,null]);
      const cells=read('A2:F2',book);
      assert.ok(cells.every(c=>c.style.numberFormat==='0.00'));
      assert.deepEqual(cells.slice(2).map(c=>c.formula),['A2+1','"raw"','1/0','TRUE()']);
    });
    await exercise('A2:F2','清除公式(仅保留值)',book=>{
      assert.deepEqual(values('A2:F2',book),[2,'ABC',3,'raw','#DIV/0!',true]);
      assert.ok(read('A2:F2',book).every(c=>!c.formula&&c.style.numberFormat==='0.00'));
    });
    await exercise('A2:F2','清除错误值',book=>{
      assert.deepEqual(values('A2:F2',book),[2,'ABC',3,'raw',null,true]);
      assert.equal(read('C2',book)[0].formula,'A2+1');
    });
    for(const [name,after] of [['保留第一次出现值',['a',1,null,null,'1',null,'safe']],['保留最后一次出现值',[null,null,null,1,'1','a','safe']]])
      await exercise('A3:F3',['清除重复值',name],book=>assert.deepEqual(values('A3:G3',book),after));
    for(const [name,after] of [['清除数字','中A 文b!'],['清除非数字','３1'],['清除中文','A３1 b!'],['清除非中文','中文'],['清除字母','中３1 文!']])
      await exercise('A4:B4',['选择性清除',name],book=>{
        assert.deepEqual(values('A4:B4',book),[after,'保留9A']);
        assert.equal(read('B4',book)[0].formula,'"保留9A"');
      },after);
    for(const [name,after] of [['清除空格',"a\nb'c\u200b"],['清除换行符'," ab'c\u200b"],['清除单引号'," a\nbc\u200b"],['清除不可见字符'," ab'c"]])
      await exercise('A5',['清除特殊字符',name],book=>assert.deepEqual(values('A5',book),[after]),after);
    for(const [name,after] of [['删除开头文本','😀甲Z'],['删除中间文本','😀甲Z'],['删除结尾文本','α😀甲']])
      await exercise('A6',['清除部分文本',name],book=>assert.deepEqual(values('A6',book),[after]),after);
    await exercise('A7',['清除特殊字符','清除单引号'],book=>{
      assert.equal(read('A7',book)[0].style.quotePrefix,false);
      assert.deepEqual(values('A7',book),['007']);
    },'007');
    await exercise('A8',['选择性清除','清除数字'],book=>{
      const runs=read('A8',book)[0].content.value.runs;
      assert.equal(runs[0].properties.bold,true);
      assert.equal(runs[1].properties.italic,true);
    },'甲乙');
    await choose('A6');
    await pick('清除部分文本','删除中间文本');
    await run('panel().querySelector("[aria-label=起始位置]").value=2;panel().dispatchEvent(new Event("input"))');
    assert.equal(await run('preview()[0]'),'α甲Z');
    await run('panel().querySelector("button[type=button]").click()');
    assert.equal(await run('window.command'),null);
    console.log('U-B43–48 passed · menus, native types, previews, isolated edits, single undo and XLSX reopen');
  }finally{window.destroy()}
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for Electron');app.exit(1)},30000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  rmSync(profile,{force:true,recursive:true});
  app.exit(status);
});
