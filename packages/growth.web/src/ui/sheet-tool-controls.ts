import {button,element,field,input} from './dom.js';
import {sheetRange} from '@mokrew/document/sheet-layout';
import {stringValue,type Fields} from './office-ribbon.js';
import type {RangePicker} from './sheet-page-setup.js';
import type {Workbench} from './web.js';

export function gridPickButton(app:Workbench, panel:HTMLElement, control:HTMLInputElement|HTMLTextAreaElement, pick:RangePicker, single=false) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  return button(local('从工作表选择','Select on sheet'),()=>{
    const floating=element('div','sheet-setup-picker');
    const target=input(control.placeholder,control.value);
    const finishPick=pick(value=>{target.value=single?value.split(':')[0]!:value});
    if(!finishPick)return;
    const layer=panel.closest<HTMLElement>('.overlay-layer');
    const abort=new AbortController();
    function finish(ok:boolean){
      abort.abort();
      floating.remove();
      finishPick?.();
      if (layer)layer.hidden=false;
      if (!panel.isConnected)return;
      if(ok){
        control.value=target.value;
        control.dispatchEvent(new Event('input',{bubbles:true}));
        control.dispatchEvent(new Event('change',{bubbles:true}));
      }
      control.focus();
    }
    floating.append(target,button(local('确定','OK'),()=>finish(true)),button(local('取消','Cancel'),()=>finish(false)));
    document.body.append(floating);
    if(layer)layer.hidden=true;
    window.addEventListener('keydown',event=>{
      if(event.key==='Escape'||event.key==='Enter'){
        event.stopImmediatePropagation();event.preventDefault();finish(event.key==='Enter');
      }
    },{signal:abort.signal,capture:true});
  },'scan');
}

export function sheetSymbols(app:Workbench,anchor:HTMLElement,font:string,insert:(value:string)=>void) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const panel=element('div','menu sheet-symbols');
  const typeface=input(local('字体','Font'),font||'Arial');
  const set=element('div','sheet-symbol-set');
  const group=element('select');
  group.setAttribute('aria-label',local('符号类别','Symbol category'));
  const groups=[
    [local('常用符号','Common'),'✓✔✕✗○●◎◯□■△▲▽▼◇◆☆★※`©®™℃℉°‰µ㎡㎝㎏¥€£¢₩'],
    [local('数学','Math'),'±×÷−≈≠≤≥∞∑∏∫√∂∆π∈∉⊂⊃∩∪∠⊥≡²³¹½¼¾'],
    [local('箭头和序号','Arrows and numbers'),'←↑→↓↔↕⇒⇐⇔➜①②③④⑤⑥⑦⑧⑨⑩ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ'],
    [local('希腊字母','Greek'),'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψω'],
  ];
  groups.forEach(([label],i)=>group.add(new Option(label,String(i))));
  function paint(){
    set.style.fontFamily=typeface.value;
    set.replaceChildren(...Array.from(groups[group.selectedIndex]![1]!,symbol=>{
      const node=button(symbol,()=>{app.popups.closeAll();insert(symbol)});
      node.title='U+'+symbol.codePointAt(0)!.toString(16).toUpperCase().padStart(4,'0');
      return node;
    }));
  }
  group.onchange=typeface.oninput=paint;
  const code=input(local('字符代码','Unicode code'),'');
  code.placeholder='U+03A9';
  const glyph=element('output');
  const codeButton=button(local('插入字符','Insert character'),()=>{
    if(glyph.textContent){app.popups.closeAll();insert(glyph.textContent)}
  });
  codeButton.disabled=true;
  code.oninput=()=>{
    const raw=code.value.trim().replace(/^(?:U\+|0x)/iu,'');
    const point=/^[a-f0-9]{1,6}$/iu.test(raw)?Number.parseInt(raw,16):0;
    const valid=point>=32&&point<=0x10ffff&&(point<0xd800||point>0xdfff)&&point!==0xfffe&&point!==0xffff;
    glyph.textContent=valid?String.fromCodePoint(point):'';
    codeButton.disabled=!valid;
  };
  code.onkeydown=event=>{if(event.key==='Enter'&&!event.isComposing){event.preventDefault();codeButton.click()}};
  const picker=element('div','sheet-symbol-code');
  picker.append(code,glyph,codeButton);
  const common=element('div','sheet-symbol-common');
  common.setAttribute('aria-label',local('常用符号','Common symbols'));
  for(const symbol of '✓×±÷℃©®→πΩ')common.append(button(symbol,()=>{app.popups.closeAll();insert(symbol)}));
  panel.append(typeface,group,common,set,picker);
  paint();
  app.popups.open(anchor,panel);
}

type Allowed={name:unknown;ranges:unknown;verifier:unknown;securityDescriptors:unknown};
export function editAllowedRanges(app:Workbench,anchor:HTMLElement,items:Allowed[],range:string,locked:boolean,
    locate:(ref:string)=>void,save:(ranges:Fields[])=>Promise<void>,create=false) {
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const panel=element('div','menu form-popover sheet-allowed-ranges');
  const list=element('select');
  list.setAttribute('aria-label',t('已有区域','Existing ranges'));
  const name=input(t('区域名称','Range name')),refs=input(t('范围','References'));
  const status=element('div','muted');
  const draft=[...items];
  const add=button(t('新增','Add'),()=>{list.selectedIndex=-1;reflect()});
  const change=button(t('更新列表','Update list'),()=>{
    const id=name.value.trim(), ranges=refs.value.trim().toUpperCase().split(/[\s,]+/u);
    const i=list.selectedIndex;
    if (!id || ranges.some(r=>!sheetRange(r)||sheetRange(r)?.sheet) ||
      draft.some((item,index)=>i!==index&&stringValue(item.name).toLowerCase()===id.toLowerCase())){
      status.textContent=t('请填写唯一名称和本工作表内的有效范围。','Enter a unique name and valid local ranges.');return;
    }
    draft[i<0?draft.length:i]={verifier:undefined,securityDescriptors:undefined,...draft[i],name:id,ranges};
    refresh(i<0?draft.length-1:i);
  });
  const remove=button(t('移除','Remove'),()=>{draft.splice(list.selectedIndex,1);refresh(0)});
  const go=button(t('定位区域','Go to range'),()=>{const ref=refs.value.split(/\s/u)[0];if(ref){app.popups.closeAll();locate(ref)}});
  const ok=button(t('确定','OK'),()=>{ok.disabled=true;void save(draft).then(()=>app.popups.closeAll()).catch(e=>{ok.disabled=false;status.textContent=String(e)})});
  function refresh(index:number){
    list.replaceChildren(...draft.map(item=>new Option(stringValue(item.name))));
    list.selectedIndex=index;
    reflect();
  }
  function reflect(){
    const item=draft[list.selectedIndex];
    name.value=stringValue(item?.name);
    refs.value=item&&Array.isArray(item.ranges)?item.ranges.join(' '):range;
    remove.disabled=locked||!item;
    add.disabled=change.disabled=ok.disabled=name.disabled=refs.disabled=locked;
    status.textContent=locked?t('保护期间只能查看和定位。','Unprotect the sheet to edit ranges.'):
      t('先更新列表，再确定保存。','Update the list, then confirm to save.');
  }
  list.onchange=reflect;
  const actions=element('div','sheet-settings-actions');
  actions.append(add,change,remove,go,ok);
  panel.append(list,field(name.placeholder,name),field(refs.placeholder,refs),status,actions);
  refresh(create?-1:0);
  app.popups.open(anchor,panel);
}
