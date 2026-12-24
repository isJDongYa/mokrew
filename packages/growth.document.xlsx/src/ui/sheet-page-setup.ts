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
import { finite, optional, shape, choice as option, reader } from '@mokrew/contracts/response-checks';
import type { SingleEdit, SpreadsheetEdit } from './sheet-workbench.js';
import { optionalField, itemAt, isList, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { readSheetSettings } from './sheet-inputs.js';
import { sheetColumn, sheetRange, isSheetPaperSize, sheetPaperDimensions, sheetPaperSizes } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { printHeading, readPrintRuns } from './sheet-print-view.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export const worksheetPaperSizes = [9, 8, 11, 13, 1, 5, 3].flatMap(id => sheetPaperSizes.filter(row => row[0] === id));
export const lastMarginsKey='mokrew:xlsx:last-margins';
export function saveMargins(values:Fields) {
  try {localStorage.setItem(lastMarginsKey,JSON.stringify(values))} catch { /* Optional preference */ }
}
export function previousMargins() {
  try {
    const stored=readSheetSettings(localStorage.getItem(lastMarginsKey));
    const {left,right,top,bottom,header,footer}=stored;
    const valid=(n:unknown):n is number=>typeof n==='number'&&n>=0&&n<=40;
    if(valid(left)&&valid(right)&&valid(top)&&valid(bottom)&&valid(header)&&valid(footer))
      return {left,right,top,bottom,header,footer};
  } catch { /* A stale preference is not a document error. */ }
  return undefined;
}
export type RangePicker = (change:(value:string)=>void)=>void|(()=>void);

export function openSheetPageSetup(app:Workbench, sheet:Fields, sheets:Fields[], selection:string,
    pick:RangePicker, dispatch:(edit:SpreadsheetEdit)=>Promise<void>,
    previewTools:{pageHeadings:(fields:Fields)=>Promise<Fields>;pictureUrl:(resource:string)=>Promise<string>},initialPage=0) {
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const data=object(sheet.printSettings);
  const setup=object(data.pageSetup), margins=object(data.margins), opts=object(data.options), bands=object(data.headerFooter);
  const dialog=element('dialog','sheet-settings sheet-page-setup');
  const tabs=element('div','sheet-settings-tabs');
  tabs.setAttribute('role','tablist');
  const pages=[t('页面','Page'),t('页边距','Margins'),t('页眉和页脚','Header and footer'),t('工作表','Sheet')].map(label=>{
    const pane=element('div','sheet-setup-page');
    const tab=button(label,()=>visit(pane));
    tab.setAttribute('role','tab');
    pane.setAttribute('role','tabpanel');
    tabs.append(tab);
    return {tab,pane};
  });
  function visit(active:HTMLElement) {
    if(active===margin)margin.append(preview);
    else if(preview.parentElement!==form)form.insertBefore(preview,sync);
    for(const {tab,pane} of pages) {
      pane.hidden=pane!==active;
      tab.setAttribute('aria-selected',String(pane===active));
    }
  }
  const page=itemAt(pages, 0).pane, margin=itemAt(pages, 1).pane, header=itemAt(pages, 2).pane, output=itemAt(pages, 3).pane;
  const form=element('form');
  const error=element('div','sheet-setup-error');
  error.setAttribute('role','alert');
  const title=t('页面设置','Page Setup');
  dialog.setAttribute('aria-label',title);
  dialog.append(element('strong','',title+' · '+stringValue(sheet.name)),form);
  form.append(tabs,...pages.map(i=>i.pane));
  const preview=element('div','sheet-setup-paper');
  const content=element('div','sheet-setup-content','A1   B1   C1\nA2   B2   C2\nA3   B3   C3');
  const top=element('span'),bottom=element('span');
  top.dataset.band='header';bottom.dataset.band='footer';
  preview.append(top,content,bottom);
  function choice(parent:HTMLElement,label:string,items:string[][],initial:unknown) {
    const select=element('select');
    select.setAttribute('aria-label',label);
    for(const [key,text] of items)select.add(new Option(text,key));
    if (initial!=null) {
      if(!Array.from(select.options).some(o=>o.value===String(initial)))select.add(new Option(String(initial),String(initial)));
      select.value=String(initial);
    }
    parent.append(field(label,select));
    return select;
  }
  function check(parent:HTMLElement,label:string,initial:unknown) {
    const item=input(label,'','checkbox');
    item.checked=!!initial;
    parent.append(field(label,item));
    return item;
  }
  function number(parent:HTMLElement,label:string,initial:unknown,min=0,max=32767,step='1') {
    const item=input(label,String(initial),'number');
    Object.assign(item,{min:String(min),max:String(max),step,required:true});
    parent.append(field(label,item));
    return item;
  }
  const currentId = Number(setup.paperSize ?? 9);
  const current = sheetPaperDimensions({paperSize:currentId, paperWidth:setup.paperWidth, paperHeight:setup.paperHeight});
  const paperChoices = sheetPaperSizes.map(([id,name,w,h]) =>
    [String(id), name + ' (' + Number(w.toFixed(3)) + ' × ' + Number(h.toFixed(3)) + ' mm) · #' + id]);
  if (current.custom) {
    paperChoices.unshift(['custom',t('自定义','Custom') + ' (' + Number(current.width.toFixed(3)) + ' × ' + Number(current.height.toFixed(3)) + ' mm)']);
  } else if (current.paperSizeDiagnostic) {
    paperChoices.unshift([String(currentId),t('未知纸型 #','Unknown size #') + currentId + t('（按 Letter 预览）',' (Letter preview)')]);
  }
  const paper=choice(page,t('纸张大小','Paper size'),paperChoices,current.custom?'custom':currentId);
  const orientation=choice(page,t('方向','Orientation'),[['default',t('默认','Default')],['portrait',t('纵向','Portrait')],['landscape',t('横向','Landscape')]],setup.orientation??'default');
  const direction=element('div','sheet-page-direction');
  direction.setAttribute('role','radiogroup');
  direction.ariaLabel=t('方向','Orientation');
  const portrait=button(t('纵向','Portrait'),()=>setDirection('portrait'),'rectangle-vertical','flat-button');
  const landscape=button(t('横向','Landscape'),()=>setDirection('landscape'),'rectangle-horizontal','flat-button');
  function setDirection(value:string) {
    orientation.value=value;reflect();
  }
  for(const item of [portrait,landscape]){
    item.setAttribute('role','radio');
    item.append(element('span','',item.ariaLabel??''));
    item.onkeydown=event=>{
      if(['ArrowDown','ArrowUp','ArrowLeft','ArrowRight'].includes(event.key)){
        event.preventDefault();const next=item===portrait?landscape:portrait;next.focus();next.click();
      }
    };
  }
  if(orientation.parentElement)orientation.parentElement.hidden=true;
  direction.append(portrait,landscape);
  page.prepend(direction);
  const fit=choice(page,t('缩放方式','Scaling'),[['scale',t('调整为','Scale to')],['fit',t('适应页数','Fit to')]],sheet.fitToPage?'fit':'scale');
  const scale=number(page,t('打印比例 (%)','Print scale (%)'),setup.scale??100,10,400);
  const width=number(page,t('横向页数','Pages wide'),setup.fitToWidth??1);
  const height=number(page,t('纵向页数','Pages tall'),setup.fitToHeight??1);
  const dpi=Number(setup.horizontalDpi??600);
  const quality=choice(page,t('打印质量','Print quality'),[150,300,600,1200,2400].map(value=>
    [String(value),value+t(' 点/英寸',' dpi')]),dpi);
  const firstPage=input(t('起始页码','First page number'),setup.useFirstPageNumber?String(setup.firstPageNumber??1):'');
  const auto=t('自动','Auto');
  firstPage.placeholder=auto;firstPage.inputMode='numeric';
  page.append(field(t('起始页码','First page number'),firstPage));
  margin.classList.add('sheet-margin-layout');
  const sides=[
    ['top',t('上','Top'),.75],['bottom',t('下','Bottom'),.75],['left',t('左','Left'),.7],['right',t('右','Right'),.7],
    ['header',t('页眉','Header'),.3],['footer',t('页脚','Footer'),.3],
  ] as const;
  const cm=sides.map(([key,name,standard])=>{
    const inches=Number(margins[key]??standard);
    // Match the two-decimal display without resaving a rounded inch value on every OK.
    const displayed=Math.round((inches*2.54+Number.EPSILON)*100)/100;
    const control=number(margin,name+' (cm)',displayed.toFixed(2),0,100,'any');
    if(control.parentElement)control.parentElement.style.gridArea=key;
    return {key,control,value:()=>control.valueAsNumber===displayed?inches:control.valueAsNumber/2.54};
  });
  const horizontal=check(margin,t('水平居中','Center horizontally'),opts.horizontalCentered);
  const vertical=check(margin,t('垂直居中','Center vertically'),opts.verticalCentered);
  if(horizontal.parentElement)horizontal.parentElement.style.gridArea='horizontal';
  if(vertical.parentElement)vertical.parentElement.style.gridArea='vertical';
  const first=check(header,t('首页不同','Different first page'),bands.differentFirst);
  const even=check(header,t('奇偶页不同','Different odd and even pages'),bands.differentOddEven);
  const band=choice(header,t('预览页','Preview page'),[['odd',t('常规页','Odd')],['even',t('偶数页','Even')],['first',t('首页','First')]],'odd');
  const fields:Record<string,HTMLTextAreaElement>={};
  const headerField=(key:string)=>{
    const input=fields[key];
    if(!input)throw new Error('Unknown worksheet header or footer '+key);
    return input;
  };
  for(const id of ['odd','even','first']) for(const [key,name] of [['Header',t('页眉','Header')],['Footer',t('页脚','Footer')]] as const) {
    const control=element('textarea');
    control.rows=2;
    control.value=stringValue(object(bands[id+key]).raw);
    control.setAttribute('aria-label',name+' '+id);
    fields[id+key]=control;
    header.append(field(name,control));
  }
  for(const [suffix,label] of [['Header',t('页眉','Header')],['Footer',t('页脚','Footer')]] as const){
    const actions=element('div','sheet-band-actions');
    const templates=choice(actions,label+t('预设',' preset'),[
      ['custom',t('自定义','Custom')],['',t('无','None')],['&C&P',t('页码','Page number')],
      ['&C&P / &N',t('页码 / 总页数','Page / pages')],['&C&A',t('工作表名','Sheet name')],
      ['&L&A&R&P',t('表名与页码','Sheet name and page')],['&C&F',t('文件名','File name')],
    ],'custom');
    templates.dataset.bandPreset=suffix;
    const custom=button(t('自定义','Custom ')+label,()=>{
      const target=headerField(band.value+suffix);
      target.focus();target.select();
    });
    actions.append(custom);
    templates.oninput=event=>event.stopPropagation();
    templates.onchange=()=>{
      if(templates.value==='custom'){custom.click();return}
      headerField(band.value+suffix).value=templates.value;
      showHeadings();
    };
    header.insertBefore(actions,headerField('odd'+suffix).parentElement);
    for(const variant of ['odd','even','first']){
      const row=headerField(variant+suffix).parentElement;
      if(row)actions.after(row);
    }
  }
  header.append(element('small','',t('&P 页码　&N 总页数　&A 表名　&G 保留原图','&P page   &N pages   &A sheet   &G existing picture')));
  const badge=element('small','sheet-setup-page-number');
  header.append(badge);
  function bandText(key:string) {
    const value=headerField(key).value,original=stringValue(object(bands[key]).raw);
    // A textarea normalizes CR and CRLF on assignment. Preserve the original
    // field verbatim unless the user actually changed its displayed text.
    if(value===original.replace(/\r\n?/gu,'\n'))return original;
    return value && !/^&[LCR]/u.test(value)?'&C'+value:value;
  }
  let lastHeading='',generation=0,headingTimer=0;
  function showHeadings() {
    const record={sheet:sheet.id,variant:band.value,differentFirst:first.checked,
      header:bandText(band.value+'Header'),footer:bandText(band.value+'Footer')};
    const key=JSON.stringify(record);
    if (lastHeading===key) return;
    lastHeading=key;
    const attempt=++generation;
    clearTimeout(headingTimer);
    badge.textContent='';
    top.replaceChildren();
    bottom.replaceChildren();
    if (!record.header && !record.footer && !isList(data.paperImages)) return;
    headingTimer=window.setTimeout(()=>{
      if (!dialog.isConnected) return;
      void previewTools.pageHeadings(record).then(async result=>{
        if (attempt!==generation||!dialog.isConnected) return;
        const rows=[readPrintRuns(result.header),readPrintRuns(result.footer)];
        const resources=new Set(rows.flatMap(row=>Object.values(row).flatMap(runs=>runs.flatMap(run=>run.image?[run.image.resourceId]:[]))));
        const images=new Map(await Promise.all([...resources].map(async id=>[id,await previewTools.pictureUrl(id).catch(()=>'')] as const)));
        if (attempt!==generation||!dialog.isConnected) return;
        const page={padding:{left:0,right:0}};
        top.replaceChildren(printHeading('',rows[0],'header',page,images));
        bottom.replaceChildren(printHeading('',rows[1],'footer',page,images));
        badge.textContent=t('页码 ','Page number ')+result.number+t(' · 当前共 ',' · Current page count ')+result.count+t(' 页','');
      }).catch(()=>{
        if (attempt!==generation) return;
        badge.textContent=t('请检查页眉和页脚的格式代码','Check header and footer codes');
      });
    },100);
  }
  const unqualify=(v:unknown)=>stringValue(v).split(/,(?=(?:[^']*'[^']*')*[^']*$)/u).map(term=>term.slice(term.lastIndexOf('!')+1));
  const titles=unqualify(sheet.printTitles);
  let restore:(()=>void)|void;
  function rangeField(name:string,kind:'area'|'rows'|'columns',initial='') {
    const control=input(name,initial);
    const row=field(name,control);
    const convert=(v:string)=>{
      const r=sheetRange(v);
      if(!r)return;
      const a=sheetColumn(r.start.column), b=sheetColumn(r.end.column);
      control.value=kind==='rows'?'$'+r.start.row+':$'+r.end.row:kind==='columns'?'$'+a+':$'+b:
        '$'+a+'$'+r.start.row+':$'+b+'$'+r.end.row;
    };
    const choose=button(t('从网格取址','Pick from grid'),()=>{
      const dock=element('div','sheet-setup-picker');
      const view=input(name,control.value);
      view.readOnly=true;
      const initial=control.value;
      const finish=(cancel:boolean)=>{
        if(cancel)control.value=initial;
        restore?.();
        dock.remove();
        dialog.showModal();
        control.focus();
      };
      dock.append(view,button(t('确定','OK'),()=>finish(false)),button(t('取消','Cancel'),()=>finish(true)));
      document.body.append(dock);
      dialog.close();
      convert(selection);
      view.value=control.value;
      restore=pick(v=>{convert(v);view.value=control.value});
      if (!restore)finish(false);
    },'scan');
    row.append(choose);
    output.append(row);
    return control;
  }
  const area=rangeField(t('打印区域','Print area'),'area',unqualify(sheet.printArea).join(','));
  const rows=rangeField(t('顶端标题行','Rows to repeat'),'rows',titles.find(v=>/^\$?\d/u.test(v)));
  const columns=rangeField(t('左端标题列','Columns to repeat'),'columns',titles.find(v=>/^\$?[a-z]/iu.test(v)));
  const repeatBottom=rangeField(t('底端标题行','Rows to repeat at bottom'),'rows',unqualify(sheet.printBottomTitles)[0]);
  const monochrome=check(output,t('单色打印','Black and white'),setup.blackAndWhite);
  const lines=check(output,t('打印网格线','Gridlines'),opts.gridLines);
  const headings=check(output,t('打印行号列标','Headings'),opts.headings);
  const comments=choice(output,t('批注','Comments'),[['none',t('无','None')],['asDisplayed',t('如同显示','As displayed')],['atEnd',t('工作表末尾','End of sheet')]],setup.cellComments);
  const errors=choice(output,t('错误值','Errors'),[['displayed',t('显示原值','As displayed')],['blank',t('空白','Blank')],['dash','--'],['NA','#N/A']],setup.errors);
  const order=choice(output,t('打印顺序','Page order'),[['downThenOver',t('先下后右 ↓→','Down then over')],['overThenDown',t('先右后下 →↓','Over then down')]],setup.pageOrder);
  const ordering=element('output','sheet-page-order');
  output.append(ordering);
  const sync=element('details','sheet-setup-sync');
  sync.append(element('summary','',t('同步纸张、页边距、页眉页脚和打印选项到其他表','Sync page, margins, headers, footers and options to other sheets')));
  const other=sheets.filter(s=>s.id!==sheet.id&&s.kind!=='chartSheet' && s.kind!=='chartsheet').map(s=>({s,item:check(sync,stringValue(s.name),false)}));
  sync.hidden=!other.length;
  const actions=element('div','sheet-settings-actions');
  const cancel=()=>{dialog.close();dialog.remove()};
  dialog.oncancel=()=>dialog.remove();
  const ok=button(t('确定','OK'),()=>{});
  ok.type='submit';
  ok.className='primary-button';
  actions.append(button(t('取消','Cancel'),cancel),ok);
  form.append(preview,sync,error,actions);
  function reflect(){
    const size=sheetPaperDimensions({
      ...(paper.value==='custom'?{paperSize:currentId,paperWidth:setup.paperWidth,paperHeight:setup.paperHeight}:{paperSize:Number(paper.value)}),
      orientation:orientation.value,
    });
    scale.disabled=fit.value==='fit';
    width.disabled=height.disabled=!scale.disabled;
    portrait.ariaChecked=String(size.width<=size.height);
    landscape.ariaChecked=String(size.width>size.height);
    const wide=size.width/10, tall=size.height/10;
    preview.style.aspectRatio=String(wide/tall);
    ordering.textContent=order.value==='overThenDown'?'① → ② → ③\n④ → ⑤ → ⑥':'①　③　⑤\n↓　 ↓　 ↓\n②　④　⑥';
    for(const {key,control} of cm) {
      const offset=control.valueAsNumber*100/(key==='left'||key==='right'?wide:tall)+'%';
      if(key==='header')top.style.top=offset;
      else if(key==='footer')bottom.style.bottom=offset;
      else content.style.setProperty(key,offset);
    }
    content.style.justifyContent=horizontal.checked?'center':'start';
    content.style.alignItems=vertical.checked?'center':'start';
    for(const option of Array.from(band.options))option.disabled=option.value==='first'?!first.checked:option.value==='even'&&!even.checked;
    if(band.selectedOptions[0]?.disabled)band.value='odd';
    for(const [key,item] of Object.entries(fields))if(item.parentElement)item.parentElement.hidden=!key.startsWith(band.value);
    for(const preset of header.querySelectorAll<HTMLSelectElement>('[data-band-preset]')){
      const raw=headerField(band.value+preset.dataset.bandPreset).value;
      preset.value=[...preset.options].some(o=>o.value===raw)?raw:'custom';
    }
    showHeadings();
  }
  form.oninput=reflect;
  form.onsubmit=event=>{
    event.preventDefault();
    error.textContent='';
    const row=rows.value.trim(), col=columns.value.trim().toUpperCase();
    const areas=area.value.trim()?area.value.trim().split(',').map(v=>v.trim().toUpperCase()):[];
    const footer=repeatBottom.value.trim();
    const validRows=(v:string)=>{
      const match=/^\$?(\d+):\$?(\d+)$/u.exec(v);
      return match && Number(match[1])>0 && Number(match[1])<=Number(match[2]) && Number(match[2])<=1048576;
    };
    const bad=(footer&&!validRows(footer))||(row&&!validRows(row))||(col&&!/^\$?[A-Z]+:\$?[A-Z]+$/u.test(col))||areas.some(v=>!sheetRange(v));
    if (bad) {visit(output);error.textContent=t('请检查区域、标题行和标题列的方向及地址。','Check print area, row and column references.');return}
    const pageNumber=firstPage.value.trim();
    if(pageNumber&&pageNumber!==auto&&(!/^[1-9]\d*$/u.test(pageNumber)||Number(pageNumber)>4294967295)){
      visit(page);firstPage.focus();error.textContent=t('起始页码应为正整数或自动。','Enter a positive first page number or Auto.');return;
    }
    const numbered=!!pageNumber&&pageNumber!==auto;
    const pageSetup={blackAndWhite:monochrome.checked,
      ...(Number(quality.value)!==dpi?{horizontalDpi:Number(quality.value),verticalDpi:Number(quality.value),usePrinterDefaults:false}:{}),
      ...(numbered?{useFirstPageNumber:true,firstPageNumber:Number(pageNumber)}:setup.useFirstPageNumber?{useFirstPageNumber:false}:{}),
      orientation:reader(option('default','portrait','landscape'))(orientation.value),
      pageOrder:reader(option('downThenOver','overThenDown'))(order.value),
      errors:reader(option('displayed','blank','dash','NA'))(errors.value),
      cellComments:reader(option('none','asDisplayed','atEnd'))(comments.value),
      // fitToPage selects the active mode. Keep the other mode's settings for switching back.
      ...(scale.disabled ? { fitToWidth: width.valueAsNumber, fitToHeight: height.valueAsNumber } : { scale: scale.valueAsNumber }) };
    const printOptions={horizontalCentered:horizontal.checked,verticalCentered:vertical.checked,headings:headings.checked,gridLines:lines.checked};
    const [top,bottom,left,right,header,foot]=cm.map(side=>side.value());
    if(top===undefined||bottom===undefined||left===undefined||right===undefined||header===undefined||foot===undefined)return;
    const pageMargins={top,bottom,left,right,header,footer:foot};
    const headerFooter={...Object.fromEntries(Object.keys(fields).map(key=>[key,bandText(key)])),differentFirst:first.checked,differentOddEven:even.checked};
    const commands:SingleEdit[]=[];
    const measure=reader(optional(shape({value:finite,unit:option('mm','cm','in','pt','pc','pi')})),'page dimension');
    for(const target of [sheet,...other.filter(i=>i.item.checked).map(i=>i.s)]) {
      // Leaving an existing vendor code alone must not resubmit it as a new setting.
      const same = target === sheet && (current.custom ? paper.value==='custom' : Number(paper.value)===currentId);
      const stock = same&&setup.paperSize!==undefined ? {} : paper.value==='custom' ? {...optionalField('paperWidth',measure(setup.paperWidth)),...optionalField('paperHeight',measure(setup.paperHeight))}
        : isSheetPaperSize(Number(paper.value)) ? {paperSize:Number(paper.value),paperWidth:null,paperHeight:null} : {};
      commands.push({kind:'sheet.setProperties',sheetId:stringValue(target.id),fitToPage:scale.disabled},
        {kind:'sheet.setPrintSettings',sheetId:stringValue(target.id),pageSetup:{...pageSetup,...stock},pageMargins,printOptions,headerFooter});
    }
    function defined(name:string,values:string[],previous:unknown) {
      if(values.join(',')===unqualify(previous).join(','))return;
      const prefix="'"+stringValue(sheet.name).replaceAll("'","''")+"'!";
      const formula=values.map(v=>prefix+v.replaceAll('$','').replace(/([A-Z]+|\d+)/gu,'$$$1')).join(',');
      const named={name:name==='Print_Bottom_Titles'?name:'_xlnm.'+name,scopeSheetId:stringValue(sheet.id)};
        commands.push(formula?{...named,kind:'workbook.upsertDefinedName',formula}:{...named,kind:'workbook.deleteDefinedName'});
    }
    defined('Print_Area',areas,sheet.printArea);
    defined('Print_Titles',[row,col].filter(Boolean),sheet.printTitles);
    defined('Print_Bottom_Titles',footer?[footer]:[],sheet.printBottomTitles);
    ok.disabled=true;
    void dispatch({kind:'document.batch',commands}).then(()=>{if(cm.some(({key,value})=>Math.abs(value()-Number(margins[key]??0))>1e-8))saveMargins(pageMargins);cancel()}).catch((reason: unknown)=>{
      error.textContent=String(reason);
      ok.disabled=false;
    });
  };
  visit(pages[initialPage]?.pane??page);
  reflect();
  document.body.append(dialog);
  dialog.showModal();
}
