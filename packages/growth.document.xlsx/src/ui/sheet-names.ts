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
import type { SingleEdit, SpreadsheetEdit } from './sheet-workbench.js';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openSheetNames(app: Workbench, anchor: HTMLElement, sheets: Fields[], preferredReference: string,
  readNames: () => Fields[], dispatch: (command: SpreadsheetEdit) => Promise<void>,read:(request:Fields)=>Promise<Fields>): void {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const workbook = local('工作簿','Workbook');
  const scopes = new Map(sheets.filter(item=>item.kind==='worksheet' || item.kind===undefined)
    .map(item=>[stringValue(item.id),stringValue(item.name)]));
  const panel = element('div','menu form-popover sheet-name-manager');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',local('名称管理器','Name manager'));
  const sourceName = input(local('名称','Name'),'', 'text');
  sourceName.required = true;
  const formulaField = input(local('引用位置','Refers to'),preferredReference,'text');
  formulaField.required = true;
  const scopeField = scope('',local('新名称作用域','New name scope'));
  const creation = element('form','sheet-name-create');
  const create = element('button','primary-button',local('新建名称','Create name'));
  create.type = 'submit';
  create.setAttribute('aria-label',local('新建名称','Create name'));
  creation.append(field(local('名称','Name'),sourceName),field(local('引用位置','Refers to'),formulaField),
    field(local('作用域','Scope'),scopeField),create);
  const list = element('div','sheet-name-list');
  list.setAttribute('aria-label',local('定义名称','Defined names'));
  const status = element('p','muted');
  status.setAttribute('role','status');
  const close = button(local('关闭','Close'),() => app.popups.close(true),undefined,'flat-button');
  const footer = element('div','actions');
  footer.append(close);
  const contents = element('div','sheet-name-manager-content');
  const search=input(local('搜索名称或引用','Find name or reference'),'','search');
  const filter=element('select');
  filter.setAttribute('aria-label',local('筛选名称','Filter names'));
  filter.append(new Option(local('全部名称','All names'),''),
    new Option(local('工作簿名称','Workbook names'),'book'),new Option(local('工作表名称','Worksheet names'),'sheet'),
    new Option(local('表格名称','Table names'),'table'),new Option(local('含错误的名称','Names with errors'),'error'));
  const comment=input(local('备注','Comment'),'');
  comment.maxLength=255;
  creation.insertBefore(field(local('备注','Comment'),comment),create);
  const filters=element('div','actions');
  filters.append(search,filter);
  search.oninput=render;
  filter.onchange=render;
  const overview=element('table','sheet-names-overview');
  const columns=overview.createTHead().insertRow(),rows=overview.createTBody();
  for(const title of [local('名称','Name'),local('数值','Value'),local('引用位置','Refers to'),local('范围','Scope'),local('备注','Comment')]){
    const cell=element('th','',title);cell.scope='col';columns.append(cell);
  }
  const scroll=element('div','sheet-names-scroll');scroll.append(overview);
  contents.append(filters,scroll,creation,list,status,footer);
  const previews=new Map<string,Promise<string>>();
  function summarize(name:string,value:string,reference:string,scope:string,note:string){
    const row=rows.insertRow();row.dataset.name=name;
    for(const content of [name,value,reference,scope,note]){
      const cell=row.insertCell();cell.textContent=cell.title=content;
    }
    return row;
  }
  panel.append(contents);

  function scope(active:string,caption:string) {
    const control = element('select');
    control.setAttribute('aria-label',caption);
    control.append(new Option(workbook,''),...Array.from(scopes,([id,name])=>new Option(name,id)));
    control.value = active;
    return control;
  }
  let busy = false;
  const run = async (command: SpreadsheetEdit, after?: () => void) => {
    if (busy) return;
    busy = true;
    panel.setAttribute('aria-busy','true');
    status.textContent = '';
    try {
      await dispatch(command);
      after?.();
      if (panel.isConnected) render();
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      busy = false;
      panel.removeAttribute('aria-busy');
    }
  };

  function render() {
    const test=(...values:unknown[])=>values.join(' ').toLowerCase().includes(search.value.trim().toLowerCase());
    const names = readNames().filter(n=>test(n.name,n.formula,n.comment,n.value) &&
      (!filter.value || filter.value==='book' && !n.scopeSheetId || filter.value==='sheet' && !!n.scopeSheetId ||
       filter.value==='error' && /#(REF!|DIV\/0!|N\/A|NAME\?|VALUE!|NUM!)/u.test(String(n.formula)+' '+String(n.value))));
    rows.replaceChildren();
    list.replaceChildren(...names.map(record => {
      const name = stringValue(record.name);
      const current = stringValue(record.scopeSheetId);
      const row = element('div','sheet-name-row');
      row.dataset.name = name;
      row.dataset.scope = current;
      const caption = element('div','sheet-name-target');
      const expression=stringValue(record.formula);
      summarize(name,String(record.value??'')+(record.multiple?' …':''),'='+expression.replace(/^=/u,''),
        scopes.get(current)??workbook,stringValue(record.comment));
      const reference = input(local('引用位置','Refers to')+' · '+name,expression);
      const note=input(local('备注','Comment')+' · '+name,stringValue(record.comment));
      note.maxLength=255;
      const referenceControls = element('div','sheet-name-reference');
      const newReference = () => reference.value.replace(/^=/u,'');
      const applyReference = button(local('更新引用','Update reference'),() => void run({
        kind:'workbook.upsertDefinedName',name,...optionalField('scopeSheetId',current || undefined),formula:newReference(),comment:note.value,
      }),'check','flat-button');
      const updateReferenceState = () => { applyReference.disabled = !newReference().trim() || newReference()===expression && note.value===stringValue(record.comment) };
      note.oninput=updateReferenceState;
      reference.addEventListener('input',updateReferenceState);
      reference.addEventListener('change',updateReferenceState);
      reference.addEventListener('keydown',event=>{
        if (event.isComposing) return;
        if (event.key==='Enter') {
          event.preventDefault();
          applyReference.click();
        } else if (event.key==='Escape' && reference.value!==expression) {
          event.preventDefault();
          event.stopPropagation();
          reference.value = expression;
          updateReferenceState();
        }
      });
      updateReferenceState();
      referenceControls.append(reference,applyReference);
      const value=element('output','sheet-name-value',local('值 ','Value ')+String(record.value??'')+(record.multiple?' …':''));
      const nameControls=element('div','sheet-name-reference');
      const updatedName=input(local('名称','Name')+' · '+name,name);
      updatedName.maxLength=255;
      const rename=button(local('重命名','Rename')+' · '+name,()=>void run({
        kind:'workbook.renameDefinedName',name,newName:updatedName.value.trim(),
        ...(current?{scopeSheetId:current}:{}),
      }),'pencil','flat-button');
      rename.disabled=true;
      updatedName.oninput=()=>{rename.disabled=!updatedName.value.trim()||updatedName.value.trim()===name};
      updatedName.onkeydown=event=>{
        if (event.isComposing) return;
        if (event.key==='Enter') {event.preventDefault();rename.click()}
        if (event.key==='Escape' && updatedName.value!==name) {
          event.preventDefault();event.stopPropagation();updatedName.value=name;rename.disabled=true;
        }
      };
      nameControls.append(updatedName,rename);
      caption.append(nameControls,value,referenceControls,note);
      caption.title=expression;
      const next = scope(current,local('作用域','Scope')+' · '+name);
      const update = button(local('更改作用域','Change scope'),() => void run({
        kind:'workbook.moveDefinedNameScope',name,...optionalField('scopeSheetId',current || undefined),...optionalField('destinationScopeSheetId',next.value || undefined),
      }),undefined,'flat-button');
      update.disabled = true;
      next.addEventListener('change',() => {update.disabled = next.value === current});
      const remove = button(local('删除名称','Delete name'),() => void run({
        kind:'workbook.deleteDefinedName',name,...optionalField('scopeSheetId',current || undefined),
      }),'trash-2');
      row.append(caption,next,update,remove);
      return row;
    }));
    if (!filter.value || filter.value==='table') for (const item of sheets) for (const table of records(item.tables)) {
      const name=stringValue(table.displayName)||stringValue(table.name);
      if (!name || !test(name,item.name,table.range)) continue;
      const row=element('div','sheet-table-name');
      row.dataset.name=name;
      const area=sheetRange(stringValue(table.range));
      if(!area)continue;
      const first=area.start.row+Number(table.headerRowCount??1);
      const last=area.end.row-Number(table.totalsRowCount??(table.totalsRowShown?1:0));
      const sheet=stringValue(item.name);
      const owner=/^[\p{L}_][\p{L}0-9_.]*$/u.test(sheet)?sheet:"'"+sheet.replaceAll("'","''")+"'";
      const ref=first>last?'#REF!':'='+owner+'!$'+sheetColumn(area.start.column)+'$'+first+':$'+sheetColumn(area.end.column)+'$'+last;
      const summary=summarize(name,first<=last?'…':'',ref,workbook,stringValue(table.comment));
      if(first<=last){
        const cached=previews.get(ref)??read({view:'grid',sheet:item.id,rowStart:first,columnStart:area.start.column,
          rowCount:1,columnCount:Math.min(3,area.end.column-area.start.column+1)}).then(data=>{
            const cells=records(records(data.rows)[0]?.cells);
            return '{'+cells.map(c=>JSON.stringify(c.value??'')).join(', ')+
              (first<last||area.end.column-area.start.column>=3?', …':'')+'}';
          }).catch(()=>local('暂不可用','Unavailable'));
        previews.set(ref,cached);
        void cached.then(value=>{if(summary.isConnected)itemAt(summary.cells, 1).textContent=itemAt(summary.cells, 1).title=value});
      }
      const remove=button(local('删除名称','Delete name')+' · '+name,()=>{},'trash-2');
      remove.disabled=true;
      remove.title=local('表名请在表格工具中管理','Manage table names from Table tools');
      row.append(element('strong','',name),element('span','',local('表格','Table')+' · '+item.name+'!'+table.range),remove);
      list.append(row);
    }
    if (!list.children.length) list.append(element('p','muted',local('暂无自定义名称','No defined names')));
  }

  creation.addEventListener('submit',event=>{
    event.preventDefault();
    const name = sourceName.value.trim();
    const scopeSheetId = scopeField.value;
    if (sheets.some(item=>records(item.tables).some(table=>String(table.displayName??table.name).toLowerCase()===name.toLowerCase()))) {
      status.textContent=local('名称与现有表格同名。','A table already uses that name.');
      return;
    }
    if (readNames().some(record => stringValue(record.name).toLocaleLowerCase('und') === name.toLocaleLowerCase('und')
        && stringValue(record.scopeSheetId) === scopeSheetId)) {
      status.textContent=local('此作用域中已有同名名称。','A name in this scope already uses that spelling.');
      return;
    }
    void run({kind:'workbook.upsertDefinedName',name,formula:formulaField.value.replace(/^=/u,''),
      comment:comment.value,...optionalField('scopeSheetId',scopeSheetId || undefined)},() => {sourceName.value='';comment.value=''});
  });
  render();
  app.popups.open(anchor.getBoundingClientRect(),panel);
  sourceName.focus();
}

export function createNamesFromLabels(app:Workbench,anchor:HTMLElement,selection:string,sheet:string,prefix:string,
  existing:string[],read:(fields:Fields)=>Promise<Fields>,dispatch:(fields:SpreadsheetEdit)=>Promise<void>) {
  const area=sheetRange(selection);
  if (!area) return;
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const {start,end}=area;
  const caption=local('根据所选内容创建名称','Create names from selection');
  const panel=element('form','menu form-popover sheet-names-from-labels');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',caption);
  const options=element('div','sheet-label-sides');
  const sides=[local('首行','Top row'),local('最左列','Left column'),local('末行','Bottom row'),local('最右列','Right column')].map((text,i)=>{
    const c=input(text,'','checkbox');
    c.checked=i===0&&end.row>start.row || i===1&&end.row===start.row&&end.column>start.column;
    c.disabled=i%2===0 ? end.row===start.row : end.column===start.column;
    options.append(field(text,c));
    return c;
  });
  const status=element('p','muted');
  status.setAttribute('role','status');
  const accept=element('button','primary-button',local('确定','OK'));
  accept.type='submit';
  panel.append(element('strong','',caption),element('code','',prefix+selection),options,status,accept);
  const address=(row:number,col:number)=>'$'+sheetColumn(col)+'$'+row;
  panel.onsubmit=event=>{
    event.preventDefault();
    if (accept.disabled) return;
    const [top=0,left=0,bottom=0,right=0]=sides.map(c=>Number(!c.disabled&&c.checked));
    const r1=start.row+top,r2=end.row-bottom,c1=start.column+left,c2=end.column-right;
    if (r1>r2 || c1>c2 || !(top||left||bottom||right)) {
      status.textContent=local('请保留标题和数据区域。','Select labels and keep at least one data cell.');
      return;
    }
    accept.disabled=true;
    app.act(async()=>{
      try {
        const taken=new Set(existing.map(x=>x.toLowerCase()));
        const commands:SingleEdit[]=[];
        for (const [index,c] of sides.entries()) {
          if (!c.checked || c.disabled) continue;
          const horizontal=index%2===0;
          const fixed=index===0?start.row:index===1?start.column:index===2?end.row:end.column;
          const last=horizontal?c2:r2;
          for (let first=horizontal?c1:r1;first<=last;first+=128) {
            const length=Math.min(last-first+1,128);
            const data=await read({view:'grid',sheet,rowStart:horizontal?fixed:first,columnStart:horizontal?first:fixed,
              rowCount:horizontal?1:length,columnCount:horizontal?length:1});
            if (!panel.isConnected) return;
            for (const cell of records(data.rows).flatMap(row=>records(row.cells))) {
              const source=sheetRange(stringValue(cell.ref))?.start;
              if (!source) continue;
              const name=String(cell.value??'').trim().replace(/\s+/gu,'_');
              if (!name) continue;
              if (taken.has(name.toLowerCase())) throw new Error(local('名称重复，未写入 ','Duplicate name, no changes made ')+name);
              taken.add(name.toLowerCase());
              const range=horizontal ? [address(r1,source.column),address(r2,source.column)] :
                [address(source.row,c1),address(source.row,c2)];
              commands.push({kind:'workbook.upsertDefinedName',name,formula:prefix+range.join(':')});
            }
          }
        }
        if (!commands.length) throw new Error(local('未找到可用的标题','No usable labels'));
        await dispatch({kind:'document.batch',commands});
        app.popups.close();
      } catch (e) { status.textContent=e instanceof Error?e.message:String(e) }
      finally { accept.disabled=false }
    });
  };
  app.popups.open(anchor.getBoundingClientRect(),panel);
  sides.find(c=>!c.disabled)?.focus();
}
