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
import { readSheetLayout } from './sheet-grid-results.js';
import type { SheetSelection } from './sheet-workbench.js';
import { sheetAddress, sheetAxes, sheetColumnWidth, sheetRange, sheetRowPoints } from '@mokrew/document/sheet-layout';
import { sheetTextFont } from '@mokrew/xlsx-shared/text-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { applySheetCell, diagonalHeaderLabels } from './sheet-cell.js';

export function sheetDiagonalHeader(tools:OfficeTools, selected:()=>SheetSelection|undefined,
  read:(request:Fields)=>Promise<Fields>, batch:(commands:Fields[])=>Promise<void>):MenuAction {
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const title=label('插入斜线表头','Insert diagonal header');
  const rowCaption=label('行标题','Row title'),columnCaption=label('列标题','Column title');
  return {label:title,run:()=>tools.app.act(open)};

  async function open(){
    const target=selected();
    const area=target&&sheetRange(target.range),position=target&&sheetAddress(target.cell);
    if(!target||!area||!position||(target.ranges?.length??1)>1||area.start.row!==area.end.row||
      area.start.column!==area.end.column||area.start.row!==position.row||area.start.column!==position.column)
      throw new Error(label('请选择一个单元格','Select a single cell.'));
    const {sheet:sheetId,cell,range}=target;
    function verify(){
      const current=selected();
      if(current?.sheet!==sheetId||current.cell!==cell||current.range!==range||(current.ranges?.length??1)>1)
        throw new Error(label('选区已更改，请重新选择。','The selection has changed.'));
      if(current.writable===false)throw new Error(label('此单元格不可编辑','This cell cannot be edited.'));
    }
    verify();
    const {expected}=await read({view:'sheet-organization'});
    const projection=await read({view:'workbench',expected});
    const sheet=records(object(projection.workbook).sheets).find(s=>s.id===sheetId);
    const transfer=await read({view:'foreign-clipboard',sheet:sheetId,range:cell,includeFormulaKind:true,expected});
    const record=records(object(transfer.content).cells)[0];
    verify();
    if(!record||!sheet)throw new Error(label('无法读取单元格','Could not read the selected cell.'));
    const native=object(record.content),value=object(native.value),style=object(record.style),border=object(style.border);
    const labels=border.diagonalDown&&!border.diagonalUp?
      diagonalHeaderLabels(records(value.runs).map(run=>({text:stringValue(run.text)}))):undefined;
    const layout=readSheetLayout(sheet.layout) ?? {},axes=sheetAxes(layout);
    const width=axes.columns.size(position.column),height=axes.rows.size(position.row);
    const face=object(style.font);
    const fontSize=Number(face.size)||11;
    const context=document.createElement('canvas').getContext('2d');
    if(context)context.font=sheetTextFont({fontFamily:stringValue(face.name)||'Calibri',fontSize,
      fontStyle:face.italic?'italic':'normal',fontWeight:face.bold?700:400});
    const measure=(text:string)=>context?.measureText(text).width??text.length*fontSize;

    const dialog=element('dialog','sheet-settings sheet-local-dialog');
    dialog.style.inlineSize='min(514px,94vw)';
    dialog.setAttribute('aria-label',title);
    const form=element('form','sheet-local-body');
    const body=element('div','sheet-local-body');
    body.style.gridTemplateColumns='repeat(auto-fit,minmax(min(200px,100%),1fr))';
    body.style.alignItems='center';
    const fields=element('div','sheet-text-fields');
    const row=input(rowCaption,labels?.row??''),column=input(columnCaption,labels?.column??'');
    fields.append(element('strong','',label('双数据表头规格','Two-part header')),field(rowCaption,row),field(columnCaption,column));
    const preview=element('table');
    preview.setAttribute('aria-label',label('预览','Preview'));
    preview.style.cssText='justify-self:center;border:1px solid #aaa;background:#fff;color:#222;border-spacing:0';
    const sample=preview.insertRow().insertCell();
    sample.style.cssText='position:relative;width:154px;height:78px;padding:0';
    body.append(fields,preview);
    const notice=element('div','muted');
    const alert=element('div','sheet-setup-error');
    alert.setAttribute('role','alert');
    const cancel=button(label('取消','Cancel'),()=>dialog.close());
    const ok=button(label('确定','OK'),()=>{},undefined,'primary-button');
    ok.type='submit';
    const actions=element('div','sheet-settings-actions');
    actions.append(cancel,ok);
    form.append(body,notice,alert,actions);
    dialog.append(element('strong','',title+' · '+cell),form);

    const runs=(a:string,b:string,spaces=1)=>[{text:' '.repeat(spaces)},{text:a},{text:'\n'},{text:b}];
    const refresh=()=>{
      const example=runs(row.value||rowCaption,column.value||columnCaption);
      applySheetCell(sample,{ref:cell,row:position.row,column:position.column,value:example.map(r=>r.text).join(''),
        richText:{runs:example},style:{diagonalBorder:{up:false,down:true,style:'thin',color:'#666',width:1}}},{width:154,height:78});
      if(!labels&&(native.kind!=='blank'||record.formula||record.formulaKind))
        notice.textContent=label('确认后将替换 '+cell+' 的原内容。','This will replace the contents of '+cell+'.');
      alert.textContent='';
    };
    const apply=async()=>{
      const a=row.value.trim(),b=column.value.trim();
      if(!a||!b){(!a?row:column).focus();throw new Error(label('请输入行标题和列标题','Enter both titles.'))}
      const outer=Math.max(measure(a),measure(b));
      const desiredWidth=Math.min(255*(layout.columnDigitWidth??7),Math.ceil(outer*2+14));
      const desiredHeight=Math.ceil(fontSize*3+3);
      const pixels=labels?width:Math.max(desiredWidth,width);
      const spaces=Math.max(1,Math.floor((pixels-measure(a)-9)/Math.max(1,measure(' '))));
      const parts=runs(a,b,spaces);
      const text=parts.map(r=>r.text).join('');
      if(text.length>32767)throw new Error(label('标题超出单元格字符限制','The titles exceed the cell text limit.'));
      if(labels&&a===labels.row&&b===labels.column)return;
      const commands:Fields[]=[{kind:'sheet.setTypedCell',sheetId,cell,
        content:{kind:'inlineString',value:{kind:'rich',text,runs:parts}}}];
      if(!labels){
        commands.push({kind:'sheet.setRangeStyle',sheetId,range:cell,style:{
          border:{diagonalUp:false,diagonalDown:true,diagonal:{style:'thin',color:{kind:'rgb',rgb:'FF000000'}}},
          alignment:{vertical:'center',horizontal:'left',wrapText:true,shrinkToFit:false,textRotation:0,indent:0},
        }});
        if(width<desiredWidth)commands.push({kind:'sheet.setColumnProperties',sheetId,min:position.column,max:position.column,
          width:sheetColumnWidth(desiredWidth,layout.columnDigitWidth??7),bestFit:false});
        if(height<desiredHeight)commands.push({kind:'sheet.setRowProperties',sheetId,row:position.row,height:sheetRowPoints(desiredHeight)});
      }
      verify();
      await read({view:'sheet-organization',expected});
      verify();
      if(dialog.open)await batch(commands);
    };
    form.oninput=refresh;
    form.onsubmit=event=>{
      event.preventDefault();
      if(ok.disabled)return;
      cancel.disabled=ok.disabled=true;
      void apply().then(()=>dialog.close()).catch((error: unknown)=>{
        alert.textContent=error instanceof Error?error.message:String(error);
        cancel.disabled=ok.disabled=false;
      });
    };
    dialog.oncancel=event=>{if(ok.disabled)event.preventDefault()};
    dialog.onclose=()=>dialog.remove();
    refresh();
    document.body.append(dialog);
    dialog.showModal();
    row.focus();
  }
}
