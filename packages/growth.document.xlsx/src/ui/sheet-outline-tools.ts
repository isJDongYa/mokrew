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
import type { SourceCommand, SpreadsheetEdit, SheetSelection } from './sheet-workbench.js';
import { itemAt } from '@mokrew/contracts/field-values';
import {sheetRange, sheetRangeAxis} from '@mokrew/document/sheet-layout';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type {SheetOutlineGroup} from './sheet-outline.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Axis = SheetOutlineGroup['axis'];
type Command = SourceCommand<'sheet.setOutline'>;
type GroupEdit = 'group'|'ungroup';

export function sheetOutlineActions(app:Workbench, selection:SheetSelection|undefined,
    groups:readonly SheetOutlineGroup[], protection:Record<string,unknown>|undefined,
    dispatch:(command:SpreadsheetEdit)=>Promise<void>) {
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const area=selection && sheetRange(selection.range);
  const full=area && sheetRangeAxis(area);
  const single=Boolean(area && (selection?.ranges?.length??1)===1);
  const axes:Axis[]=['row','column'];
  const allowed=(axis:Axis)=>!protection?.sheet || protection[axis==='row'?'formatRows':'formatColumns']===false;
  const fits=(axis:Axis)=>single && !!area && (!full || full===axis) && allowed(axis)
    && area.end[axis]-area.start[axis]<1000;
  const matches=(g:SheetOutlineGroup)=>area && (!full || g.axis===full) &&
    (g.first<=area.end[g.axis] && g.last>=area.start[g.axis]
      || g.summary===area.start[g.axis] && g.summary===area.end[g.axis]);
  const local=groups.filter(matches);
  const command=(axis:Axis,action:Command['action'],fields:Pick<Command,'first'|'last'|'level'>={}):Command=>
    ({kind:'sheet.setOutline',sheetId:selection?.sheet??'',axis,action,...fields});
  const submit=(changes:Command[])=>{
    if (selection && changes.length) app.act(()=>dispatch(changes.length===1 ? itemAt(changes, 0) : {kind:'document.batch',commands:changes}));
  };
  const layer=(title:string,alert=false)=>{
    const panel=element('div','menu sheet-outline-dialog');
    panel.setAttribute('role',alert?'alertdialog':'dialog');
    panel.setAttribute('aria-label',title);
    const form=element('form');
    const footer=element('div','sheet-outline-footer');
    const close=()=>app.popups.close(true);
    if (!alert) footer.append(button(t('取消','Cancel'),close));
    const ok=button(t('确定','OK'),()=>form.requestSubmit(),undefined,'primary-button');
    footer.append(ok);
    const show=(focus:HTMLElement=ok)=>{
      const width=alert?420:280,height=alert?168:142;
      panel.append(element('strong','sheet-outline-title',title),form);
      form.append(footer);
      form.onkeydown=event=>{
        if (event.key==='Enter' && event.target!==ok && !(event.target instanceof HTMLButtonElement)) {
          event.preventDefault();
          form.requestSubmit();
        }
      };
      app.popups.open(new DOMRect(Math.max(8,(innerWidth-width)/2),Math.max(8,(innerHeight-height)/2),0,0),panel,true,false);
      focus.focus({preventScroll:true});
    };
    return {form,show,close};
  };
  function missing() {
    const dialog=layer(t('取消组合','Ungroup'),true);
    const message=t('不能取消组合。请选定明细数据行或者列，再进行分组，可以建立分级显示。',
      'Cannot ungroup. Select detail rows or columns and group them to create an outline.');
    dialog.form.append(element('div','sheet-outline-warning',message));
    dialog.form.onsubmit=e=>{e.preventDefault();dialog.close()};
    dialog.show();
  }
  function edit(action:GroupEdit) {
    if (!area || !axes.some(fits)) return;
    const remove=action==='ungroup';
    const eligible=(axis:Axis)=>fits(axis) && (!remove || local.some(g=>g.axis===axis));
    if (remove && !axes.some(eligible)) return missing();
    const apply=(axis:Axis)=>{
      const first=area.start[axis],last=area.end[axis];
      const group=local.filter(g=>g.axis===axis).sort((a,b)=>b.level-a.level)[0];
      const range=remove && group && first===last ? {first:group.first,last:group.last} : {first,last};
      submit([command(axis,action,range)]);
    };
    if (full) return apply(full);
    const dialog=layer(remove?t('取消组合','Ungroup'):t('创建组','Group'));
    const choices=element('div','sheet-outline-options');
    const radios=axes.map(axis=>{
      const label=axis==='row'?t('行','Rows'):t('列','Columns');
      const field=element('label');
      const radio=input(label,'','radio');
      radio.name='outline-axis';
      radio.value=axis;
      radio.disabled=!fits(axis);
      field.append(radio,element('span','',label));
      choices.append(field);
      return radio;
    });
    const first=radios.find((_,index)=>eligible(itemAt(axes,index)));
    if(first)first.checked=true;
    dialog.form.append(choices);
    dialog.form.onsubmit=e=>{
      e.preventDefault();
      const axis=axes.find((_,index)=>radios[index]?.checked);
      dialog.close();
      if (!axis || !eligible(axis)) return missing();
      apply(axis);
    };
    dialog.show(first);
  }
  const activeAxes=axes.filter(axis=>groups.some(group=>group.axis===axis));
  const canClear=Boolean(selection && (activeAxes.length?activeAxes:axes).every(allowed));
  const clear=()=>{if (canClear) submit(activeAxes.map(axis=>command(axis,'clear')))};
  function detail(collapse:boolean) {
    const targets=axes.flatMap(axis=>{
      if (!allowed(axis) || !single) return [];
      const match=local.filter(group=>group.axis===axis && group.collapsed!==collapse)
        .sort((a,b)=>collapse?b.level-a.level:a.level-b.level);
      return match.slice(0,1).map(({first,last,level})=>command(axis,collapse?'collapse':'expand',{first,last,level}));
    });
    // The editor keeps both detail buttons available whenever this sheet has groups.
    // Outside the selected groups they leave the sheet and undo stack unchanged.
    return single && activeAxes.some(allowed)?()=>submit(targets):undefined;
  }
  return {edit,canEdit:axes.some(fits),clear,canClear,expand:detail(false),collapse:detail(true)};
}
