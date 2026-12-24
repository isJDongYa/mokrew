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
import { pdfOperation, type PdfOperation, type PdfEdit } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import type { PdfSelectedWidget } from './pdf-selection.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { omitUndefined, optionalField, itemAt, isList, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { openPdfPlacementForm, type PdfPagePlacement } from './pdf-page-placement.js';
import { pdfWidgetBox } from './pdf-selection-transform.js';

const fieldTypes: readonly [type: string, label: Caption, icon: string][] = [
  ['text', ['文本域', 'Text field'], 'type'], ['choice', ['下拉选择域', 'Dropdown'], 'list'],
  ['checkbox', ['复选框', 'Checkbox'], 'square-check'], ['radio', ['单选按钮组', 'Radio group'], 'circle-dot'],
  ['signature', ['签名域', 'Signature field'], 'signature'], ['button', ['按钮', 'Pushbutton'], 'square'],
];

const fieldAlignments = [
  ['left',['以主字段左对齐','Align left to primary'],'align-start-vertical'],
  ['top',['以主字段顶端对齐','Align top to primary'],'align-start-horizontal'],
  ['horizontal',['水平等距分布','Distribute horizontally'],'distribute-horizontal'],
  ['vertical',['垂直等距分布','Distribute vertically'],'distribute-vertical'],
] as const;
type WidgetAlignment = typeof fieldAlignments[number][0];
type SelectedGeometry = PdfSelectedWidget & { box:NonNullable<ReturnType<typeof pdfWidgetBox>> };

function fieldLayoutOffsets(entries: SelectedGeometry[], alignment: WidgetAlignment, rotation: number) {
  const axis=itemAt([
    [[1,0],[0,-1]], [[0,1],[1,0]], [[-1,0],[0,1]], [[0,-1],[-1,0]],
  ] as const, Math.round(((rotation%360)+360)%360/90)%4);
  const [ax,ay]=axis[alignment==='left' || alignment==='horizontal' ? 0 : 1];
  const positions=entries.map(({box,field,widget})=>{
    const [left,bottom,right,top]=box;
    const a=left*ax+bottom*ay,b=right*ax+top*ay;
    return {box,field,widget,start:Math.min(a,b),end:Math.max(a,b)};
  });
  const arrange=(item:typeof positions[number],start:number)=>{
    const offset=start-item.start;
    return { ...item,x:item.box[0]+ax*offset,y:item.box[1]+ay*offset,offset };
  };
  if (alignment==='left' || alignment==='top') return positions.map(item=>arrange(item,itemAt(positions, positions.length-1).start));
  const sorted=positions.sort((a,b)=>a.start-b.start || a.end-b.end);
  const occupied=sorted.reduce((length,item)=>length+item.end-item.start,0);
  const gap=(itemAt(sorted, sorted.length-1).end-itemAt(sorted, 0).start-occupied)/(sorted.length-1);
  if (gap<-.001) return;
  let pointer=itemAt(sorted, 0).start;
  return sorted.map(item=>{
    const position=arrange(item,pointer);
    pointer+=item.end-item.start+Math.max(0,gap);
    return position;
  });
}

export function pdfFieldGroupTools(view:OfficeView<PdfEdit>, entries:readonly PdfSelectedWidget[], all:Fields[],
  pageNumber:number,crop:number[],rotation:number) {
  const {tools}=view;
  const selected=entries.flatMap(entry=>{
    const box=pdfWidgetBox(entry.widget);
    return box ? [{...entry,box}] : [];
  });
  if(!isBox(crop))return [];
  const [left,bottom,right,top]=crop;
  const dispatch=(edits:Fields[])=>edits.length ? tools.dispatch(edits.length===1 ? pdfOperation(itemAt(edits, 0)) : {operation:'batch',edits:edits.map(pdfOperation)}) : undefined;
  const layout=tools.action(['对齐或分布字段','Align or distribute fields'],'align-start-vertical',anchor=>
    tools.app.popups.menu(anchor.getBoundingClientRect(),fieldAlignments.map(([key,label,icon])=>({
      label:tools.label(label),icon,disabled:selected.length<(key==='left'||key==='top' ? 2 : 3),
      run:()=>tools.app.act(async()=>{
        const positions=fieldLayoutOffsets(selected,key,rotation);
        if (!positions) throw new Error(tools.label(['所选字段之间没有足够的分布空间。','The selected fields need more room for equal spacing.']));
        const edits=positions.flatMap(({x,y,box,field,widget,offset})=>{
          if (Math.abs(offset)<.001) return [];
          const width=box[2]-box[0],height=box[3]-box[1];
          if (x<left-.001 || y<bottom-.001 || x+width>right+.001 || y+height>top+.001) {
            throw new Error(tools.label(['调整会将字段移出可见页面。','This layout would place a field outside the visible page.']));
          }
          return [{operation:'updateFormField',pageNumber,fieldId:field.id,widgetId:widget.id,x,y,width,height}];
        });
        await dispatch(edits);
      }),
    }))),{disabled:selected.length<2});
  layout.setAttribute('aria-haspopup','menu');
  const supported=selected.length>0 && selected.every(({field})=>['Tx','Ch','Btn'].includes(stringValue(field.type))
    && !(field.type==='Btn' && numeric(field.flags)&((1<<15)|(1<<16))));
  const duplicate=tools.action(['复制为独立字段','Duplicate as independent fields'],'copy',anchor=>{
    const occupied=new Set(all.map(field=>stringValue(field.name)));
    const base=selected.map(({field})=>{
      const stem=stringValue(field.partialName).replaceAll('.','_') || 'Field';
      let index=1,title=stem+'_copy';
      while ([...occupied].some(name=>name===title || name.startsWith(title+'.'))) title=stem+'_copy_'+(++index);
      occupied.add(title);
      return title;
    });
    const location=anchor.getBoundingClientRect();
    tools.app.form(location,selected.map(({field},i)=>({
      id:String(i),label:tools.label(['独立字段名','Independent field name'])+' · '+stringValue(field.name),...optionalField('value', base[i]),
    })),async values=>{
      const edits=selected.map(({field,widget,box},i)=>{
        const [x1,y1,x2,y2]=box;
        const dx=Math.min(16,right-x2)>=8 ? Math.min(16,right-x2) : -Math.min(16,x1-left);
        const dy=Math.min(20,y1-bottom)>=8 ? -Math.min(20,y1-bottom) : Math.min(20,top-y2);
        if (Math.abs(dx)<.01 && Math.abs(dy)<.01) {
          throw new Error(tools.label(['页面内没有空间偏移副本。','There is no room to offset the copy on the page.']));
        }
        return {operation:'duplicateFormField',pageNumber,fieldId:field.id,widgetId:widget.id,name:values[String(i)],x:x1+dx,y:y1+dy};
      });
      await dispatch(edits);
    });
  },{disabled:!supported});
  duplicate.title=tools.label(['副本保留当前值和外观。原字段保留动作与计算。',
    'Copies keep the current values and appearances. Actions and calculations stay with the source fields.']);
  return [layout,duplicate];
}

export function pdfFieldTools(view: OfficeView<PdfEdit>, fields: Fields[], pageNumber: number, point: { x: number; y: number },
  fieldOptions: (field: Fields) => OfficeOption[], place?: (label:Caption, setup:(placement:PdfPagePlacement)=>void)=>void) {
  const { tools } = view;
  const dispatch = (operation: PdfOperation['operation'], values: Fields) => tools.dispatch(pdfOperation({ operation, pageNumber, ...values }));
  const text = (id: string, label: Caption, value = ''): OfficeField => ({ id, label, value });
  const size = (id: string, label: Caption, value: number): OfficeField => ({ id, label, type: 'number', value: String(value) });
  const controls = (spec: OfficeField[]) => spec.map(item => omitUndefined({ ...item, label: tools.label(item.label), step: item.type === 'number' ? 'any' : undefined,
    options: item.options?.map(([value, label]) => ({ value, label: tools.label(label) })) }));
  function addFields(caption:Caption, direct:boolean) {
    const command=tools.action(caption, 'plus', anchor => tools.app.popups.menu(anchor,
    fieldTypes.map(([type, label, icon]) => ({ label: tools.label(label), icon,
      run: () => {
        const setup=(placement?:PdfPagePlacement)=>{
          const box=placement?.box;
          const width=box ? box[2]-box[0] : type==='checkbox' ? 24 : 148;
          const height=box ? box[3]-box[1] : type==='signature' ? 48 : 26;
          const input=[text('name',['字段名','Field name']),text('description',['字段说明','Field description']),
            size('width',['宽度（pt）','Width (pt)'],Math.round(width*100)/100),
            size('height',['高度（pt）','Height (pt)'],Math.round(height*100)/100)];
          if (type==='choice' || type==='radio') input.push({id:'options',label:type==='radio' && placement
            ? ['共享字段选项（每行一个）','Shared field options (one per line)'] : ['选项（每行一个）','Options (one per line)'],
            type:'textarea',value:type==='radio' ? 'Option 1\nOption 2' : ''});
          if (type==='button') input.push(text('caption',['按钮文字','Button caption'],'Button'));
          const configure=(values:Record<string,string>)=>tools.dispatch(pdfOperation({ operation:'addFormField',
            pageNumber:placement?.page ?? pageNumber, ...(box ? {x:box[0],y:box[3]} : point),fieldType:type,
            name:values.name,description:values.description,width:Number(values.width),height:Number(values.height),
            ...(values.caption===undefined ? {} : {caption:values.caption}),
            ...(values.options===undefined ? {} : {options:values.options.split(/\r?\n/u).map(value=>value.trim()).filter(Boolean)}),
          }));
          if (placement) openPdfPlacementForm(tools.app,placement,controls(input),configure);
          else tools.app.form(anchor,controls(input),configure);
        };
        if (direct) place?.(label,setup);
        else setup();
      },
    }))),{disabled:direct&&!place});
    command.setAttribute('aria-haspopup','menu');
    return command;
  }
  const addField=addFields(['添加表单字段','Add form field'],false);
  const placeField=addFields(['在页上创建字段','Create a field on page'],true);

  const targets = fields.filter(field => typeof field.ref === 'string' && typeof field.name === 'string');
  type Entry = { label: string; field: Fields };
  const entries = (items: Fields[]): Entry[] => items.map(field => ({ label: stringValue(field.name), field }));
  const edit = <T extends Entry>(label: Caption, icon: string, items: T[], specs: (entry: T) => OfficeField[],
    command: (entry: T, values: Record<string, string>) => Fields) => {
    const button = tools.action(label, icon, anchor => tools.app.popups.menu(anchor, items.map(entry => ({ label: entry.label,
      run: () => tools.app.form(anchor, controls(specs(entry)), values => dispatch('updateFormField', {
        fieldId: entry.field.id, ...command(entry, values),
      })),
    }))), { disabled: items.length === 0 });
    button.setAttribute('aria-haspopup', 'menu');
    return button;
  };
  const removable=targets.filter(field=>field.terminal && (field.type!=='Sig'||field.signatureStatus==='unsigned'));
  const remove=tools.form(['删除表单字段','Delete form field'],'trash-2',[
    {id:'id',label:['字段及其所有控件','Field and all its widgets'],value:stringValue(removable[0]?.id),
      options:removable.map(field=>[stringValue(field.id),[stringValue(field.name),stringValue(field.name)]])},
  ],removable.length ? values=>({operation:'deleteFormFields',fieldIds:[values.id]}) : undefined);
  const rename = edit(['重命名字段', 'Rename field'], 'pencil', entries(targets), ({ field }) => [
    text('name', ['字段名', 'Field name'], stringValue(field.partialName)),
  ], (_, values) => ({ partialName: values.name }));
  const description = edit(['编辑字段说明', 'Edit field description'], 'message-square', entries(targets), ({ field }) => [
    text('description', ['字段说明', 'Field description'], stringValue(field.alternateName)),
  ], (_, values) => ({ alternateName: values.description }));
  const multi = (field: Fields) => field.type === 'Ch' && Boolean(numeric(field.flags) & (1 << 21));
  const defaultable = targets.filter(field => field.terminal !== false && ['Tx', 'Ch', 'Btn'].includes(stringValue(field.type))
    && !(field.type === 'Btn' && (numeric(field.flags) & (1 << 16))));
  const defaultValue = edit(['编辑字段默认值', 'Edit field default'], 'rotate-ccw', entries(defaultable), ({ field }) => {
    const options = fieldOptions(field);
    if (field.type === 'Btn' && !options.some(([value]) => value === 'Off')) options.unshift(['Off', ['关闭', 'Off']]);
    const value = isList(field.defaultValue) ? field.defaultValue.join('\n') : stringValue(field.defaultValue);
    const selectValue = options.length && !multi(field) && !(field.type === 'Ch' && (numeric(field.flags) & (1 << 18)));
    return [{ id: 'mode', label: ['默认值操作', 'Default value action'], value: 'set', options: [
      ['set', ['设置默认值', 'Set default']], ['clear', ['移除本字段的默认值', 'Remove this default']],
    ] }, { id: 'value', label: multi(field) ? ['默认值（每行一个）', 'Default values (one per line)'] : ['默认值', 'Default value'],
      value: selectValue && !options.some(([key]) => key === value) ? itemAt(options, 0)[0] : value,
      type: multi(field) ? 'textarea' : 'text', ...(selectValue ? { options: options } : {}) }];
  }, ({ field }, values) => ({ defaultValue: values.mode === 'clear' ? null
    : multi(field) ? (values.value ?? '').split(/\r?\n/u).filter(value => value.length) : values.value }));
  const widgets = targets.flatMap(field => records(field.widgets).flatMap<Fields & {rect:[number,number,number,number]}>(widget =>
    widget.pageNumber === pageNumber && typeof widget.ref === 'string' && isBox(widget.rect) ? [{...widget,rect:widget.rect}] : [])
    .map((widget, index, matches) => {
      const choice = records(object(widget.appearance).normal).map(state => stringValue(state.state)).find(state => state && state !== 'Off');
      return { label: stringValue(field.name) + (matches.length > 1 ? ' · ' + (choice || index + 1) : ''), field, widget };
    }));
  const resize = edit(['调整字段尺寸', 'Resize field'], 'move', widgets, ({ widget }) => {
    const [left, bottom, right, top] = widget.rect;
    return [size('page',['控件所在页','Widget page'],pageNumber),
      size('x', ['左位置（pt）', 'Left position (pt)'], left), size('y', ['下位置（pt）', 'Bottom position (pt)'], bottom),
      size('width', ['宽度（pt）', 'Width (pt)'], right - left), size('height', ['高度（pt）', 'Height (pt)'], top - bottom)];
  }, ({ widget }, values) => {
    const rect = widget.rect;
    const x = Number(values.x), y = Number(values.y);
    return { widgetId: widget.id,targetPageNumber:Number(values.page), width: Number(values.width), height: Number(values.height),
      ...(x === rect[0] ? {} : { x }), ...(y === rect[1] ? {} : { y }) };
  });
  const pushbuttons = widgets.filter(({ field }) => field.type === 'Btn' && Boolean(numeric(field.flags) & (1 << 16)));
  const calculated=targets.filter(field=>field.terminal && field.type==='Tx' && !field.dateFormat);
  const configure = tools.action(['配置表单动作', 'Configure form action'], 'mouse-pointer-2', anchor => tools.app.popups.menu(anchor,
    [...pushbuttons.map(({ label, field, widget }) => ({ label, run: () => {
      const current = object(widget.action);
      const references = isList(current.fieldRefs) ? current.fieldRefs : [];
      const fieldNames = [...(isList(current.fieldNames) ? current.fieldNames : []),
        ...fields.filter(field => references.includes(field.ref)).map(field => stringValue(field.name))];
      const actions: OfficeOption[] = [['none', ['不触发动作', 'No action']], ['all', ['重置所有字段', 'Reset all fields']],
        ['include', ['只重置指定字段', 'Reset selected fields']], ['exclude', ['重置其他字段', 'Reset other fields']]];
      tools.app.form(anchor, controls([
        { id: 'action', label: ['表单动作', 'Form action'], options: actions,
          value: current.type !== 'ResetForm' ? 'none' : !current.fieldsSpecified ? 'all' : current.exclude ? 'exclude' : 'include' },
        { id: 'fields', label: ['限定字段名（每行一个）', 'Qualified field names (one per line)'], type: 'textarea', value: fieldNames.join('\n') },
      ]), values => {
        const selected = values.action === 'include' || values.action === 'exclude';
        const names = (values.fields ?? '').split(/\r?\n/u).map(value => value.trim()).filter(Boolean);
        if (selected && !names.length) throw new Error(tools.label(['请输入至少一个字段名', 'Enter at least one field name']));
        return dispatch('setFormAction', { fieldId: field.id, widgetId: widget.id,
          action: values.action === 'none' ? 'none' : 'reset', ...(selected ? { fieldNames: names, exclude: values.action === 'exclude' } : {}) });
      });
    } })),...calculated.map(field=>({
      label:tools.label(['计算 · ','Calculate · '])+stringValue(field.name),
      run:()=>{
        const rule=object(object(field.calculation).rule);
        tools.app.form(anchor,controls([
          {id:'operation',label:['计算方式','Calculation'],value:stringValue(rule.operation)||'SUM',
            options:[['SUM',['求和','Sum']],['PRD',['乘积','Product']],['AVG',['平均值','Average']],
              ['MIN',['最小值','Minimum']],['MAX',['最大值','Maximum']]]},
          {id:'fields',label:['来源字段名（每行一个）','Source field names (one per line)'],type:'textarea',
            value:isList(rule.names)?rule.names.join('\n'):''},
        ]),values=>dispatch('setFormAction',{fieldId:field.id,action:'calculate',
          rule:{operation:values.operation,names:(values.fields??'').split(/\r?\n/u).map(n=>n.trim()).filter(Boolean)}}));
      },
    }))]), { disabled: !pushbuttons.length && !calculated.length });
  return { addField, placeField, remove, rename, description, defaultValue, resize, configure };
}
