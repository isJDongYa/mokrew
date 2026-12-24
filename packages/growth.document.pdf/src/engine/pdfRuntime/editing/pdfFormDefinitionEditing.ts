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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import type { ObjectWriter, Entries } from './pdfCatalogWriter.js';
import type { FormInput } from './pdfFormEditingValues.js';
import type { PdfFormFieldSnapshot, PdfAnnotationSnapshot } from '../pdfTypes.js';
import type { PdfStreamValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfPushbuttonField, validatePdfButtonFieldValue } from './pdfButtonFieldEditing.js';
import { pdfChoiceFieldSelection, validatePdfChoiceFieldValue } from './pdfChoiceFieldEditing.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { pdfCalculationScript, pdfNumberAppearance } from '../document/pdfStandardFormRules.js';
import { createFormTextAppearanceStream, encodeFormValue, formTextAppearancePlan } from './pdfTextAppearanceEditing.js';

interface FieldSettings {
    widgetId: string;
    readOnly?: boolean;
    required?: boolean;
    visibility?: 0 | 2 | 4 | 36;
    multiline?: boolean;
    align?: 0 | 1 | 2;
    limit?: number;
    number?: {min?:number; max?:number; precision:number} | null;
    style?: {
        ink: number[]; size: number; background: number[];
        border: number[]; width: number; line: 'S'|'D';
    };
}

export interface FormFieldUpdate {
    fieldId: string;
    partialName?: string;
    alternateName?: string | null;
    defaultValue?: FormInput;
    widgetId?: string;
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    targetPageNumber?: number;
    settings?: FieldSettings;
}

type FieldUpdate = {ref:PdfRefValue; entries:Entries};
type Appearance = [PdfRefValue,PdfStreamValue];
type Rename = {previous:string; next:string};

export function pdfPartialFieldName(value: string) {
    if (typeof value !== 'string' || !value.trim() || /[.\u0000-\u001f\u007f]/u.test(value)) {
        throw new TypeError('PDF partial field name must be nonempty text without periods or control characters');
    }
    return value.trim();
}

function fieldObject(model: PdfDocumentModel, reference: string | undefined) {
    const ref = parseRefSnapshot(reference);
    const object = ref && model.objects.get(objectKey(ref.objectNumber, ref.generationNumber));
    if (!ref || !isPdfDict(object?.value)) throw new Error(`PDF field or widget has no editable indirect dictionary: ${reference}`);
    return { ref, entries: { ...object.value.entries } };
}

function encodedDefaultValue(model: PdfDocumentModel, field: PdfFormFieldSnapshot, value: FormInput) {
    if (!['Tx', 'Ch', 'Btn'].includes(field.type ?? '') || isPdfPushbuttonField(field)) {
        throw new TypeError('This PDF field type does not store a default value');
    }
    if (value === null) return undefined;
    if (field.type === 'Btn') {
        validatePdfButtonFieldValue(field, value);
        return pdfName(value);
    }
    if (field.type === 'Tx' && (typeof value !== 'string' || field.maxLength !== undefined && [...value].length > field.maxLength)) {
        throw new TypeError('PDF text field default must be text within the field length limit');
    }
    if (field.type === 'Ch') validatePdfChoiceFieldValue(field, value);
    const normalized = field.type === 'Ch' ? pdfChoiceFieldSelection(field, value).value : value;
    if (field.widgets?.length) formTextAppearancePlan(model, field, normalized);
    return Array.isArray(normalized) ? normalized.map(encodeFormValue) : encodeFormValue(normalized);
}

function definitionChanges(model: PdfDocumentModel, command: FormFieldUpdate, nextRef?: ObjectWriter['nextRef']) {
    const fields = extractPdfAcroFormFields(model);
    const field = fields.find(item => item.id === command.fieldId && item.ref);
    if (!field) throw new RangeError(`PDF form field was not found: ${command.fieldId}`);
    const current = fieldObject(model, field.ref);
    let renamed: Rename | undefined;
    let widget: FieldUpdate | undefined;
    const pages: FieldUpdate[]=[];
    const calculations: FieldUpdate[]=[];
    const appearances: Appearance[]=[];
    if (command.targetPageNumber!==undefined && !command.widgetId) throw new Error('请选择要移动的控件。');
    if (command.partialName !== undefined) {
        const partial = pdfPartialFieldName(command.partialName);
        const prefix = field.partialName && field.name?.endsWith('.' + field.partialName)
            ? field.name.slice(0, -field.partialName.length) : field.partialName ? '' : field.name ? field.name + '.' : '';
        const qualified = prefix + partial;
        if (qualified !== field.name && fields.some(item => item !== field && item.name &&
            (item.name === qualified || item.name.startsWith(qualified + '.')))) {
            throw new RangeError(`PDF form field already exists: ${qualified}`);
        }
        if (field.partialName && field.name && qualified !== field.name) renamed = { previous: field.name, next: qualified };
        current.entries.T = encodeFormValue(partial);
    }
    if (command.alternateName !== undefined) {
        if (command.alternateName === null || command.alternateName === '') delete current.entries.TU;
        else {
            if (typeof command.alternateName !== 'string') throw new TypeError('PDF field description must be text');
            current.entries.TU = encodeFormValue(command.alternateName);
        }
    }
    if (command.defaultValue !== undefined) {
        if (!field.terminal) throw new TypeError('Select a terminal PDF field to change its default');
        const value = encodedDefaultValue(model, field, command.defaultValue);
        if (value === undefined) delete current.entries.DV;
        else current.entries.DV = value;
    }
    if ([command.widgetId, command.x, command.y, command.width, command.height].some(value => value !== undefined)) {
        const selected = field.widgets?.find(item => item.id === command.widgetId);
        if (!selected?.ref || !selected.rect) throw new RangeError('PDF widget does not belong to the selected field');
        const [left, , , top] = selected.rect;
        const x = command.x === undefined ? left : command.x;
        if (command.width === undefined || command.height === undefined ||
            ![command.width, command.height].every(value => Number.isFinite(value) && value > 0))
            throw new RangeError('PDF widget dimensions must be positive finite values');
        const y = command.y === undefined ? top - command.height : command.y;
        if (![x, y, x + command.width, y + command.height].every(Number.isFinite))
            throw new RangeError('PDF widget bounds must be finite');
        widget = field.ref === selected.ref ? current : fieldObject(model, selected.ref);
        widget.entries.Rect = [x, y, x + command.width, y + command.height];
        if (command.targetPageNumber!==undefined && command.targetPageNumber!==selected.pageNumber) {
            const number=command.targetPageNumber;
            const source=selected.pageNumber === undefined ? undefined : model.getPages()[selected.pageNumber-1],target=model.getPages()[number-1];
            if (!Number.isSafeInteger(number)|| !source || !target || !isPdfRef(source.pageRef)||!isPdfRef(target.pageRef))
                throw new RangeError('控件目标页不存在。');
            if (field.type==='Sig'||widget.entries.StructParent!==undefined||widget.entries.Popup!==undefined)
                throw new Error('不能跨页移动带标签、弹窗或签名的控件。');
            const [l,b,r,t]=pdfBoxCoordinates(target.cropBox);
            if (x<l || y<b || x+command.width>r || y+command.height>t) throw new Error('控件超出了目标页的可见范围。');
            const {ref:widgetRef}=widget;
            const owner=(ref: PdfValue)=>isPdfRef(ref)&&ref.objectNumber===widgetRef.objectNumber&&ref.generationNumber===widgetRef.generationNumber;
            for(const page of [source,target]){
                if (!page.pageRef) throw new RangeError('控件目标页不存在。');
                const entries={...page.dict.entries};
                const annots=model.resolve(entries.Annots)??[];
                if (!Array.isArray(annots)||annots.filter(owner).length!==(page===source?1:0))throw new Error('控件所属页面不唯一。');
                const updated=page===source?annots.filter(ref=>!owner(ref)):[...annots,widget.ref];
                if(updated.length)entries.Annots=updated;else delete entries.Annots;
                pages.push({ref:page.pageRef,entries});
            }
            widget.entries.P=target.pageRef;
        }
    }
    if (command.settings!==undefined) {
        if(widget || !field.terminal)throw new TypeError('请单独设置所选字段的属性。');
        updateFieldSettings(model,field,current,command.settings,calculations,appearances,nextRef);
    }
    if (command.partialName === undefined && command.alternateName === undefined && command.defaultValue === undefined && !widget && !command.settings) {
        throw new TypeError('PDF field edit must change a name, description, default value or widget size');
    }
    if(renamed)for(const target of fields){
        const calc=target.calculation;
        if(!calc)continue;
        const {previous,next}=renamed;
        const rule=calc.rule;
        if (!rule){
            const script=target.additionalActions?.find(a=>a.event==='C')?.action?.script;
            if(script?.includes(previous))throw new Error('未识别的计算脚本可能引用此字段，已保留原名称。');
            continue;
        }
        const names=rule.names.map((name: string)=>name===previous||name.startsWith(previous+'.')?next+name.slice(previous.length):name);
        if(names.every((name: string,i: number)=>name===rule.names[i]))continue;
        const script=pdfCalculationScript({operation:rule.operation,names});
        const item=target.ref===field.ref?current:fieldObject(model,target.ref);
        const actions=model.resolve(item.entries.AA),action=isPdfDict(actions) ? model.resolve(actions.entries.C) : undefined;
        if(!isPdfDict(action)||!isPdfDict(actions))throw new Error('无法定位计算动作。');
        item.entries.AA=pdfDict({...actions.entries,C:pdfDict({...action.entries,JS:encodeFormValue(script)})});
        if(item!==current)calculations.push(item);
    }
    return { current, widget, renamed, pages, calculations, appearances };
}

function rewriteFieldReferences(model: PdfDocumentModel, value: PdfValue, { previous, next }: Rename, depth = 0): PdfValue {
    if (depth > 128) return value;
    if (Array.isArray(value)) {
        const items = value.map(item => rewriteFieldReferences(model, item, { previous, next }, depth + 1));
        return items.some((item, index) => item !== value[index]) ? items : value;
    }
    if (!isPdfDict(value)) return value;
    const entries = { ...value.entries };
    let changed = false;
    for (const [key, child] of Object.entries(entries)) {
        entries[key] = rewriteFieldReferences(model, child, { previous, next }, depth + 1);
        changed ||= entries[key] !== child;
    }
    const action = pdfNameValue(model.resolve(entries.S));
    const type = pdfNameValue(model.resolve(entries.Type));
    if (action === 'ResetForm' || action === 'SubmitForm' || type === 'SigFieldLock') {
        const fields = model.resolve(entries.Fields);
        if (Array.isArray(fields)) {
            const mapped = fields.map(item => {
                const name = pdfStructureStringValue(model.resolve(item));
                return name === previous || name?.startsWith(previous + '.') ? encodeFormValue(next + name.slice(previous.length)) : item;
            });
            if (mapped.some((item, index) => item !== fields[index])) { entries.Fields = mapped; changed = true; }
        }
    }
    return changed ? pdfDict(entries) : value;
}

export function validatePdfFormDefinition(model: PdfDocumentModel, command: FormFieldUpdate) {
    definitionChanges(model, command);
}

export function writePdfFormDefinition(model: PdfDocumentModel, command: FormFieldUpdate, addObject: ObjectWriter['addObject'], nextRef: ObjectWriter['nextRef']) {
    const { current, widget, renamed, pages, calculations, appearances } = definitionChanges(model, command, nextRef);
    for(const [ref,stream] of appearances)addObject(ref,stream);
    const replacements = new Map<string, {ref:PdfRefValue; value:PdfValue}>([current,...pages,...calculations, ...(widget && widget !== current ? [widget] : [])].map(({ ref, entries }) =>
        [objectKey(ref.objectNumber, ref.generationNumber), { ref, value: pdfDict(entries) }]));
    if (renamed) for (const [key, object] of model.objects) {
        const replacement = replacements.get(key);
        const source = replacement?.value ?? object.value;
        const value = rewriteFieldReferences(model, source, renamed);
        if (value !== source) replacements.set(key, { value, ref: { kind: 'ref', objectNumber: object.objectNumber, generationNumber: object.generationNumber } });
    }
    for (const { ref, value } of replacements.values()) addObject(ref, value);
}
// Field defaults live on the terminal field. Visibility and border paint are
// widget-local. Never overwrite an appearance stream shared by another widget.
function updateFieldSettings(model: PdfDocumentModel, field: PdfFormFieldSnapshot, current: FieldUpdate,
    settings: FieldSettings, changes: FieldUpdate[], appearances: Appearance[], nextRef?: ObjectWriter['nextRef']) {
    if(!settings || typeof settings!=='object' || !field.type || !['Tx','Ch','Btn'].includes(field.type ?? ''))throw new Error('请选择可修改的表单字段。');
    const entries=current.entries;
    const selected=field.widgets?.find(item=>item.id===settings.widgetId);
    if(!selected?.ref || (selected.flags??0)&(64|128|512))throw new Error('所选控件已锁定或发生变化。');
    const updated={...field};
    const widgets=new Map([[field.ref,current]]);
    function dictionary(widget: PdfAnnotationSnapshot){
        const existing = widgets.get(widget.ref);
        if (existing) return existing.entries;
        const obj = fieldObject(model,widget.ref);
        widgets.set(widget.ref,obj);
        changes.push(obj);
        return obj.entries;
    }
    const primary=dictionary(selected);
    const boolean=(key: 'readOnly'|'required'|'multiline',mask: number)=>{
        if(settings[key]===undefined)return;
        if(typeof settings[key]!=='boolean')throw new Error('字段属性值无效。');
        entries.Ff=updated.flags=settings[key]?(updated.flags??0)|mask:(updated.flags??0)&~mask;
    };
    boolean('readOnly',1);boolean('required',2);
    if(settings.visibility!==undefined){
        if(![0,2,4,36].includes(settings.visibility))throw new Error('控件可见范围无效。');
        primary.F=((selected.flags??0)&~38)|settings.visibility;
    }
    const {multiline,align,limit,number,style}=settings;
    if([multiline,align,limit,number,style].every(v=>v===undefined))return;
    if(field.type!=='Tx' || (field.flags ?? 0) & (8192|1048576|16777216|33554432))throw new Error('此类字段不能直接更改文字格式。');
    if(multiline && (field.dateFormat || field.numberRule && number!==null))throw new Error('日期或数值字段应保持单行。');
    if(multiline===false && [field.value,field.defaultValue].some(value=>/[\r\n]/u.test(String(value??''))))throw new Error('请先处理已有换行。');
    boolean('multiline',4096);
    if(align!==undefined){
        if(![0,1,2].includes(align))throw new Error('请选择有效的文字对齐方式。');
        entries.Q=updated.quadding=align;
    }
    const stored=[field.value,field.defaultValue].filter(v=>v!=null).map(String);
    if(limit!==undefined){
        if(!Number.isSafeInteger(limit)||limit<1||limit>1000000||stored.some(value=>[...value].length>limit))
            throw new Error('长度上限无效或小于当前值、默认值的长度。');
        entries.MaxLen=limit;
    }
    if(number!==undefined){
        const actions=model.resolve(entries.AA);
        const aa:Entries = isPdfDict(actions) ? {...actions.entries} : {};
        if((!field.numberRule && ['F','K','V'].some(k=>aa[k]!==undefined)) || field.dateFormat || number && (updated.flags ?? 0)&4096)
            throw new Error('已有格式或动作不能无损更改，已保留原设置。');
        if(number===null){
            delete aa.F;delete aa.K;delete aa.V;
            updated.numberRule=undefined;
        }else{
            const {min,max,precision}=number;
            const literal=(n: number)=>Number.isFinite(n)&&/^-?\d+(?:\.\d+)?$/u.test(String(n));
            if(!Number.isSafeInteger(precision)||precision<0||precision>12||[min,max].some(n=>n!==undefined&&!literal(n))||min!==undefined && max!==undefined && min>max)
                throw new Error('数值精度或上下界无效。');
            const format={separators:1,currency:'',prefix:true,parentheses:false,...field.numberRule?.format,precision};
            updated.numberRule={format,range:omitUndefined({min,max})};
            for(const value of stored)pdfNumberAppearance(value,updated.numberRule);
            // Fixed Acrobat declarations only. No embedded source is executed.
            const action=(text: string)=>pdfDict({S:pdfName('JavaScript'),JS:encodeFormValue(text)});
            const args=[precision,format.separators,format.parentheses?2:0,0,JSON.stringify(format.currency),format.prefix].join(',');
            aa.F=action('AFNumber_Format('+args+');');
            aa.K=action('AFNumber_Keystroke('+args+');');
            if(min!==undefined||max!==undefined)aa.V=action('AFRange_Validate('+[min!==undefined,min??0,max!==undefined,max??0].join(',')+');');
            else delete aa.V;
        }
        if(Object.keys(aa).length)entries.AA=pdfDict(aa);else delete entries.AA;
    }
    if(style){
        const {ink,size,background,border,width,line}=style;
        const color=(rgb: number[])=>Array.isArray(rgb)&&rgb.length===3&&rgb.every(v=>Number.isFinite(v)&&v>=0&&v<=1);
        if(!Number.isFinite(width)||width<0||width>50||!['S','D'].includes(line)||![ink,border,background].every(color)
            ||!Number.isFinite(size)||size<0||size>512)throw new Error('请检查字号、颜色和边框设置。');
        const plan=formTextAppearancePlan(model,field,field.value??'');
        updated.defaultAppearance='/'+plan.fontName+' '+size+' Tf '+ink.join(' ')+' rg';
        entries.DA=encodeFormValue(updated.defaultAppearance);
        const characteristics=model.resolve(primary.MK);
        primary.MK=pdfDict({...(isPdfDict(characteristics) ? characteristics.entries : {}),BG:background,BC:border});
        primary.BS=pdfDict({W:width,S:pdfName(line),...(line==='D'?{D:[3]}:{})});
    }
    if([style,multiline,align,number].every(v=>v===undefined))return;
    const plan=formTextAppearancePlan(model,updated,field.value??'');
    for(const widget of field.widgets ?? []){
        const obj=dictionary(widget);
        const ap=model.resolve(obj.AP);
        if(widget.appearanceCharacteristics?.rotation || widget.appearance?.normal?.some(item=>item.state))
            throw new Error('旋转或多状态外观请保留原样。');
        const paint=style && widget.id===selected.id ? {...widget,
            appearanceCharacteristics:{backgroundColor:style.background,borderColor:style.border},
            borderStyle:{style:style.line,width:style.width}} : widget;
        const stream=createFormTextAppearanceStream(plan,paint);
        if(nextRef){
            const ref=nextRef();
            appearances.push([ref,stream]);
            obj.AP=pdfDict({...(isPdfDict(ap) ? ap.entries : {}),N:ref});
        }
    }
}
