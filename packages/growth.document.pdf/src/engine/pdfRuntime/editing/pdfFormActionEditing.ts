import type { PdfFormFieldSnapshot, PdfOperation } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { describePdfCalculations, pdfCalculationScript } from '../document/pdfStandardFormRules.js';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfPushbuttonField } from './pdfButtonFieldEditing.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { pdfResetFormFields } from './pdfFormResetEditing.js';
import { resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

function calculationChanges(model: PdfDocumentModel,fields: PdfFormFieldSnapshot[],command: PdfOperation) {
    const field=fields.find(item=>item.id===command.fieldId && item.terminal && item.type==='Tx');
    const ref=parseRefSnapshot(field?.ref);
    const dictionary=resolvedPdfDict(model,ref);
    const raw=model.catalog.entries.AcroForm,form=resolvedPdfDict(model,raw);
    if(!field || !dictionary || !form || field.dateFormat ||
       command.widgetId!==undefined && !field.widgets?.some(w=>w.id===command.widgetId))
        throw new RangeError('请选择可计算的 PDF 文本字段。');
    const prior=model.resolve(dictionary.entries.AA);
    if(dictionary.entries.AA!==undefined && !isPdfDict(prior))throw new Error('字段动作字典不可读。');
    const existing=model.resolve((prior as PdfDictValue)?.entries.C);
    if((existing as PdfDictValue)?.entries?.Next!==undefined)throw new Error('不能覆盖含后续动作的计算规则。');
    const script=pdfCalculationScript(command.rule??{});
    const order=form.entries.CO===undefined?[]:model.resolve(form.entries.CO);
    if(!Array.isArray(order)||!order.every(isPdfRef))throw new Error('表单计算顺序无效。');
    const id=(entry: PdfRefValue)=>'field:'+entry.objectNumber+':'+entry.generationNumber;
    const current=order.map(id);
    if(new Set(current).size!==current.length)throw new Error('表单计算顺序有重复字段。');
    const append=!current.includes(field.id);
    if(append)current.push(field.id);
    const next=fields.map(({calculation,...item})=>item);
    const candidate=next.find(item=>item.id===field.id)!;
    candidate.additionalActions=[...(candidate.additionalActions??[]).filter(a=>a.event!=='C'),
        {event:'C',action:{type:'JavaScript',script}}];
    describePdfCalculations(next as Parameters<typeof describePdfCalculations>[0],current);
    if((candidate.calculation as Record<string, any>)?.status!=='local')throw new Error('计算依赖无效或形成循环。');
    const action=pdfDict({S:pdfName('JavaScript'),JS:encodeFormValue(script)});
    const value=pdfDict({...dictionary.entries,AA:pdfDict({...(prior as PdfDictValue)?.entries,C:action})});
    const changes: {ref: PdfRefValue; value: PdfValue}[]=[{ref:ref!,value}];
    if(append) {
        const updated=pdfDict({...form.entries,CO:[...order,ref]});
        changes.push(isPdfRef(raw)?{ref:raw,value:updated}:
            {ref:model.trailer.entries.Root as PdfRefValue,value:pdfDict({...model.catalog.entries,AcroForm:updated})});
    }
    return changes;
}

export function planPdfFormAction(model: PdfDocumentModel, command: PdfOperation) {
    const fields = extractPdfAcroFormFields(model);
    if(command.action==='calculate')return calculationChanges(model,fields,command);
    const button = fields.find(field => field.id === command.fieldId && field.terminal && isPdfPushbuttonField(field));
    const widget = button?.widgets?.find(widget => widget.id === command.widgetId);
    const ref = parseRefSnapshot(widget?.ref);
    const dictionary = resolvedPdfDict(model, ref);
    if (!dictionary) throw new RangeError('An editable PDF pushbutton Widget must be selected');
    const entries = { ...dictionary.entries };
    if (command.action === 'none') {
        delete entries.A;
    } else if (command.action === 'reset') {
        pdfResetFormFields(model, command);
        const names = command.fieldNames ?? [];
        const list = names.map((name: string) => {
            const matches = fields.filter(field => field.name === name);
            if (matches.length !== 1) throw new Error(`PDF reset target is ambiguous: ${name}`);
            return parseRefSnapshot(matches[0]!.ref) ?? encodeFormValue(name);
        });
        entries.A = pdfDict({ S: pdfName('ResetForm'), ...(list.length ? { Fields: list, Flags: command.exclude ? 1 : 0 } : {}) });
    } else throw new TypeError('The PDF form action is not supported');
    return [{ ref, value: pdfDict(entries) }];
}
