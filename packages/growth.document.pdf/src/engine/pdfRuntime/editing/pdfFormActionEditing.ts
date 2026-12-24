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
import { itemAt } from '@mokrew/contracts/field-values';
import type { SetFormAction } from './pdfFormEditingValues.js';
import type { PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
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

function calculationChanges(model: PdfDocumentModel,fields: PdfFormFieldSnapshot[],command: Extract<SetFormAction, {action:'calculate'}>) {
    const field=fields.find(item=>item.id===command.fieldId && item.terminal && item.type==='Tx');
    const ref=parseRefSnapshot(field?.ref);
    const dictionary=resolvedPdfDict(model,ref);
    const raw=model.catalog.entries.AcroForm,form=resolvedPdfDict(model,raw);
    if(!field || !ref || !dictionary || !form || field.dateFormat ||
       command.widgetId!==undefined && !field.widgets?.some(w=>w.id===command.widgetId))
        throw new RangeError('请选择可计算的 PDF 文本字段。');
    const prior=model.resolve(dictionary.entries.AA);
    if(dictionary.entries.AA!==undefined && !isPdfDict(prior))throw new Error('字段动作字典不可读。');
    const actions = isPdfDict(prior) ? prior.entries : undefined;
    const existing=model.resolve(actions?.C);
    if(isPdfDict(existing) && existing.entries.Next!==undefined)throw new Error('不能覆盖含后续动作的计算规则。');
    const script=pdfCalculationScript(command.rule);
    const order=form.entries.CO===undefined?[]:model.resolve(form.entries.CO);
    if(!Array.isArray(order)||!order.every(isPdfRef))throw new Error('表单计算顺序无效。');
    const id=(entry: PdfRefValue)=>'field:'+entry.objectNumber+':'+entry.generationNumber;
    const current=order.map(id);
    if(new Set(current).size!==current.length)throw new Error('表单计算顺序有重复字段。');
    const append=!current.includes(field.id);
    if(append)current.push(field.id);
    const next: PdfFormFieldSnapshot[]=fields.map(({calculation,...item})=>item);
    const candidate=next.find(item=>item.id===field.id);
    if(!candidate)throw new Error('计算字段已不存在。');
    candidate.additionalActions=[...(candidate.additionalActions??[]).filter(a=>a.event!=='C'),
        {event:'C',action:{type:'JavaScript',script}}];
    describePdfCalculations(next,current);
    if(candidate.calculation?.status!=='local')throw new Error('计算依赖无效或形成循环。');
    const action=pdfDict({S:pdfName('JavaScript'),JS:encodeFormValue(script)});
    const value=pdfDict({...dictionary.entries,AA:pdfDict({...actions,C:action})});
    const changes: {ref: PdfRefValue; value: PdfValue}[]=[{ref,value}];
    if(append) {
        const updated=pdfDict({...form.entries,CO:[...order,ref]});
        if (isPdfRef(raw)) changes.push({ref:raw, value:updated});
        else {
            const root = model.trailer.entries.Root;
            if (!isPdfRef(root)) throw new Error('PDF catalog reference is missing');
            changes.push({ref:root,value:pdfDict({...model.catalog.entries,AcroForm:updated})});
        }
    }
    return changes;
}

export function planPdfFormAction(model: PdfDocumentModel, command: SetFormAction) {
    const fields = extractPdfAcroFormFields(model);
    if(command.action==='calculate')return calculationChanges(model,fields,command);
    const button = fields.find(field => field.id === command.fieldId && field.terminal && isPdfPushbuttonField(field));
    const widget = button?.widgets?.find(widget => widget.id === command.widgetId);
    const ref = parseRefSnapshot(widget?.ref);
    const dictionary = resolvedPdfDict(model, ref);
    if (!ref || !dictionary) throw new RangeError('An editable PDF pushbutton Widget must be selected');
    const entries = { ...dictionary.entries };
    if (command.action === 'none') {
        delete entries.A;
    } else if (command.action === 'reset') {
        pdfResetFormFields(model, command);
        const names = command.fieldNames ?? [];
        const list = names.map((name: string) => {
            const matches = fields.filter(field => field.name === name);
            if (matches.length !== 1) throw new Error(`PDF reset target is ambiguous: ${name}`);
            return parseRefSnapshot(itemAt(matches, 0).ref) ?? encodeFormValue(name);
        });
        entries.A = pdfDict({ S: pdfName('ResetForm'), ...(list.length ? { Fields: list, Flags: command.exclude ? 1 : 0 } : {}) });
    } else throw new TypeError('The PDF form action is not supported');
    return [{ ref, value: pdfDict(entries) }];
}
