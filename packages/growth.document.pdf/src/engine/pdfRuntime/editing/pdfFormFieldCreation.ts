import type { PdfOperation } from '../pdfTypes.js';
import type { PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfPartialFieldName } from './pdfFormDefinitionEditing.js';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { resolvePdfArray, resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfDict as dict, pdfName as name } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { createFormTextAppearanceStream, encodeFormValue } from './pdfTextAppearanceEditing.js';

const types = { text: 'Tx', choice: 'Ch', checkbox: 'Btn', radio: 'Btn', signature: 'Sig', button: 'Btn' };
const flags = { choice: 1 << 17, radio: 1 << 15, button: 1 << 16 };
const background = [0.93, 0.96, 1];
const border = [0.31, 0.41, 0.56];
const chrome = { appearanceCharacteristics: { backgroundColor: background, borderColor: border }, borderStyle: { width: 1 } };

export function validatePdfFormFieldCreation(model: PdfDocumentModel, page: PdfPageModel, command: PdfOperation) {
    if (!isPdfRef(page?.pageRef) || !isPdfRef(model.trailer.entries.Root)) throw new Error('PDF form creation requires an indirect Catalog and page');
    if (!Object.hasOwn(types, command.fieldType)) throw new TypeError('Unknown PDF form field type');
    const partial = pdfPartialFieldName(command.name);
    if (extractPdfAcroFormFields(model).some(field => field.name === partial || field.name?.startsWith(partial + '.'))) {
        throw new RangeError(`PDF form field already exists: ${partial}`);
    }
    const { x, y, width, height } = command;
    if (![x, y, width, height, x + width, y - height].every(Number.isFinite) || width < 4 || height < 4) {
        throw new RangeError('PDF form field rectangle must be finite and at least 4 points wide and high');
    }
    if (command.description !== undefined && typeof command.description !== 'string') throw new TypeError('PDF field description must be text');
    if (command.fieldType === 'choice' || command.fieldType === 'radio') {
        const { options } = command;
        if (!Array.isArray(options) || options.length < (command.fieldType === 'radio' ? 2 : 1)
            || options.some(option => typeof option !== 'string' || !option.trim()) || new Set(options).size !== options.length) {
            throw new TypeError('PDF choice or radio field requires distinct options');
        }
        if (command.fieldType === 'radio' && (options.some(option => option === 'Off' || /[^\u0020-\u007e\u00a0-\u00ff]/u.test(option))
            || !Number.isFinite(y - (height + 6) * options.length))) throw new TypeError('PDF radio options need valid non-Off appearance-state names');
    }
    if (command.fieldType === 'button' && (typeof command.caption !== 'string' || !command.caption.trim()
        || /[^\u0020-\u007e\u00a0-\u00ff]/u.test(command.caption))) throw new TypeError('PDF pushbutton caption requires printable text supported by the form font');
}

export function writePdfFormFieldCreation({ model, page, command, addObject, nextRef }: Record<string, any>) {
    const type = command.fieldType;
    const currentForm = model.catalog.entries.AcroForm;
    const form = resolvedPdfDict(model, currentForm)?.entries ?? {};
    const resources = resolvedPdfDict(model, form.DR)?.entries ?? {};
    const fonts = { ...resolvedPdfDict(model, resources.Font)?.entries };
    let fontName = 'MokrewForm';
    while (fontName in fonts) fontName += '1';
    let font: any;
    if (['text', 'choice', 'signature', 'button', 'radio'].includes(type)) {
        font = nextRef();
        fonts[fontName] = font;
        addObject(font, dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }));
    }
    const fieldRef = nextRef();
    const field: Record<string, any> = {
        FT: name(types[type as keyof typeof types]), T: encodeFormValue(pdfPartialFieldName(command.name)),
        ...(command.description ? { TU: encodeFormValue(command.description) } : {}),
        ...(flags[type as keyof typeof flags] ? { Ff: flags[type as keyof typeof flags] } : {}),
    };
    if (type === 'text' || type === 'choice') field.DA = `/${fontName} 0 Tf 0 g`;
    if (type === 'choice') field.Opt = command.options.map(encodeFormValue);
    if (type === 'button') field.MK = dict({ CA: encodeFormValue(command.caption), BG: background, BC: border });
    if (type === 'checkbox' || type === 'radio') { field.V = name('Off'); field.DV = name('Off'); }

    const textAppearance = (rect: unknown, text: string) => createFormTextAppearanceStream({ fontName, fontResource: font,
        configuredFontSize: 0, colorOperator: '0.13 0.2 0.31 rg', text, multiline: false }, { rect, ...chrome });
    const writeWidget = (box: unknown, off: unknown, on?: unknown, state?: string) => {
        const offRef = nextRef();
        addObject(offRef, off);
        let normal = offRef;
        if (on) {
            const onRef = nextRef();
            addObject(onRef, on);
            normal = dict({ Off: offRef, [state as string]: onRef });
        }
        return { Type: name('Annot'), Subtype: name('Widget'), F: 4, P: page.pageRef,
            Rect: box, AP: dict({ N: normal }), ...(on ? { AS: name('Off') } : {}) };
    };
    const { x, y, width, height } = command;
    const rectangle = (top: number) => [x, top - height, x + width, top];
    let widgets;
    if (type === 'radio') {
        widgets = command.options.map((option: any, index: number) => {
            const rect = rectangle(y - (height + 6) * index);
            const widgetRef = nextRef();
            const ap = (selected: boolean) => markAppearance(width, height, selected, { text: option, fontName, font });
            addObject(widgetRef, dict({ ...writeWidget(rect, ap(false), ap(true), option), Parent: fieldRef }));
            return widgetRef;
        });
        field.Kids = widgets;
    } else {
        const rect = rectangle(y);
        const ap = (checked: boolean) => markAppearance(width, height, checked);
        const widget = type === 'checkbox' ? writeWidget(rect, ap(false), ap(true), 'Yes')
            : writeWidget(rect, textAppearance(rect, type === 'button' ? command.caption : type === 'signature' ? 'Signature' : ''));
        Object.assign(field, widget);
        if (type === 'text' || type === 'choice') field.MK = dict({ BG: background, BC: border });
        widgets = [fieldRef];
    }
    addObject(fieldRef, dict(field));
    appendFormField(model, page, currentForm, form, fieldRef, widgets, addObject, nextRef,
        font ? { DR: dict({ ...resources, Font: dict(fonts) }) } : {});
}

function appendFormField(model: PdfDocumentModel, page: PdfPageModel, original: Record<string, unknown>, form: Record<string, PdfValue>, field: string, widgets: any[], addObject: (...args: any[]) => any, nextRef: (...args: any[]) => any, extra: Record<string, unknown> = {}) {
    const acroFormRef = isPdfRef(original) ? original : nextRef();
    addObject(acroFormRef, dict({ ...form, ...extra, Fields: [...resolvePdfArray(model, form.Fields), field] }));
    if (!isPdfRef(original)) addObject(model.trailer.entries.Root, dict({ ...model.catalog.entries, AcroForm: acroFormRef }));
    addObject(page.pageRef, dict({ ...page.dict.entries, Annots: [...resolvePdfArray(model, page.dict.entries.Annots), ...widgets] }));
}

const independentFieldKeys = ['V','DV','Ff','DA','Q','MaxLen','Opt','I','TI','RV','DS'];
const widgetAppearanceKeys = ['F','AP','AS','MK','BS','Border','C','CA','OC','H'];

function duplicateFieldPlan(model: PdfDocumentModel, page: PdfPageModel, command: PdfOperation) {
    if (!isPdfRef(page?.pageRef) || !isPdfRef(model.trailer.entries.Root)) throw new Error('PDF field duplication requires an indirect Catalog and page');
    const fields=extractPdfAcroFormFields(model);
    const source=fields.find(field=>field.id===command.fieldId && field.terminal && field.ref);
    const selected=source?.widgets?.find(widget=>widget.id===command.widgetId && widget.pageNumber===page.pageNumber);
    if (!source || !selected?.ref || selected.screenVisible===false || selected.flags! & (2|32|64|128)
        || !['Tx','Ch','Btn'].includes(source.type!) || source.type==='Btn' && (source.flags! & ((1<<15)|(1<<16)))) {
        throw new TypeError('Select an editable text, choice, or checkbox widget to make an independent copy');
    }
    const title=pdfPartialFieldName(command.name);
    if (fields.some(field=>field.name===title || field.name?.startsWith(title+'.'))) {
        throw new RangeError(`PDF form field already exists: ${title}`);
    }
    const ref=parseRefSnapshot(selected.ref);
    const widget=ref && resolvedPdfDict(model,ref)?.entries;
    const sourceRef=parseRefSnapshot(source.ref);
    if (!widget || !sourceRef || !Array.isArray(selected.rect) || selected.rect.length!==4) {
        throw new TypeError('The original PDF field has no editable widget rectangle');
    }
    const [left,bottom,right,top]=selected.rect;
    const {x,y}=command;
    const rect=[x,y,x+right-left,y+top-bottom];
    if (!rect.every(Number.isFinite) || rect[0]>=rect[2] || rect[1]>=rect[3]
        || rect[0]<page.cropBox[0]! || rect[1]<page.cropBox[1]! || rect[2]>page.cropBox[2]! || rect[3]>page.cropBox[3]!) {
        throw new RangeError('Place the copied PDF field completely inside the visible page');
    }
    const field: Record<string, any>={FT:name(source.type!),T:encodeFormValue(title), Type:name('Annot'),Subtype:name('Widget'),P:page.pageRef,Rect:rect};
    if (source.alternateName) field.TU=encodeFormValue(source.alternateName+' ('+title+')');
    const visited=new Set();
    for (let cursor: PdfValue | undefined=sourceRef; isPdfRef(cursor) && visited.size<40;) {
        const key=objectKey(cursor.objectNumber,cursor.generationNumber);
        if (visited.has(key)) break;
        visited.add(key);
        const entry: Record<string, PdfValue> | undefined | null=resolvedPdfDict(model,cursor)?.entries;
        if (!entry) break;
        for (const key of independentFieldKeys) {
            if (field[key]===undefined && entry[key]!==undefined) field[key]=entry[key];
        }
        cursor=entry.Parent;
    }
    for (const key of widgetAppearanceKeys) if (widget[key]!==undefined) field[key]=widget[key];
    return field;
}

export function validatePdfFormFieldDuplicate(model: PdfDocumentModel, page: PdfPageModel, command: PdfOperation) {
    duplicateFieldPlan(model,page,command);
}

export function writePdfFormFieldDuplicate({ model, page, command, addObject, nextRef }: Record<string, any>) {
    const field=duplicateFieldPlan(model,page,command);
    const fieldRef=nextRef();
    const currentForm=model.catalog.entries.AcroForm;
    const form=resolvedPdfDict(model,currentForm)?.entries ?? {};
    addObject(fieldRef,dict(field));
    appendFormField(model,page,currentForm,form,fieldRef,[fieldRef],addObject,nextRef);
}

function markAppearance(width: number | string, height: number | string, selected: boolean, label?: Record<string, any>) {
    const side = Math.max(2, Math.min(width as number, height as number) - 4);
    const y = ((height as number) - side) / 2;
    const mark = ['q', `0 0 ${width} ${height} re W n`, '0.93 0.96 1 rg 0.31 0.41 0.56 RG 1 w'];
    const circle = (x: number, y: number, r: number) => {
        const z = r * 0.55228475;
        return `${x + r} ${y} m ${x + r} ${y + z} ${x + z} ${y + r} ${x} ${y + r} c ${x - z} ${y + r} ${x - r} ${y + z} ${x - r} ${y} c ${x - r} ${y - z} ${x - z} ${y - r} ${x} ${y - r} c ${x + z} ${y - r} ${x + r} ${y - z} ${x + r} ${y} c`;
    };
    if (label) {
        mark.push(circle(2 + side / 2, (height as number) / 2, side / 2), 'B');
        if (selected) mark.push('0.13 0.2 0.31 rg', circle(2 + side / 2, (height as number) / 2, side / 4), 'f');
    } else {
        mark.push(`2 ${y} ${side} ${side} re B`);
        if (selected) mark.push('0.13 0.2 0.31 RG 1.5 w', `${2 + side * .2} ${y + side * .5} m ${2 + side * .42} ${y + side * .25} l ${2 + side * .81} ${y + side * .77} l S`);
    }
    if (label) {
        const text = label.text.replace(/[()\\]/gu, '\\$&');
        const fontSize = Math.min(12, Math.max(4, (height as number) - 4));
        mark.push(`BT /${label.fontName} ${fontSize} Tf 0.13 0.2 0.31 rg 1 0 0 1 ${side + 8} ${Math.max(2, ((height as number) - fontSize) / 2)} Tm (${text}) Tj ET`);
    }
    mark.push('Q');
    return pdfAuthoredContentDraft(mark.join('\n'), { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, width, height],
        ...(label ? { Resources: dict({ Font: dict({ [label.fontName]: label.font }) }) } : {}) });
}
