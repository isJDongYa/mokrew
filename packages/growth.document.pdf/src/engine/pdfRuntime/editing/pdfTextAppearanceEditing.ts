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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfFormScalar, PdfFormValue, PdfFormFieldSnapshot, PdfAnnotationSnapshot, PdfEnvironment } from '../pdfTypes.js';
import type { ObjectWriter, PendingWriter } from './pdfCatalogWriter.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { taggedFormAppearances } from './pdfTaggedFormFont.js';
import { encodePdfTextForFont } from './pdfPageTextEditing.js';
import { decodeAndMeasurePdfText, pdfNativeTextEditRestriction } from '../font/pdfTextRun.js';
import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { measurePdfTextBlock } from './pdfTextBlockLayout.js';
import { spacingBetweenLines } from './pdfTextBlockGeometry.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { pdfAuthoredContentDraft, wrapPdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfHelveticaWinAnsiWidths } from '../font/pdfFontMetrics.js';
import { pdfPredefinedEncodingNames } from '../font/pdfStandardEncodingTables.js';
import { pdfButtonWidgetAppearanceState } from './pdfButtonFieldEditing.js';
import { pdfChoiceFieldSelection } from './pdfChoiceFieldEditing.js';
import { type FormChange, PDF_FORM_VALUE_RESET } from './pdfFormEditingValues.js';

export function writePdfAppendedTextFont({ nextRef, addObject, completeMetrics }: Pick<ObjectWriter,'nextRef' | 'addObject'> & {completeMetrics:boolean}) {
    const reference = nextRef();
    const entries = {
        Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding'),
    };
    if (completeMetrics) {
        const descriptor = nextRef();
        addObject(descriptor,dict({
            Type:name('FontDescriptor'),FontName:entries.BaseFont,Flags:32,FontBBox:[-166,-225,1000,931],
            ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88,
        }));
        Object.assign(entries,{FirstChar:32,LastChar:255,
            Widths:pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding),FontDescriptor:descriptor,
        });
    }
    addObject(reference,dict(entries));
    return reference;
}

export function pdfAppendedTextOperations(command: import('./pdfPageDecorations.js').AppendedText, fontName = 'MokrewHelvetica', alphaName: string | undefined, encodedText=command.text) {
    const color = command.color ?? [0, 0, 0];
    const fontSize = command.fontSize ?? 12;
    const radians = (command.rotationDegrees ?? 0) * Math.PI / 180;
    const cos = Math.cos(radians), sin = Math.sin(radians);
    const matrix = [cos, sin, -sin, cos, command.x, command.y].map(value => Number(formatNumber(value)));
    const operation = (operator: string, operands: PdfValue[] = []) => ({ operator, operands });
    const shows = [operation('Tm',matrix),operation('Tj',[encodedText])];
    if (command.boxWidth!==undefined || /[\r\n]/u.test(command.text)) {
        const text=command.text.replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
        const font=createPdfFontDefinition(new Map<string, PdfIndirectObject>(),fontName,dict({
            Type:name('Font'), Subtype:name('Type1'), BaseFont:name('Helvetica'), Encoding:name('WinAnsiEncoding'),
        }));
        const width=command.boxWidth ?? 14400, height=command.boxHeight ?? 14400, lineHeight=fontSize*1.2;
        const layout=measurePdfTextBlock(font,{fontSize,charSpacing:0,wordSpacing:0,horizontalScale:100},
            {text,width,height,lineHeight,indent:0,align:'left'});
        if (layout.overflow || layout.usedHeight+fontSize*.04>height+.01) {
            throw new Error('文字超出了当前框的尺寸。请扩大文字框、减小字号或取消。');
        }
        const lines=layout.lines.filter(line=>line.codes);
        shows.length=0;
        shows.push(operation('DP',[name('MokrewTextGeometry'),dict({
            Width:command.boxWidth ?? layout.usedWidth, LineHeight:lineHeight,
            Gaps:spacingBetweenLines(text,lines.map(line=>line.text)),
            ...(command.boxHeight!==undefined ? {Height:height}:{}),
        })]));
        for (const line of lines) {
            shows.push(operation('Tm',multiplyPdfMatrix(matrix,[1,0,0,1,line.x,line.y])),operation('Tj',[line.codes]));
        }
    }
    return [
        operation('q'), ...(alphaName ? [operation('gs',[name(alphaName)])] : []), operation('rg', color), operation('BT'),
        operation('Tf', [name(fontName), fontSize]), ...shows, operation('ET'), operation('Q'),
    ];
}

import { pdfNumberAppearance } from '../document/pdfStandardFormRules.js';

export function formTextAppearancePlan(model: PdfDocumentModel, field: PdfFormFieldSnapshot, value: PdfFormValue, indexes = field.selectedIndexes) {
    const acroForm = resolvedDict(model, model.catalog.entries.AcroForm);
    if (!acroForm) throw new Error('PDF AcroForm dictionary is unavailable for appearance generation');
    const resources = resolvedDict(model, acroForm.entries.DR);
    const fonts = resolvedDict(model, resources?.entries.Font);
    const defaultAppearance = field.defaultAppearance;
    if (typeof defaultAppearance !== 'string') throw new Error(`PDF form field requires a default appearance for visible editing: ${field.name}`);
    const match = /\/([^\s/()[\]<>%]+)\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s+Tf\b/u.exec(defaultAppearance);
    if (!match?.[1]) throw new Error(`PDF form field default appearance has no usable font: ${field.name}`);
    const fontName = match[1];
    const fontResource = fonts?.entries[fontName];
    if (fontResource === undefined) throw new Error(`PDF form field default font resource is missing: ${fontName}`);
    const multiSelectChoice = field.type === 'Ch' && ((field.flags ?? 0) & (1 << 21)) !== 0;
    const display = (item: PdfFormScalar, position = 0) => {
        if (field.type !== 'Ch') return item;
        const index = indexes?.[position];
        const option = index === undefined ? undefined : field.options?.[index];
        if (option && option.exportValue === item) return option.displayValue ?? item;
        return field.options?.find(candidate => candidate.exportValue === item)?.displayValue ?? item;
    };
    const rawText = isList(value) ? value.map(display).join(multiSelectChoice ? '\n' : ', ') : String(display(value));
    const text = (field.flagNames ?? []).includes('Password') ? '*'.repeat([...rawText].length) : pdfNumberAppearance(rawText,field.numberRule);
    const multiline = multiSelectChoice || ((field.flags ?? 0) & 4096) !== 0;
    const dictionary=resolvedDict(model,fontResource);
    const quadding=field.quadding??0;
    if(![0,1,2].includes(quadding)) throw new Error('表单文字对齐方式无效。');
    const advances:number[]=[];
    let encodedLines: string[] | undefined;
    if (isPdfName(dictionary?.entries.Subtype) && dictionary.entries.Subtype.value==='Type0' || /[^\u0000-\u00ff]/u.test(text)) {
        if (!dictionary) throw new Error('PDF 表单字体资源缺失。');
        const font=createPdfFontDefinition(model.objects,fontName,dictionary,isPdfRef(fontResource)?fontResource:null);
        if (font.fontSource!=='embedded') throw new Error('当前字段需要能编码这些字符的内嵌字体。');
        const lines=multiline ? text.split(/\r\n?|\n/u) : [text.replace(/\r\n?|\n/gu,' ')];
        encodedLines=lines.map(line=>{
            const bytes=encodePdfTextForFont(line,font);
            const decoded=decodeAndMeasurePdfText(bytes,font,{fontSize:1,charSpacing:0,wordSpacing:0,horizontalScale:100});
            if (decoded.text!==line || pdfNativeTextEditRestriction(font,decoded,0)) {
                throw new Error('PDF 表单字体无法无损还原字段值。');
            }
            advances.push(decoded.advance);
            return '<'+Buffer.from(bytes,'latin1').toString('hex')+'> Tj';
        });
    }
    if(quadding && !encodedLines) {
        if(!dictionary) throw new Error('表单字体缺失，无法计算文字对齐。');
        const font=createPdfFontDefinition(model.objects,fontName,dictionary,isPdfRef(fontResource)?fontResource:null);
        const lines=multiline ? text.split(/\r\n?|\n/u) : [text.replace(/\r\n?|\n/gu,' ')];
        for (const line of lines) advances.push(decodeAndMeasurePdfText(line,font,
            {fontSize:1,charSpacing:0,wordSpacing:0,horizontalScale:100}).advance);
    }
    for (const widget of field.widgets ?? []) {
        if (!isList(widget.rect) || widget.rect.length !== 4 || widget.rect.some((coordinate) => !Number.isFinite(coordinate))
            || widget.rect[2] <= widget.rect[0] || widget.rect[3] <= widget.rect[1]) throw new Error(`PDF form widget requires a positive rectangle: ${field.name}`);
        if (!parseRefSnapshot(widget.ref)) throw new Error(`PDF form widget requires an editable indirect object: ${field.name}`);
    }
    const configuredFontSize = Number(match[2]);
    if (!Number.isFinite(configuredFontSize) || configuredFontSize < 0) throw new Error(`PDF form field default font size is invalid: ${field.name}`);
    const color = defaultAppearance.match(/(?:^|\s)([+-]?(?:\d+(?:\.\d*)?|\.\d+))(?:\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+)))?\s+(g|rg)\b/u);
    const colorOperator = color ? `${color.slice(1, color[4] === 'rg' ? 4 : 2).join(' ')} ${color[4]}` : '0 g';
    return { fontName, fontResource, configuredFontSize, colorOperator, text, multiline, ...(encodedLines !== undefined && { encodedLines }), advances, quadding };
}

function formWidgetBorder(width: number, height: number, stroke: number, radii: readonly number[] | undefined) {
    const inset = stroke / 2;
    const right = width - inset;
    const top = height - inset;
    const radiusX = Math.max(0, Math.min((right - inset) / 2, radii?.[0] ?? 0));
    const radiusY = Math.max(0, Math.min((top - inset) / 2, radii?.[1] ?? 0));
    const points = (operator: string, ...values: number[]) => `${values.map(formatNumber).join(' ')} ${operator}`;
    if (!radiusX || !radiusY) return [points('re', inset, inset, width - stroke, height - stroke)];
    const leftArc = inset + radiusX;
    const rightArc = right - radiusX;
    const bottomArc = inset + radiusY;
    const topArc = top - radiusY;
    const handleX = radiusX * 0.5522847498;
    const handleY = radiusY * 0.5522847498;
    return [
        points('m', leftArc, inset),
        points('l', rightArc, inset),
        points('c', rightArc + handleX, inset, right, bottomArc - handleY, right, bottomArc),
        points('l', right, topArc),
        points('c', right, topArc + handleY, rightArc + handleX, top, rightArc, top),
        points('l', leftArc, top),
        points('c', leftArc - handleX, top, inset, topArc + handleY, inset, topArc),
        points('l', inset, bottomArc),
        points('c', inset, bottomArc - handleY, leftArc - handleX, inset, leftArc, inset),
        'h',
    ];
}

// Replace just the variable text inside an authored /Tx area. Surrounding
// paint, border, resource dictionary and state-specific decorations stay local
// to each appearance. The existing stream can be shared by other widgets.
function replaceVariableText(model: PdfDocumentModel,source: PdfValue,program: string,plan: TextAppearance,width: number,height: number) {
    const stream=model.resolve(source);
    if(!isPdfStream(stream)) return;
    const entries=stream.dict.entries;
    const box=model.resolve(entries.BBox);
    if(!isList(box)||box.length!==4||box[0]!==0||box[1]!==0||box[2]!==width||box[3]!==height) return;
    const {nodes}=readPdfDocumentContentStreamAst(model,stream,{...((isPdfRef(source)) && { ref: source })});
    const markers=nodes.flatMap((n,i)=>['BMC','BDC'].includes(n.operator) &&
        isPdfName(n.operands[0]) && n.operands[0].value==='Tx'?[i]:[]);
    if(markers.length!==1) return;
    const start=itemAt(markers, 0);
    let end=start,depth=1;
    while(++end<nodes.length) {
        if(['BMC','BDC'].includes(itemAt(nodes, end).operator)) depth++;
        if(itemAt(nodes, end).operator==='EMC' && --depth===0) break;
    }
    if(depth) throw new Error('表单外观的可变文字标记不完整。');
    const before=nodes.slice(0,start+1), after=nodes.slice(end);
    if([before,after].some(part=>part.some(n=>['BI','ID','EI','BT','ET'].includes(n.operator)))) return;
    const resources=resolvedDict(model,entries.Resources)?.entries??{};
    const fonts=resolvedDict(model,resources.Font)?.entries??{};
    const {Length,Filter,DecodeParms,DL,FFilter,FDecodeParms,F,...retained}=entries;
    // This stream has a fresh indirect reference. Never reuse identities from
    // an existing state, which may also be a source for another appearance.
    const operations = (part: typeof before) => part.map(({operator,operands})=>({operator,operands}));
    return wrapPdfAuthoredContentDraft(pdfAuthoredContentDraft(program),operations(before),operations(after),{
        ...retained,Resources:dict({...resources,Font:dict({...fonts,[plan.fontName]:plan.fontResource})}),
    });
}

interface TextAppearance {
    fontName:string;
    fontResource:PdfValue;
    configuredFontSize:number;
    colorOperator:string;
    text:string;
    multiline:boolean;
    encodedLines?:string[];
    advances?:number[];
    quadding?:number;
}
type WidgetAppearance = Pick<PdfAnnotationSnapshot, 'appearanceCharacteristics'|'borderStyle'|'border'|'borderDash'> & { rect?: readonly number[] };

export function createFormTextAppearanceStream(plan: TextAppearance, widget: WidgetAppearance, hasBorderStyle = Boolean(widget.borderStyle), previous?: {model:PdfDocumentModel; source?:PdfValue}) {
    const [left,bottom,right,top] = widget.rect ?? [];
    if (left === undefined || bottom === undefined || right === undefined || top === undefined)
        throw new Error('PDF form widget requires a rectangle');
    const width = right - left;
    const height = top - bottom;
    const fontSize = plan.configuredFontSize || Math.max(4, Math.min(12, height - 4));
    const lineHeight = Math.max(fontSize * 1.2, 1);
    const lines = plan.multiline ? plan.text.split(/\r\n?|\n/u) : [plan.text.replace(/\r\n?|\n/gu, ' ')];
    const encodedLines = plan.encodedLines ?? lines.map((line: string) => `(${escapePdfText(line)}) Tj`);
    const baseline=Math.max(2,height-fontSize-2);
    const textCommands=encodedLines.flatMap((line,index)=>{
        if(index && !plan.quadding) return ['T*',line];
        const extra=width-4-(plan.advances?.[index]??0)*fontSize;
        const x=2+Math.max(0,extra)*(plan.quadding??0)/2;
        return [`1 0 0 1 ${formatNumber(x)} ${formatNumber(baseline-index*lineHeight)} Tm`,line];
    });
    const { backgroundColor, borderColor } = widget.appearanceCharacteristics ?? {};
    const legacyBorder = hasBorderStyle ? undefined : widget.border;
    const stroke = Math.min(width, height, widget.borderStyle?.width ?? legacyBorder?.[2] ?? 1);
    const paintColor = (channels: number[], stroking = false) => `${channels.map(formatNumber).join(' ')} ${{ 1: stroking ? 'G' : 'g', 3: stroking ? 'RG' : 'rg', 4: stroking ? 'K' : 'k' }[channels.length]}`;
    const chrome: string[] = [];
    if (backgroundColor && [1, 3, 4].includes(backgroundColor.length)) chrome.push(paintColor(backgroundColor), `0 0 ${formatNumber(width)} ${formatNumber(height)} re f`);
    if (stroke > 0 && borderColor && [1, 3, 4].includes(borderColor.length)) {
        const dash = hasBorderStyle ? widget.borderStyle?.style==='D' ? widget.borderStyle.dashPattern??[3] : undefined : widget.borderDash;
        chrome.push('q', paintColor(borderColor, true), `${formatNumber(stroke)} w`);
        if (dash?.some((length: number) => length > 0) && dash.every((length: number) => Number.isFinite(length) && length >= 0)) {
            chrome.push(`[${dash.map(formatNumber).join(' ')}] 0 d`);
        }
        chrome.push(...formWidgetBorder(width, height, stroke, legacyBorder), 'S', 'Q');
    }
    const clip=`0 0 ${formatNumber(width)} ${formatNumber(height)} re W n`;
    const text=['q',clip,'BT',`/${plan.fontName} ${formatNumber(fontSize)} Tf`,plan.colorOperator,
        `${formatNumber(lineHeight)} TL`,...textCommands,'ET','Q'].join('\n');
    if(previous?.source) {
        const preserved=replaceVariableText(previous.model,previous.source,text,plan,width,height);
        if(preserved) return preserved;
    }
    const content=['q',clip,...chrome,'Q','/Tx BMC',text,'EMC'].join('\n');
    return pdfAuthoredContentDraft(content, {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, width, height],
        Resources: dict({ Font: dict({ [plan.fontName]: plan.fontResource }) }),
    });
}

interface FormWriter extends ObjectWriter, PendingWriter {
    environmentBonds?: PdfEnvironment;
    catalogRef: PdfRefValue | null;
    formValues: ReadonlyMap<string, FormChange>;
    formIndexes: ReadonlyMap<string, number[]>;
}

export function writePdfFormFieldValues({ model, environmentBonds, formValues, formIndexes, addObject, nextRef, catalogRef, pendingDict, replaceEntries }: FormWriter) {
    const fields = extractPdfAcroFormFields(model);
    const explicitAppearanceMatrix = Number(effectivePdfVersion(model)) < 1.3;
    const ensureEmbedded=taggedFormAppearances(model,environmentBonds,nextRef,addObject);
    let generatedTextAppearance = false;
    for (const [fieldName, value] of formValues) {
        const matches = fields.filter(({ name: candidate, terminal }) => terminal && candidate === fieldName);
        if (matches.length>1) throw new Error('PDF 表单字段重名，请先解除名称冲突。');
        const [field] = matches;
        const fieldRef = editableRefSnapshot(field?.ref);
        const fieldObject = fieldRef ? model.objects.get(objectKey(fieldRef.objectNumber, fieldRef.generationNumber)) : null;
        if (!field || !fieldRef || !isPdfDict(fieldObject?.value)) throw new Error(`PDF form field cannot be written: ${fieldName}`);
        const resetting = value === PDF_FORM_VALUE_RESET;
        const requestedValue = resetting ? field.defaultValue : value;
        if (requestedValue != null && typeof requestedValue !== 'string'
            && (!isList(requestedValue) || !requestedValue.every(item => typeof item === 'string'))) {
            throw new TypeError('Invalid PDF form default value');
        }
        const choiceSelection = field.type === 'Ch' && requestedValue != null
            ? pdfChoiceFieldSelection(field, requestedValue, formIndexes.get(fieldName)) : null;
        const effectiveValue = choiceSelection?.value ?? requestedValue
            ?? (field.type === 'Btn' ? 'Off' : field.type === 'Ch' ? [] : '');
        const button = field.type === 'Btn';
        if (button && typeof effectiveValue !== 'string') throw new TypeError('Invalid PDF button value');
        const encodedValue = isList(effectiveValue) ? effectiveValue.map(encodeFormValue)
            : button ? name(effectiveValue) : encodeFormValue(effectiveValue);
        const fieldEntries = { ...fieldObject.value.entries };
        if (requestedValue === null || resetting && requestedValue === undefined) delete fieldEntries.V;
        else fieldEntries.V = encodedValue;
        if (choiceSelection?.selectedIndexes) fieldEntries.I = [...choiceSelection.selectedIndexes];
        else if (field.type === 'Ch') delete fieldEntries.I;
        if (button && typeof effectiveValue === 'string') {
            for (const widget of field.widgets ?? []) {
                const widgetRef = editableRefSnapshot(widget.ref);
                const widgetObject = widgetRef ? model.objects.get(objectKey(widgetRef.objectNumber, widgetRef.generationNumber)) : null;
                if (!widgetRef || !isPdfDict(widgetObject?.value)) continue;
                const widgetState = name(pdfButtonWidgetAppearanceState(field, widget, effectiveValue));
                if (objectKey(widgetRef.objectNumber, widgetRef.generationNumber) === objectKey(fieldRef.objectNumber, fieldRef.generationNumber)) {
                    fieldEntries.AS = widgetState;
                }
                else addObject(widgetRef, dict({ ...widgetObject.value.entries, AS: widgetState }));
            }
        }
        else if ((field.type === 'Tx' || field.type === 'Ch') && field.widgets?.length) {
            const plan = formTextAppearancePlan(model, field, effectiveValue, choiceSelection?.selectedIndexes);
            ensureEmbedded(plan);
            for (const widget of field.widgets) {
                const widgetRef = editableRefSnapshot(widget.ref);
                const widgetObject = widgetRef ? model.objects.get(objectKey(widgetRef.objectNumber, widgetRef.generationNumber)) : null;
                if (!widgetRef || !isPdfDict(widgetObject?.value)) throw new Error(`PDF form widget cannot be written: ${fieldName}`);
                const hasBorderStyle = resolvedDict(model, widgetObject.value.entries.BS) !== null;
                const variants={...(resolvedDict(model,widgetObject.value.entries.AP)?.entries??{})};
                // Absent rollover/down states already fall back to N. For
                // explicit state dictionaries replace only the selected entry.
                for(const variant of ['N','R','D']) {
                    if(variant!=='N' && variants[variant]===undefined) continue;
                    const choices=resolvedDict(model,variants[variant]);
                    const state=widget.appearanceState;
                    if(choices && (!state || !Object.hasOwn(choices.entries,state)))
                        throw new Error('文字外观没有可定位的选中状态。');
                    const source=choices && state ? choices.entries[state] : variants[variant];
                    const appearanceRef=nextRef();
                    const appearanceStream=createFormTextAppearanceStream(plan,widget,hasBorderStyle,{model,...(source !== undefined && { source })});
                    if(explicitAppearanceMatrix && !appearanceStream.dict.entries.Matrix)
                        appearanceStream.dict.entries.Matrix=[1,0,0,1,0,0];
                    addObject(appearanceRef,appearanceStream);
                    variants[variant]=choices && state ? dict({...choices.entries,[state]:appearanceRef}):appearanceRef;
                }
                const appearance=dict(variants);
                if (objectKey(widgetRef.objectNumber, widgetRef.generationNumber) === objectKey(fieldRef.objectNumber, fieldRef.generationNumber)) {
                    fieldEntries.AP = appearance;
                }
                else addObject(widgetRef, dict({ ...widgetObject.value.entries, AP: appearance }));
            }
            generatedTextAppearance = true;
        }
        addObject(fieldRef, dict(fieldEntries));
    }
    if (!generatedTextAppearance) return;
    const catalog = catalogRef ? pendingDict(catalogRef) : null;
    const acroFormValue = (catalog ?? model.catalog).entries.AcroForm;
    if (isPdfRef(acroFormValue)) {
        const acroForm = pendingDict(acroFormValue);
        if (!acroForm) throw new Error('PDF AcroForm dictionary is unavailable for appearance generation');
        replaceEntries(acroFormValue, { ...acroForm.entries, NeedAppearances: false });
    } else if (catalogRef && catalog && isPdfDict(acroFormValue)) {
        const acroForm = dict({ ...acroFormValue.entries, NeedAppearances: false });
        replaceEntries(catalogRef, { ...catalog.entries, AcroForm: acroForm });
    } else {
        throw new Error('PDF AcroForm dictionary is unavailable for appearance generation');
    }
}

function resolvedDict(model: PdfDocumentModel, value: PdfValue | undefined): PdfDictValue | null { const resolved = model.resolve(value); return isPdfDict(resolved) ? resolved : null; }
function parseRefSnapshot(value: string | undefined) { const match = /^(\d+)[ :](\d+)$/u.exec(value ?? ''); return match ? { objectNumber: Number(match[1]), generationNumber: Number(match[2]) } : null; }
function editableRefSnapshot(value: string | undefined) { const parsed = parseRefSnapshot(value); return parsed ? { kind: 'ref' as const, ...parsed } : null; }
function escapePdfText(value: string) { return value.replace(/\\/gu, '\\\\').replace(/\(/gu, '\\(').replace(/\)/gu, '\\)').replace(/\r/gu, '\\r').replace(/\n/gu, '\\n'); }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
export function encodeFormValue(value: string) {
    return decodePdfTextString(value) === value ? value : Buffer.from(encodePdfTextStringHex(value), 'hex').toString('latin1');
}
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
