// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfTextAppearanceEditing.mjs
import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { measurePdfTextBlock } from './pdfTextBlockLayout.js';
import { spacingBetweenLines } from './pdfTextBlockGeometry.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { effectivePdfVersion } from '../document/pdfDocumentHeader.js';
import { isPdfDict, isPdfRef, objectKey } from '../syntax/pdfValues.js';
import { decodePdfTextString, encodePdfTextStringHex } from '../syntax/pdfTextString.js';
import { pdfHelveticaWinAnsiWidths } from '../font/pdfFontMetrics.js';
import { pdfPredefinedEncodingNames } from '../font/pdfStandardEncodingTables.js';
import { pdfButtonWidgetAppearanceState } from './pdfButtonFieldEditing.js';
import { pdfChoiceFieldSelection } from './pdfChoiceFieldEditing.js';
import { PDF_FORM_VALUE_RESET } from './pdfFormEditingValues.js';

export function writePdfAppendedTextFont({ nextRef, addObject, completeMetrics }) {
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

export function pdfAppendedTextOperations(command, fontName = 'MokrewHelvetica', alphaName) {
    const color = command.color ?? [0, 0, 0];
    const fontSize = command.fontSize ?? 12;
    const radians = (command.rotationDegrees ?? 0) * Math.PI / 180;
    const cos = Math.cos(radians), sin = Math.sin(radians);
    const matrix = [cos, sin, -sin, cos, command.x, command.y].map(value => Number(formatNumber(value)));
    const operation = (operator, operands = []) => ({ operator, operands });
    const shows = [operation('Tm',matrix),operation('Tj',[command.text])];
    if (command.boxWidth!==undefined || /[\r\n]/u.test(command.text)) {
        const text=command.text.replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
        const font=createPdfFontDefinition(new Map(),fontName,dict({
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

export function formTextAppearancePlan(model, field, value) {
    const acroForm = resolvedDict(model, model.catalog.entries.AcroForm);
    if (!acroForm) throw new Error('PDF AcroForm dictionary is unavailable for appearance generation');
    const resources = resolvedDict(model, acroForm.entries.DR);
    const fonts = resolvedDict(model, resources?.entries.Font);
    const defaultAppearance = field.defaultAppearance;
    if (typeof defaultAppearance !== 'string') throw new Error(`PDF form field requires a default appearance for visible editing: ${field.name}`);
    const match = /\/([^\s/()[\]<>%]+)\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s+Tf\b/u.exec(defaultAppearance);
    if (!match) throw new Error(`PDF form field default appearance has no usable font: ${field.name}`);
    const fontName = match[1];
    const fontResource = fonts?.entries[fontName];
    if (fontResource === undefined) throw new Error(`PDF form field default font resource is missing: ${fontName}`);
    const multiSelectChoice = field.type === 'Ch' && ((field.flags ?? 0) & (1 << 21)) !== 0;
    const display = item => field.type === 'Ch' ? field.options?.find(option => option.exportValue === item)?.displayValue ?? item : item;
    const rawText = Array.isArray(value) ? value.map(display).join(multiSelectChoice ? '\n' : ', ') : String(display(value));
    const text = (field.flagNames ?? []).includes('Password') ? '*'.repeat([...rawText].length) : rawText;
    if (!/^[\u0000-\u00ff]*$/u.test(text)) throw new Error(`PDF form field text outside Latin-1 requires an explicit embedded font: ${field.name}`);
    for (const widget of field.widgets ?? []) {
        if (!Array.isArray(widget.rect) || widget.rect.length !== 4 || widget.rect.some((coordinate) => !Number.isFinite(coordinate))
            || widget.rect[2] <= widget.rect[0] || widget.rect[3] <= widget.rect[1]) throw new Error(`PDF form widget requires a positive rectangle: ${field.name}`);
        if (!parseRefSnapshot(widget.ref)) throw new Error(`PDF form widget requires an editable indirect object: ${field.name}`);
    }
    const configuredFontSize = Number(match[2]);
    if (!Number.isFinite(configuredFontSize) || configuredFontSize < 0) throw new Error(`PDF form field default font size is invalid: ${field.name}`);
    const color = defaultAppearance.match(/(?:^|\s)([+-]?(?:\d+(?:\.\d*)?|\.\d+))(?:\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s+([+-]?(?:\d+(?:\.\d*)?|\.\d+)))?\s+(g|rg)\b/u);
    const colorOperator = color ? `${color.slice(1, color[4] === 'rg' ? 4 : 2).join(' ')} ${color[4]}` : '0 g';
    return { fontName, fontResource, configuredFontSize, colorOperator, text, multiline: multiSelectChoice || ((field.flags ?? 0) & 4096) !== 0 };
}

function formWidgetBorder(width, height, stroke, radii) {
    const inset = stroke / 2;
    const right = width - inset;
    const top = height - inset;
    const radiusX = Math.max(0, Math.min((right - inset) / 2, radii?.[0] ?? 0));
    const radiusY = Math.max(0, Math.min((top - inset) / 2, radii?.[1] ?? 0));
    const points = (operator, ...values) => `${values.map(formatNumber).join(' ')} ${operator}`;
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

export function createFormTextAppearanceStream(plan, widget, hasBorderStyle = Boolean(widget.borderStyle)) {
    const width = widget.rect[2] - widget.rect[0];
    const height = widget.rect[3] - widget.rect[1];
    const fontSize = plan.configuredFontSize || Math.max(4, Math.min(12, height - 4));
    const lineHeight = Math.max(fontSize * 1.2, 1);
    const lines = plan.multiline ? plan.text.split(/\r\n?|\n/u) : [plan.text.replace(/\r\n?|\n/gu, ' ')];
    const encodedLines = lines.map((line) => `(${escapePdfText(line)}) Tj`);
    const textCommands = plan.multiline ? encodedLines.flatMap((line, index) => index === 0 ? [line] : ['T*', line]) : encodedLines;
    const { backgroundColor, borderColor } = widget.appearanceCharacteristics ?? {};
    const legacyBorder = hasBorderStyle ? undefined : widget.border;
    const stroke = Math.min(width, height, widget.borderStyle?.width ?? legacyBorder?.[2] ?? 1);
    const paintColor = (channels, stroking = false) => `${channels.map(formatNumber).join(' ')} ${{ 1: stroking ? 'G' : 'g', 3: stroking ? 'RG' : 'rg', 4: stroking ? 'K' : 'k' }[channels.length]}`;
    const chrome = [];
    if ([1, 3, 4].includes(backgroundColor?.length)) chrome.push(paintColor(backgroundColor), `0 0 ${formatNumber(width)} ${formatNumber(height)} re f`);
    if (stroke > 0 && [1, 3, 4].includes(borderColor?.length)) {
        const dash = hasBorderStyle ? undefined : widget.borderDash;
        chrome.push('q', paintColor(borderColor, true), `${formatNumber(stroke)} w`);
        if (dash?.some(length => length > 0) && dash.every(length => Number.isFinite(length) && length >= 0)) {
            chrome.push(`[${dash.map(formatNumber).join(' ')}] 0 d`);
        }
        chrome.push(...formWidgetBorder(width, height, stroke, legacyBorder), 'S', 'Q');
    }
    const content = [
        'q', `0 0 ${formatNumber(width)} ${formatNumber(height)} re W n`, ...chrome, 'BT',
        `/${plan.fontName} ${formatNumber(fontSize)} Tf`, plan.colorOperator,
        `${formatNumber(lineHeight)} TL`, `1 0 0 1 2 ${formatNumber(Math.max(2, height - fontSize - 2))} Tm`,
        ...textCommands, 'ET', 'Q',
    ].join('\n');
    return pdfAuthoredContentDraft(content, {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, width, height],
        Resources: dict({ Font: dict({ [plan.fontName]: plan.fontResource }) }),
    });
}

export function writePdfFormFieldValues({ model, formValues, addObject, nextRef, catalogRef, pendingDict, replaceEntries }) {
    const fields = extractPdfAcroFormFields(model);
    const explicitAppearanceMatrix = Number(effectivePdfVersion(model)) < 1.3;
    let generatedTextAppearance = false;
    for (const [fieldName, value] of formValues) {
        const field = fields.find(({ name: candidate, terminal }) => terminal && candidate === fieldName);
        const fieldRef = editableRefSnapshot(field?.ref);
        const fieldObject = fieldRef ? model.objects.get(objectKey(fieldRef.objectNumber, fieldRef.generationNumber)) : null;
        if (!fieldRef || !isPdfDict(fieldObject?.value)) throw new Error(`PDF form field cannot be written: ${fieldName}`);
        const resetting = value === PDF_FORM_VALUE_RESET;
        const requestedValue = resetting ? field.defaultValue : value;
        const choiceSelection = field.type === 'Ch' && requestedValue != null
            ? pdfChoiceFieldSelection(field, requestedValue) : null;
        const effectiveValue = choiceSelection?.value ?? requestedValue
            ?? (field.type === 'Btn' ? 'Off' : field.type === 'Ch' ? [] : '');
        const encodedValue = field.type === 'Btn' ? name(effectiveValue)
            : Array.isArray(effectiveValue) ? effectiveValue.map(encodeFormValue) : encodeFormValue(effectiveValue);
        const fieldEntries = { ...fieldObject.value.entries };
        if (requestedValue === null || resetting && requestedValue === undefined) delete fieldEntries.V;
        else fieldEntries.V = encodedValue;
        if (choiceSelection?.selectedIndexes) fieldEntries.I = [...choiceSelection.selectedIndexes];
        else if (field.type === 'Ch') delete fieldEntries.I;
        if (field.type === 'Btn') {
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
        else if (['Tx', 'Ch'].includes(field.type) && (field.widgets?.length ?? 0) > 0) {
            const plan = formTextAppearancePlan(model, field, effectiveValue);
            for (const widget of field.widgets) {
                const widgetRef = editableRefSnapshot(widget.ref);
                const widgetObject = widgetRef ? model.objects.get(objectKey(widgetRef.objectNumber, widgetRef.generationNumber)) : null;
                if (!widgetRef || !isPdfDict(widgetObject?.value)) throw new Error(`PDF form widget cannot be written: ${fieldName}`);
                const appearanceRef = nextRef();
                const hasBorderStyle = resolvedDict(model, widgetObject.value.entries.BS) !== null;
                const appearanceStream = createFormTextAppearanceStream(plan, widget, hasBorderStyle);
                if (explicitAppearanceMatrix) appearanceStream.dict.entries.Matrix = [1, 0, 0, 1, 0, 0];
                addObject(appearanceRef, appearanceStream);
                const appearance = dict({
                    ...(resolvedDict(model, widgetObject.value.entries.AP)?.entries ?? {}),
                    N: appearanceRef,
                });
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
    } else if (catalog && isPdfDict(acroFormValue)) {
        const acroForm = dict({ ...acroFormValue.entries, NeedAppearances: false });
        replaceEntries(catalogRef, { ...catalog.entries, AcroForm: acroForm });
    } else {
        throw new Error('PDF AcroForm dictionary is unavailable for appearance generation');
    }
}

function resolvedDict(model, value) { const resolved = model.resolve(value); return isPdfDict(resolved) ? resolved : null; }
function parseRefSnapshot(value) { const match = /^(\d+)[ :](\d+)$/u.exec(value ?? ''); return match ? { objectNumber: Number(match[1]), generationNumber: Number(match[2]) } : null; }
function editableRefSnapshot(value) { const parsed = parseRefSnapshot(value); return parsed ? { kind: 'ref', ...parsed } : null; }
function escapePdfText(value) { return value.replace(/\\/gu, '\\\\').replace(/\(/gu, '\\(').replace(/\)/gu, '\\)').replace(/\r/gu, '\\r').replace(/\n/gu, '\\n'); }
function formatNumber(value) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
export function encodeFormValue(value) {
    return decodePdfTextString(value) === value ? value : Buffer.from(encodePdfTextStringHex(value), 'hex').toString('latin1');
}
function name(value) { return { kind: 'name', value }; }
function dict(entries) { return { kind: 'dict', entries }; }
