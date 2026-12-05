// @ts-nocheck
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { isPdfRef } from '../syntax/pdfValues.js';
import { pdfPartialFieldName } from './pdfFormDefinitionEditing.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfDict as dict, pdfName as name, resolvePdfArray, resolvedPdfDict } from './pdfSessionMutationValues.js';
import { createFormTextAppearanceStream, encodeFormValue } from './pdfTextAppearanceEditing.js';

const types = { text: 'Tx', choice: 'Ch', checkbox: 'Btn', radio: 'Btn', signature: 'Sig', button: 'Btn' };
const flags = { choice: 1 << 17, radio: 1 << 15, button: 1 << 16 };
const background = [0.93, 0.96, 1];
const border = [0.31, 0.41, 0.56];
const chrome = { appearanceCharacteristics: { backgroundColor: background, borderColor: border }, borderStyle: { width: 1 } };

export function validatePdfFormFieldCreation(model, page, command) {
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

export function writePdfFormFieldCreation({ model, page, command, addObject, nextRef }) {
    const type = command.fieldType;
    const currentForm = model.catalog.entries.AcroForm;
    const form = resolvedPdfDict(model, currentForm)?.entries ?? {};
    const resources = resolvedPdfDict(model, form.DR)?.entries ?? {};
    const fonts = { ...resolvedPdfDict(model, resources.Font)?.entries };
    let fontName = 'MokrewForm';
    while (fontName in fonts) fontName += '1';
    let font;
    if (['text', 'choice', 'signature', 'button', 'radio'].includes(type)) {
        font = nextRef();
        fonts[fontName] = font;
        addObject(font, dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }));
    }
    const fieldRef = nextRef();
    const field = {
        FT: name(types[type]), T: encodeFormValue(pdfPartialFieldName(command.name)),
        ...(command.description ? { TU: encodeFormValue(command.description) } : {}),
        ...(flags[type] ? { Ff: flags[type] } : {}),
    };
    if (type === 'text' || type === 'choice') field.DA = `/${fontName} 0 Tf 0 g`;
    if (type === 'choice') field.Opt = command.options.map(encodeFormValue);
    if (type === 'button') field.MK = dict({ CA: encodeFormValue(command.caption), BG: background, BC: border });
    if (type === 'checkbox' || type === 'radio') { field.V = name('Off'); field.DV = name('Off'); }

    const textAppearance = (rect, text) => createFormTextAppearanceStream({ fontName, fontResource: font,
        configuredFontSize: 0, colorOperator: '0.13 0.2 0.31 rg', text, multiline: false }, { rect, ...chrome });
    const writeWidget = (box, off, on, state) => {
        const offRef = nextRef();
        addObject(offRef, off);
        let normal = offRef;
        if (on) {
            const onRef = nextRef();
            addObject(onRef, on);
            normal = dict({ Off: offRef, [state]: onRef });
        }
        return { Type: name('Annot'), Subtype: name('Widget'), F: 4, P: page.pageRef,
            Rect: box, AP: dict({ N: normal }), ...(on ? { AS: name('Off') } : {}) };
    };
    const { x, y, width, height } = command;
    const rectangle = top => [x, top - height, x + width, top];
    let widgets;
    if (type === 'radio') {
        widgets = command.options.map((option, index) => {
            const rect = rectangle(y - (height + 6) * index);
            const widgetRef = nextRef();
            const ap = selected => markAppearance(width, height, selected, { text: option, fontName, font });
            addObject(widgetRef, dict({ ...writeWidget(rect, ap(false), ap(true), option), Parent: fieldRef }));
            return widgetRef;
        });
        field.Kids = widgets;
    } else {
        const rect = rectangle(y);
        const ap = checked => markAppearance(width, height, checked);
        const widget = type === 'checkbox' ? writeWidget(rect, ap(false), ap(true), 'Yes')
            : writeWidget(rect, textAppearance(rect, type === 'button' ? command.caption : type === 'signature' ? 'Signature' : ''));
        Object.assign(field, widget);
        if (type === 'text' || type === 'choice') field.MK = dict({ BG: background, BC: border });
        widgets = [fieldRef];
    }
    addObject(fieldRef, dict(field));
    const acroFormRef = isPdfRef(currentForm) ? currentForm : nextRef();
    addObject(acroFormRef, dict({ ...form, Fields: [...resolvePdfArray(model, form.Fields), fieldRef],
        ...(font ? { DR: dict({ ...resources, Font: dict(fonts) }) } : {}) }));
    if (!isPdfRef(currentForm)) addObject(model.trailer.entries.Root, dict({ ...model.catalog.entries, AcroForm: acroFormRef }));
    addObject(page.pageRef, dict({ ...page.dict.entries, Annots: [...resolvePdfArray(model, page.dict.entries.Annots), ...widgets] }));
}

function markAppearance(width, height, selected, label) {
    const side = Math.max(2, Math.min(width, height) - 4);
    const y = (height - side) / 2;
    const mark = ['q', `0 0 ${width} ${height} re W n`, '0.93 0.96 1 rg 0.31 0.41 0.56 RG 1 w'];
    const circle = (x, y, r) => {
        const z = r * 0.55228475;
        return `${x + r} ${y} m ${x + r} ${y + z} ${x + z} ${y + r} ${x} ${y + r} c ${x - z} ${y + r} ${x - r} ${y + z} ${x - r} ${y} c ${x - r} ${y - z} ${x - z} ${y - r} ${x} ${y - r} c ${x + z} ${y - r} ${x + r} ${y - z} ${x + r} ${y} c`;
    };
    if (label) {
        mark.push(circle(2 + side / 2, height / 2, side / 2), 'B');
        if (selected) mark.push('0.13 0.2 0.31 rg', circle(2 + side / 2, height / 2, side / 4), 'f');
    } else {
        mark.push(`2 ${y} ${side} ${side} re B`);
        if (selected) mark.push('0.13 0.2 0.31 RG 1.5 w', `${2 + side * .2} ${y + side * .5} m ${2 + side * .42} ${y + side * .25} l ${2 + side * .81} ${y + side * .77} l S`);
    }
    if (label) {
        const text = label.text.replace(/[()\\]/gu, '\\$&');
        const fontSize = Math.min(12, Math.max(4, height - 4));
        mark.push(`BT /${label.fontName} ${fontSize} Tf 0.13 0.2 0.31 rg 1 0 0 1 ${side + 8} ${Math.max(2, (height - fontSize) / 2)} Tm (${text}) Tj ET`);
    }
    mark.push('Q');
    return pdfAuthoredContentDraft(mark.join('\n'), { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, width, height],
        ...(label ? { Resources: dict({ Font: dict({ [label.fontName]: label.font }) }) } : {}) });
}
