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
import { isList } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { isWordArtBorder } from '@mokrew/docx-shared/word-art-borders';
import { OOXML_NAMESPACE, ooxmlElement, ooxmlName, childOoxmlElements, getOoxmlAttribute, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { wordLinkedPicture } from '../../wordLinkedFields.js';
import { addWordImagePart, retireWordPictureReference } from './wordDocumentEditor.part07.js';
import { attribute, wordRelationshipNamespace, ensureNamespace, unqualifiedAttribute, directWordChild, isWord, normalizeColor, removeNode, wordElement, wordName } from './wordDocumentEditor.part09.js';

const colors = ['color', 'themeColor', 'themeTint', 'themeShade'];
const sides = ['top', 'left', 'bottom', 'right'] as const;
const strokeStyles = new Set(['single', 'thick', 'double', 'dotted', 'dashed']);

// A color-only command keeps any background picture. A drawing change must
// name the image explicitly, so a partial edit never retires an imported part.
function replacePageDrawing(existing: OoxmlXmlElement, old: OoxmlXmlElement) {
    const [fill,...extra] = childOoxmlElements(old);
    if (!fill || extra.length || fill.name.namespaceUri !== OOXML_NAMESPACE.vml || fill.name.localName !== 'fill'
        || childOoxmlElements(fill).length || childOoxmlElements(existing).length !== 1) {
        throw new Error('Cannot replace a complex DOCX page background drawing');
    }
    const preserved = (node: OoxmlXmlElement,plain: string[]) => node.attributes.some(({name})=> {
        if (name.namespaceUri === OOXML_NAMESPACE.xmlns) return false;
        if (!name.namespaceUri) return !plain.includes(name.localName);
        if (node !== fill) return true;
        if (name.namespaceUri === OOXML_NAMESPACE.officeVml) return name.localName !== 'relid';
        return ![OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes].includes(name.namespaceUri as typeof OOXML_NAMESPACE.relationshipAttributes)
            || name.localName !== 'id';
    });
    if (preserved(old,['id','fillcolor']) || preserved(fill,['type']))
        throw new Error('DOCX page picture carries additional drawing attributes');
    const ids = [
        getOoxmlAttribute(fill,OOXML_NAMESPACE.relationshipAttributes,'id'),
        getOoxmlAttribute(fill,OOXML_NAMESPACE.strictRelationshipAttributes,'id'),
        getOoxmlAttribute(fill,OOXML_NAMESPACE.officeVml,'relid'),
    ].filter(value=>value!==undefined);
    const kind = getOoxmlAttribute(fill,undefined,'type');
    if (ids.length !== 1 || !['frame','tile',undefined].includes(kind)) {
        throw new Error('DOCX page picture needs one image relationship');
    }
    removeNode(existing,old);
    return ids[0];
}

export function patchWordPageBackground(context: WordAstContext, color: string|null, options: Partial<WordCommand<'word.setPageBackground'>>={}, entries: OoxmlDraftEntries, partPath: string) {
    const existing = directWordChild(context.root, 'background');
    const old = existing && childOoxmlElements(existing).find(n => n.name.namespaceUri === OOXML_NAMESPACE.vml && n.name.localName === 'background');
    const picture = options.image;
    if (picture !== undefined && picture !== null) {
        if (context.wordNamespace !== OOXML_NAMESPACE.wordprocessingml)
            throw new Error('Strict DOCX does not support VML background fills');
        if (typeof picture?.tile !== 'boolean' || typeof picture.base64 !== 'string' || picture.base64.length > 80_000_000
            || color === null || options.gradient || options.themeColor)
            throw new Error('Invalid DOCX page background picture');
        const probe = wordLinkedPicture(Buffer.from(picture.base64, 'base64'));
        if (!probe?.width || !probe.height || probe.mimeType !== picture.mimeType)
            throw new Error('DOCX page background media type does not match image');
    }
    let replaced: string | undefined;
    if (old && getOoxmlAttribute(old,undefined,'id') === '_mokrew_page_gradient') removeNode(existing,old);
    else if (old && picture !== undefined) replaced = replacePageDrawing(existing, old);
    else if (options.gradient && old) throw new Error('The DOCX page already contains a native drawing');
    if (picture && existing && childOoxmlElements(existing).length)
        throw new Error('Cannot replace a complex DOCX page background drawing');
    if (replaced && !picture) retireWordPictureReference(partPath, context, replaced);
    if (color === null) {
        if (!existing) return;
        for (const key of colors) setOoxmlAttribute(existing, wordName(context, key), undefined);
        if (!existing.attributes.length && !existing.children.some(child => child.kind !== 'text' || child.value.trim())) removeNode(context.root, existing);
        return;
    }
    const rgb = normalizeColor(color);
    if (!rgb) throw new TypeError('DOCX page background requires an RGB color');
    const background = existing ?? wordElement(context, 'background');
    if (!existing) context.root.children.unshift(background);
    setOoxmlAttribute(background, wordName(context, 'color'), rgb);
    if (picture) {
        const {relationshipId} = addWordImagePart(entries,partPath,context,picture);
        const ns = wordRelationshipNamespace(context);
        const fill = ooxmlElement(ooxmlName('v','fill',OOXML_NAMESPACE.vml),[
            unqualifiedAttribute('type',picture.tile ? 'tile' : 'frame'),
            attribute(ooxmlName('r','id',ns),relationshipId),
        ]);
        const shape = ooxmlElement(ooxmlName('v','background',OOXML_NAMESPACE.vml),[
            unqualifiedAttribute('id','_mokrew_page_picture'),unqualifiedAttribute('fillcolor','#'+rgb),
        ],[fill]);
        ensureNamespace(shape,'v',OOXML_NAMESPACE.vml);
        ensureNamespace(shape,'r',ns);
        background.children.push(shape);
        if (replaced) retireWordPictureReference(partPath,context,replaced);
    }
    if (options.gradient) {
        if (context.wordNamespace !== OOXML_NAMESPACE.wordprocessingml) throw new Error('Strict DOCX does not support VML background fills');
        const end = normalizeColor(options.gradient.endColor), angle = options.gradient.angle;
        if (!end || options.themeColor || ![0,45,90,135].includes(angle)) throw new Error('Invalid DOCX page gradient');
        ensureNamespace(context.root,'v',OOXML_NAMESPACE.vml);
        const name = (local: string) => ooxmlName('v',local,OOXML_NAMESPACE.vml);
        const attr = unqualifiedAttribute;
        background.children.push(ooxmlElement(name('background'),[
            attr('id','_mokrew_page_gradient'),attr('fillcolor','#'+rgb),
        ],[ooxmlElement(name('fill'),[
            attr('type','gradient'),attr('color2','#'+end),attr('angle',String(angle)),attr('focus','0%'),
        ])]));
    }
    for (const key of ['themeColor','themeTint','themeShade'] as const){
        const value=options[key]??undefined;
        if(value!==undefined && (typeof value!=='string'||(key==='themeColor'
            ? !/^(?:dark[12]|light[12]|accent[1-6]|hyperlink|followedHyperlink)$/u.test(value)
            : !options.themeColor||!/^[a-f0-9]{2}$/iu.test(value))))throw new Error('Invalid DOCX page background theme color');
        setOoxmlAttribute(background,wordName(context,key),value);
    }
}

function sectionAt(context: WordAstContext, id: string) {
    const sections: OoxmlXmlElement[] = [];
    for (const node of childOoxmlElements(context.body)) {
        const paragraph = isWord(node, 'p') ? directWordChild(node, 'pPr') : undefined;
        const current = paragraph && directWordChild(paragraph, 'sectPr');
        if (current) sections.push(current);
        if (isWord(node, 'sectPr')) sections.push(node);
    }
    const index = typeof id === 'string' ? /^word:section:(\d+)$/u.exec(id)?.[1] : undefined;
    const existing = index === undefined ? undefined : sections[Number(index)];
    if (existing) return existing;
    const final = directWordChild(context.body, 'sectPr');
    if (index === undefined || Number(index) !== sections.length || final && sections.includes(final)) {
        throw new Error('DOCX section was not found');
    }
    const section = wordElement(context, 'sectPr');
    context.body.children.push(section);
    return section;
}

function ensureProperty(context: WordAstContext, section: OoxmlXmlElement, name: string) {
    const original = directWordChild(section, name);
    if (original) return original;
    const item = wordElement(context, name);
    insertWordPropertyChild(context, section, item);
    return item;
}

function updateAttribute(context: WordAstContext, node: OoxmlXmlElement, name: string, value: number | string | undefined) {
    setOoxmlAttribute(node, wordName(context, name), value === undefined ? undefined : String(value));
}

function bounded(value: number, minimum: number, maximum: number, field: string, whole = false) {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum || value > maximum || whole && !Number.isInteger(value)) {
        throw new RangeError('Invalid DOCX ' + field);
    }
    return value;
}

export function patchWordSectionLineNumbers(context: WordAstContext, command: WordCommand<'word.setSectionLineNumbers'>) {
    const section = sectionAt(context, command.sectionId);
    const existing = directWordChild(section, 'lnNumType');
    if (command.numbering === null) {
        if (existing) removeNode(section, existing);
        return;
    }
    const { start, countBy, distance, restart } = command.numbering ?? {};
    if (!['continuous', 'newPage', 'newSection'].includes(restart)) throw new Error('Invalid DOCX line numbering restart');
    const skip = bounded(start, 1, 32768, 'first line number', true) - 1;
    const increment = bounded(countBy, 1, 100, 'line numbering interval', true);
    const position = distance === undefined || distance === null ? undefined : Math.round(bounded(distance, 0, 720, 'line numbering distance') * 20);
    const node = existing ?? ensureProperty(context, section, 'lnNumType');
    updateAttribute(context, node, 'start', skip);
    updateAttribute(context, node, 'countBy', increment);
    updateAttribute(context, node, 'distance', position);
    updateAttribute(context, node, 'restart', restart);
}

export function patchWordSectionPageBorders(context: WordAstContext, command: WordCommand<'word.setSectionPageBorders'>) {
    const section = sectionAt(context, command.sectionId);
    const current = directWordChild(section, 'pgBorders');
    if (command.borders === null) {
        if (current) removeNode(section, current);
        return;
    }
    const { edges, display, offsetFrom, zOrder } = command.borders ?? {};
    if (!['allPages','firstPage','notFirstPage'].includes(display) || !['page','text'].includes(offsetFrom)
        || !['front','back'].includes(zOrder) || !edges || typeof edges !== 'object' || isList(edges)
        || Object.keys(edges).length === 0 || Object.keys(edges).some(edge => !sides.some(side=>side===edge))) {
        throw new TypeError('Invalid DOCX page border settings');
    }
    const borders = current ?? ensureProperty(context, section, 'pgBorders');
    updateAttribute(context, borders, 'display', display);
    updateAttribute(context, borders, 'offsetFrom', offsetFrom);
    updateAttribute(context, borders, 'zOrder', zOrder);
    for (const side of sides) {
        if (!Object.hasOwn(edges, side)) continue;
        const existing = directWordChild(borders, side);
        const value = edges[side];
        if (value === null) { if (existing) removeNode(borders, existing); continue }
        const art=value && isWordArtBorder(value.style);
        if (!value || !art && !strokeStyles.has(value.style)) throw new TypeError('Invalid DOCX page border stroke');
        // w:sz is measured in points for art borders and eighths for strokes.
        const width = art ? bounded(value.size,1,31,'art border width',true)
            : Math.round(bounded(value.size, .25, 12, 'page border width') * 8);
        const gap = bounded(value.space, 0, 31, 'page border offset', true);
        const color = normalizeColor(value.color);
        if (!color) throw new TypeError('Invalid DOCX page border color');
        const node = existing ?? wordElement(context, side);
        if (!existing) {
            const following = borders.children.findIndex(child => child.kind === 'element'
                && child.name.namespaceUri === context.wordNamespace && sides.findIndex(edge=>edge===child.name.localName) > sides.indexOf(side));
            borders.children.splice(following < 0 ? borders.children.length : following, 0, node);
        }
        for (const key of ['themeColor','themeTint','themeShade'] as const) updateAttribute(context, node, key, undefined);
        updateAttribute(context, node, 'val', value.style);
        updateAttribute(context, node, 'sz', width);
        updateAttribute(context, node, 'space', gap);
        updateAttribute(context, node, 'color', color);
    }
    if (!sides.some(side => directWordChild(borders, side)) && !borders.children.some(child => child.kind === 'element')) removeNode(section, borders);
}
