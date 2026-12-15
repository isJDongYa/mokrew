// @ts-nocheck
import { childOoxmlElements, getOoxmlAttribute, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { directWordChild, isWord, normalizeColor, removeNode, wordElement, wordName } from './wordDocumentEditor.part09.js';

const colors = ['color', 'themeColor', 'themeTint', 'themeShade'];
const sides = ['top', 'left', 'bottom', 'right'];
const artStyles=new Set(['stars','apples','hearts','snowflakes','mapleLeaf','chainLink','classicalWave',
    'flowersDaisies','checkered','basicBlackDots','doubleDiamonds','trees']);
const strokeStyles = new Set(['single', 'thick', 'double', 'dotted', 'dashed']);

export function patchWordPageBackground(context, color) {
    const existing = directWordChild(context.root, 'background');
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
    for (const key of colors.slice(1)) setOoxmlAttribute(background, wordName(context, key), undefined);
}

function sectionAt(context, id) {
    const sections = [];
    for (const node of childOoxmlElements(context.body)) {
        const paragraph = isWord(node, 'p') ? directWordChild(node, 'pPr') : undefined;
        const current = paragraph && directWordChild(paragraph, 'sectPr');
        if (current) sections.push(current);
        if (isWord(node, 'sectPr')) sections.push(node);
    }
    const index = typeof id === 'string' ? /^word:section:(\d+)$/u.exec(id)?.[1] : undefined;
    if (index !== undefined && sections[Number(index)]) return sections[Number(index)];
    if (index === undefined || Number(index) !== sections.length || sections.includes(directWordChild(context.body, 'sectPr'))) {
        throw new Error('DOCX section was not found');
    }
    const section = wordElement(context, 'sectPr');
    context.body.children.push(section);
    return section;
}

function ensureProperty(context, section, name) {
    const original = directWordChild(section, name);
    if (original) return original;
    const item = wordElement(context, name);
    insertWordPropertyChild(context, section, item);
    return item;
}

function updateAttribute(context, node, name, value) {
    setOoxmlAttribute(node, wordName(context, name), value === undefined ? undefined : String(value));
}

function bounded(value, minimum, maximum, field, whole = false) {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum || value > maximum || whole && !Number.isInteger(value)) {
        throw new RangeError('Invalid DOCX ' + field);
    }
    return value;
}

export function patchWordSectionLineNumbers(context, command) {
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

export function patchWordSectionPageBorders(context, command) {
    const section = sectionAt(context, command.sectionId);
    const current = directWordChild(section, 'pgBorders');
    if (command.borders === null) {
        if (current) removeNode(section, current);
        return;
    }
    const { edges, display, offsetFrom, zOrder } = command.borders ?? {};
    if (!['allPages','firstPage','notFirstPage'].includes(display) || !['page','text'].includes(offsetFrom)
        || !['front','back'].includes(zOrder) || !edges || typeof edges !== 'object' || Array.isArray(edges)
        || Object.keys(edges).length === 0 || Object.keys(edges).some(edge => !sides.includes(edge))) {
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
        const original=existing && getOoxmlAttribute(existing,context.wordNamespace,'val');
        const art=value && (artStyles.has(value.style) || value.art===true && original && original===value.style && !strokeStyles.has(original));
        if (!value || !art && !strokeStyles.has(value.style)) throw new TypeError('Invalid DOCX page border stroke');
        // w:sz is measured in points for art borders and eighths for strokes.
        const width = art ? bounded(value.size,1,96,'art border width',true)
            : Math.round(bounded(value.size, .25, 12, 'page border width') * 8);
        const gap = bounded(value.space, 0, 31, 'page border offset', true);
        const color = normalizeColor(value.color);
        if (!color) throw new TypeError('Invalid DOCX page border color');
        const node = existing ?? wordElement(context, side);
        if (!existing) {
            const following = borders.children.findIndex(child => child.kind === 'element'
                && child.name.namespaceUri === context.wordNamespace && sides.indexOf(child.name.localName) > sides.indexOf(side));
            borders.children.splice(following < 0 ? borders.children.length : following, 0, node);
        }
        for (const key of colors.slice(1)) updateAttribute(context, node, key, undefined);
        updateAttribute(context, node, 'val', value.style);
        updateAttribute(context, node, 'sz', width);
        updateAttribute(context, node, 'space', gap);
        updateAttribute(context, node, 'color', color);
    }
    if (!sides.some(side => directWordChild(borders, side)) && !borders.children.some(child => child.kind === 'element')) removeNode(section, borders);
}
