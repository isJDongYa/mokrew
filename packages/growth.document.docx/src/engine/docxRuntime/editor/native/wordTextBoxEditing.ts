// @ts-nocheck
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName,
  parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordDrawingFrame } from './wordDrawingFrame.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { wordArtPreset, wordArtPresets, wordArtTextNode } from '../../parser/wordTextBox.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';
import { escapeXml, requireWordDrawing, descendantElementsByLocalName, setElementText, textContentInEngine } from './wordDocumentEditor.part09.js';
import { writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';

const shapeNamespace = OOXML_NAMESPACE.wordprocessingShape;
const property = (name) => ooxmlName('', name, '');
const attribute = (node, name) => getOoxmlAttribute(node, undefined, name);
const shapeChild = (node, name) => node && childOoxmlElements(node, shapeNamespace, name)[0];

export function isWordTextBoxCommand(command) {
    return ['word.insertShape','word.insertTextBox', 'word.insertWordArt', 'word.setTextBoxText', 'word.editTextBoxParagraph', 'word.linkTextBoxes', 'word.setTextBoxDirection'].includes(command.kind);
}

export function writeWordTextBoxCommand(context, command) {
    if (command.kind === 'word.insertShape' || command.kind === 'word.insertTextBox' || command.kind === 'word.insertWordArt') return insertTextBox(context, command);
    const box = requireTextBox(context, command.drawingId);
    if (command.kind === 'word.setTextBoxDirection') {
        const body = shapeChild(box,'bodyPr');
        if (!body || wordArtPreset(box) || !['horz','eaVert'].includes(command.direction) || shapeChild(box,'linkedTxbx')
            || attribute(shapeChild(box,'txbx')??{attributes:[]},'id')) throw new Error('Select an unlinked Word text box');
        setOoxmlAttribute(body,property('vert'),command.direction);
        return;
    }
    if (command.kind === 'word.editTextBoxParagraph') {
        const story = childOoxmlElements(shapeChild(box, 'txbx') ?? { children: [] }, context.wordNamespace, 'txbxContent')[0];
        const paragraph = story && childOoxmlElements(story, context.wordNamespace, 'p')[command.paragraphIndex];
        if (!Number.isSafeInteger(command.paragraphIndex) || !paragraph || wordArtPreset(box)) {
            throw new Error('Select a paragraph in a native Word text box story');
        }
        if (command.format) formatWordRunRange(context, paragraph, command, false);
        else writeWordTextSelectionEdit(context, { ...command, kind: command.split ? 'word.splitAtSelection' : 'word.editTextSelection' }, paragraph);
        return;
    }
    if (command.kind === 'word.setTextBoxText') {
        if (wordArtPreset(box)) {
            const target = wordArtTextNode(box);
            if (!target) throw new Error('This WordArt has rich or linked content that requires its source application');
            setElementText(target, validatedWordArtText(command.text));
            return;
        }
        const contents = plainStory(context, box);
        if (!contents) throw new Error('Edit rich text or linked continuations in the first text box using its source application');
        contents.children = storyParagraphs(context, command.text);
        return;
    }
    const target = requireTextBox(context, command.targetDrawingId);
    if (wordArtPreset(box) || wordArtPreset(target)) throw new Error('WordArt is not a linked text box');
    const contents = plainStory(context, target);
    const source = shapeChild(box, 'txbx');
    if (box === target || !source || !contents || /\S/u.test(textContentInEngine(contents))) {
        throw new Error('Link a text-box story to a different empty text box');
    }
    const knownStories = findOoxmlElements(context.body, shapeNamespace, 'txbx');
    const continuations = findOoxmlElements(context.body, shapeNamespace, 'linkedTxbx');
    const known = new Set([...knownStories, ...continuations].map(node => attribute(node, 'id')));
    const original = shapeChild(target, 'txbx');
    const replacedStory = attribute(original, 'id');
    if (replacedStory !== undefined && continuations.some(node => attribute(node, 'id') === replacedStory)) {
        throw new Error('The destination text box already starts a linked story');
    }
    const id = attribute(source, 'id') ?? nextNumericId(known, 1);
    const sequence = Math.max(0, ...continuations.filter(node => attribute(node, 'id') === id)
        .map(node => Number(attribute(node, 'seq')))) + 1;
    if (!/^\d{1,5}$/u.test(id) || Number(id) > 65_535 || !Number.isSafeInteger(sequence) || sequence > 65_535) {
        throw new RangeError('This linked text story cannot take another text box');
    }
    if (knownStories.some(story => story !== source && attribute(story, 'id') === id)) {
        throw new Error('The text-box story identifier is ambiguous');
    }
    setOoxmlAttribute(source, property('id'), id);
    target.children[target.children.indexOf(original)] = ooxmlElement(ooxmlName(original.name.prefix, 'linkedTxbx', shapeNamespace), [
        { name: property('id'), value: id }, { name: property('seq'), value: String(sequence) },
    ]);
}

function requireTextBox(context, id) {
    const placement = requireWordDrawing(context, id, 'wsp');
    const shapes = findOoxmlElements(placement, shapeNamespace, 'wsp');
    if (shapes.length !== 1 || !shapeChild(shapes[0], 'txbx') && !shapeChild(shapes[0], 'linkedTxbx')) {
        throw new Error('Select a single native Word text box');
    }
    return shapes[0];
}

function plainStory(context, box) {
    const current = shapeChild(box, 'txbx');
    if (!current) return;
    const story = childOoxmlElements(current, context.wordNamespace, 'txbxContent')[0];
    if (!story) return;
    const only = (node, allowed) => childOoxmlElements(node).every(child =>
        child.name.namespaceUri === context.wordNamespace && allowed.includes(child.name.localName));
    if (!only(story, ['p']) || childOoxmlElements(story).some(paragraph =>
        !only(paragraph, ['r']) || childOoxmlElements(paragraph).some(run => !only(run, ['t', 'tab', 'br', 'cr'])))) return;
    return story;
}

function storyParagraphs(context, value) {
    if (typeof value !== 'string' || value.length > 32_767 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) {
        throw new TypeError('Text box content must be valid text with at most 32,767 characters');
    }
    return value.replace(/\r\n?/gu, '\n').split('\n').map(line => createParagraph(context, [{ text: line }]));
}

function validatedWordArtText(value) {
    if (typeof value !== 'string' || !value.trim() || value.length > 160 || !value.isWellFormed() || /[\x00-\x1f\uFFFE\uFFFF]/u.test(value)) {
        throw new TypeError('Enter one line of WordArt text with up to 160 characters');
    }
    return value;
}

function insertTextBox(context, command) {
    const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const wp = strict ? OOXML_NAMESPACE.strictWordprocessingDrawing : OOXML_NAMESPACE.wordprocessingDrawing;
    const a = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const shape = command.kind === 'word.insertShape';
    const geometry = shape ? command.geometry : 'rect';
    if (!['rect','roundRect','ellipse','diamond','rightArrow','triangle'].includes(geometry))
        throw new TypeError('Unsupported drawing geometry');
    const art = command.kind === 'word.insertWordArt';
    if (art && !wordArtPresets.includes(command.preset)) throw new TypeError('Choose a supported WordArt preset');
    const color = art ? String(command.color ?? '125A7C').replace(/^#/u, '') : '';
    if (art && !/^[0-9a-f]{6}$/iu.test(color)) throw new TypeError('Enter a hex WordArt color');
    const taken = new Set(descendantElementsByLocalName(context.root, 'docPr').map(node => attribute(node, 'id')));
    const id = nextNumericId(taken, 1);
    const title = command.name ?? (art ? 'WordArt ' : shape ? 'Shape ' : 'Text Box ') + id;
    if (typeof title !== 'string' || title.length > 255 || /[\u0000-\u001f]/u.test(title)) throw new Error('Enter a valid text-box name');
    const width = Number(command.width ?? (art ? 280 : 252)), height = Number(command.height ?? 90);
    if (!(width >= 24 && width <= 1200 && height >= 24 && height <= 1200)) throw new RangeError('Text box width and height must be between 24 and 1,200 points');
    const cx = Math.round(width * 12_700), cy = Math.round(height * 12_700);
    const surface = shape ? '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"><a:shade val="65000"/></a:schemeClr></a:solidFill></a:ln>' : art ? '<a:noFill/><a:ln><a:noFill/></a:ln>'
        : '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="646C73"/></a:solidFill></a:ln>';
    const flow = art
        ? `wrap="none" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0" fromWordArt="1"><a:prstTxWarp prst="${command.preset}"><a:avLst/></a:prstTxWarp>`
        : 'wrap="square" anchor="t">';
    const {start,wrap,end} = wordDrawingFrame(command);
    const nonVisual = shape ? '<wps:cNvSpPr/>' : '<wps:cNvSpPr txBox="1"/>';
    const content = shape ? '' : '<wps:txbx><w:txbxContent/></wps:txbx>';
    const raw = `<w:p xmlns:w="${context.wordNamespace}" xmlns:wp="${wp}" xmlns:a="${a}" xmlns:wps="${shapeNamespace}" xmlns:mc="${OOXML_NAMESPACE.markupCompatibility}" mc:Ignorable="wps"><w:r><w:drawing>${start}<wp:extent cx="${cx}" cy="${cy}"/>${wrap}<wp:docPr id="${id}" name="${escapeXml(title)}"/><a:graphic><a:graphicData uri="${shapeNamespace}"><wps:wsp>${nonVisual}<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="${geometry}"><a:avLst/></a:prstGeom>${surface}</wps:spPr>${content}<wps:bodyPr vert="${!art&&command.direction==='eaVert'?'eaVert':'horz'}" ${flow}<a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>${end}</w:drawing></w:r></w:p>`;
    const paragraph = parseOoxmlXml(raw).children.find(node => node.kind === 'element');
    if (!shape) findOoxmlElements(paragraph, context.wordNamespace, 'txbxContent')[0].children = art
        ? [createParagraph(context, [{ text: validatedWordArtText(command.text), bold: true, fontSize: 28, fontFamily: 'Arial', color }], { alignment: 'center' })]
        : storyParagraphs(context, command.text ?? '');
    insertBodyBlock(context, command.afterParagraphId, paragraph);
}
