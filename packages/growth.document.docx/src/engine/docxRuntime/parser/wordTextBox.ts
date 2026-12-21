// @ts-nocheck
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, findOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { nextListMarker, parseEastAsianLayout, parseRunProperties } from './word.part04.js';
import { mergeParagraphFormats, parseParagraphProperties } from './word.part03.js';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import { wordArtPresets } from '@mokrew/docx-shared/word-art';
import { paint } from './wordDiagramDrawing.js';

const wsh = OOXML_NAMESPACE.wordprocessingShape;
const word = new Set([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);
const drawing = new Set([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const namespace = (node, families) => node && families.has(node.name.namespaceUri);
const children = (node, name) => node ? childOoxmlElements(node, undefined, name) : [];
const pick = (node, families, name) => children(node, name).find(item => namespace(item, families));
const wsp = (node, name) => childOoxmlElements(node, wsh, name)[0];
const prop = (node, key) => getOoxmlAttribute(node, undefined, key);
const point = (value, fallback) => Number.isFinite(Number(value)) && value !== undefined ? Number(value) / 12_700 : fallback;
const unsignedShort = value => /^\d{1,5}$/u.test(value ?? '') && Number(value) <= 65_535 ? Number(value) : undefined;
const text = node => node?.children?.filter(child => child.kind === 'text').map(child => child.value).join('') ?? '';

function wordArtEffects(properties) {
    const { glyphOutline, glyphShadow, glyphFill, glyphReflection, glyphGlow } = parseRunProperties(properties);
    return {
        ...(glyphFill ? { glyphFill } : {}),
        ...(glyphReflection ? { glyphReflection } : {}),
        ...(glyphGlow ? { glyphGlow } : {}),
        ...(glyphOutline ? { glyphOutline } : {}),
        ...(glyphShadow ? { glyphShadow:true } : {}),
        ...(typeof glyphShadow==='object' ? {shadowProperties:glyphShadow} : {}),
    };
}

function wordStoryParagraph(paragraph,insideRuby=false,readPicture,wordArt=false) {
    const nativeId = getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId');
    const style = pick(paragraph, word, 'pPr');
    const alignment = prop(pick(style, word, 'jc'), 'val');
    const runs = childOoxmlElements(paragraph, undefined, 'r').filter(item => namespace(item, word)).flatMap(run => {
        const properties = pick(run, word, 'rPr');
        const font = prop(pick(properties, word, 'sz'), 'val');
        const fonts = pick(properties, word, 'rFonts');
        const fontFamily = prop(fonts, 'ascii');
        const eastAsiaFont = prop(fonts, 'eastAsia');
        const color = prop(pick(properties, word, 'color'), 'val');
        const explicit = kind => {
            const flag = pick(properties, word, kind);
            return flag ? !['false', '0', 'off'].includes(prop(flag, 'val')) : undefined;
        };
        const layout=parseEastAsianLayout(pick(properties,word,'eastAsianLayout'));
        const phonetic=!insideRuby&&pick(run,word,'ruby');
        const annotation=phonetic&&pick(phonetic,word,'rt'),base=phonetic&&pick(phonetic,word,'rubyBase');
        const settings=phonetic&&pick(phonetic,word,'rubyPr');
        const ruby=annotation&&base&&settings?{
            annotationRuns:wordStoryParagraph(annotation,true).runs, baseRuns:wordStoryParagraph(base,true).runs,
            language:prop(pick(settings,word,'lid'),'val'),fontSize:Number(prop(pick(settings,word,'hps'),'val'))/2||6,
            baseFontSize:Number(prop(pick(settings,word,'hpsBaseText'),'val'))/2||11,
            alignment:prop(pick(settings,word,'rubyAlign'),'val')}:undefined;
        const renderText = child => {
            if (!namespace(child, word)) return '';
            if (child.name.localName === 't') return text(child);
            if (child===phonetic && ruby)return ruby.baseRuns.map(r=>r.text).join('');
            if (child.name.localName === 'tab') return '\t';
            if (['br', 'cr'].includes(child.name.localName)) return '\n';
            return '';
        };
        const format = { ...(wordArt ? wordArtEffects(properties) : {}), ...(ruby?{ruby}:{}), ...(layout?{eastAsianLayout:layout}:{}), ...(font && Number(font) > 0 ? { fontSize: Number(font) / 2 } : {}),
            ...(fontFamily ? { fontFamily } : {}), ...(eastAsiaFont ? { eastAsiaFont } : {}),
            ...(/^[0-9a-f]{6}$/iu.test(color ?? '') ? { color: '#' + color } : {}),
            ...(pick(properties,word,'rtl') ? {rightToLeft:explicit('rtl')} : {}),
            bold: explicit('b'), italic: explicit('i') };
        const result = [];
        let contents = '';
        for (const child of childOoxmlElements(run)) {
            const image = readPicture && namespace(child,word) && child.name.localName === 'drawing' && readPicture(child);
            if (!image) { contents += renderText(child); continue; }
            if (contents) result.push({ text:contents, ...format });
            result.push({ text:'', image });
            contents = '';
        }
        if (contents || !result.length) result.push({ text:contents, ...format });
        return result;
    });
    const paragraphFormat=parseParagraphProperties(style);
    return { runs, ...(Object.keys(paragraphFormat).length ? {paragraphFormat} : {}), ...(nativeId ? { nativeId } : {}), ...(alignment ? { alignment } : {}), text: runs.map(run => run.text).join('') };
}

export {wordArtPresets};

export function wordArtPreset(shape) {
    const body = shape && wsp(shape, 'bodyPr');
    const preset = prop(pick(body, drawing, 'prstTxWarp'), 'prst');
    return wordArtPresets.includes(preset) ? preset : undefined;
}

export function wordArtTextNode(shape) {
    return wordArtPreset(shape) ? singleTextNode(shape) : undefined;
}

// Leave linked stories, rich paragraphs and text-box shapes with the story editor.
export function wordShapeTextNode(shape) {
    if (shape?.name.namespaceUri !== wsh || wsp(shape,'linkedTxbx') || prop(wsp(shape,'txbx'),'id') !== undefined) return;
    const [properties, duplicate] = childOoxmlElements(shape, wsh, 'cNvSpPr');
    if (!properties || duplicate) return;
    // CT_NonVisualDrawingShapeProps defaults txBox to false. Only infer a
    // label from a known preset when the document omits the flag.
    const box = prop(properties,'txBox');
    if (box === undefined) {
        const preset = prop(pick(wsp(shape,'spPr'),drawing,'prstGeom'),'prst');
        if (!hasDrawingShapePreset(preset) || isDrawingLinePreset(preset)) return;
    } else if (!['0','false'].includes(box)) return;
    const body = wsp(shape,'bodyPr');
    if (prop(body,'anchor') !== 'ctr' || (prop(body,'vert') ?? 'horz') !== 'horz' || pick(body,drawing,'prstTxWarp')) return;
    const paragraph = pick(pick(wsp(shape,'txbx'),word,'txbxContent'),word,'p');
    const style = pick(paragraph,word,'pPr');
    if (prop(pick(style,word,'jc'),'val') !== 'center' || pick(style,word,'numPr')) return;
    return singleTextNode(shape);
}

function singleTextNode(shape) {
    const initial = wsp(shape, 'txbx');
    const contents = pick(initial, word, 'txbxContent');
    const items = children(contents);
    if (items.length !== 1 || !namespace(items[0], word) || items[0].name.localName !== 'p') return undefined;
    const p = children(items[0]);
    const [run, extra] = p.filter(item => item.name.localName === 'r' && namespace(item, word));
    if (!run || extra || p.some(item => item !== run && (!namespace(item, word) || item.name.localName !== 'pPr'))) return undefined;
    const runChildren = children(run);
    const [stringNode, extraText] = runChildren.filter(item => item.name.localName === 't' && namespace(item, word));
    return stringNode && !extraText && runChildren.every(item =>
        item === stringNode || namespace(item, word) && item.name.localName === 'rPr') ? stringNode : undefined;
}

export function wordShapeInsets(body) {
    return {
        left: Math.max(0, point(prop(body, 'lIns'), 7.2)), right: Math.max(0, point(prop(body, 'rIns'), 7.2)),
        top: Math.max(0, point(prop(body, 'tIns'), 3.6)), bottom: Math.max(0, point(prop(body, 'bIns'), 3.6)),
    };
}

export function readWordTextBox(drawingElement, theme, readPicture, numbering) {
    if (!drawingElement) return;
    const shapes = drawingElement.name?.namespaceUri===wsh && drawingElement.name.localName==='wsp'
        ? [drawingElement] : findOoxmlElements(drawingElement, wsh, 'wsp');
    if (shapes.length !== 1) return;
    const shape = shapes[0];
    const initial = wsp(shape, 'txbx');
    const linked = wsp(shape, 'linkedTxbx');
    if (!initial && !linked) return;
    const story = unsignedShort(prop(initial ?? linked, 'id'));
    const sequence = linked ? unsignedShort(prop(linked, 'seq')) : 0;
    const contents = pick(initial, word, 'txbxContent');
    const body = wsp(shape, 'bodyPr');
    const preset = wordArtPreset(shape);
    const surface = wsp(shape, 'spPr');
    const line = pick(surface, drawing, 'ln');
    const direction = prop(body, 'vert');
    const rotatedLegacy = ['true', '1'].includes(prop(shape, 'normalEastAsianFlow'));
    const paragraphs = children(contents, 'p').filter(node => namespace(node, word));
    const editable = Boolean(initial && contents && !preset)
        && childOoxmlElements(contents).every(item => paragraphs.includes(item))
        && paragraphs.every(paragraph => childOoxmlElements(paragraph).every(item => namespace(item, word)
            && (item.name.localName === 'pPr' || item.name.localName === 'r' && childOoxmlElements(item).every(child =>
                namespace(child, word) && ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen','ruby'].includes(child.name.localName)))));
    const simple = Boolean(initial && contents)
        && childOoxmlElements(contents).every(item => paragraphs.includes(item))
        && paragraphs.every(paragraph => childOoxmlElements(paragraph).every(run => namespace(run, word)
            && run.name.localName === 'r' && childOoxmlElements(run).every(child => namespace(child, word) && ['t','tab','br','cr'].includes(child.name.localName))));
    // A box owns its own list counters, including when its overflow is
    // displayed in later frames. Never advance the outer document's lists.
    const storyLists = {numbering, listCounters:new Map()};
    const readParagraph = p => {
        const parsed = wordStoryParagraph(p,false,readPicture,Boolean(preset));
        const {numberingId,numberingLevel=0} = parsed.paragraphFormat ?? {};
        if (numbering && numberingId && numberingId !== '0') {
            const marker = nextListMarker(storyLists,numberingId,numberingLevel);
            if (marker) return {...parsed,numberingId,numberingLevel,listMarker:marker};
        }
        return parsed;
    };
    return {
        ...(story !== undefined ? {story, sequence} : {}),
        ...(linked && (initial || story===undefined || !sequence)
            || initial && story===undefined && prop(initial,'id')!==undefined ? {invalidLink:true} : {}),
        ...(editable && wordShapeTextNode(shape) ? { shapeLabel:true } : {}),
        paragraphs: paragraphs.map(readParagraph),
        simple: simple || Boolean(wordArtTextNode(shape)), editable, continuation: Boolean(linked),
        ...(preset ? { wordArtPreset: preset } : {}),
        direction: rotatedLegacy ? 'eaVert' : direction ?? 'horz',
        edge: prop(body, 'anchor') ?? 't',
        insets: wordShapeInsets(body),
        wrap: prop(body, 'wrap') !== 'none',
        fill: paint(surface, theme),
        border: paint(line, theme),
        lineWidth: Math.max(0, point(prop(line, 'w'), 0.75)),
        geometry: prop(pick(surface, drawing, 'prstGeom'), 'prst') ?? 'rect',
    };
}

export function shapeCaption(story, inherit) {
    const paragraph = story?.shapeLabel && story.paragraphs[0];
    const run = paragraph?.runs?.[0];
    if (!run) return;
    const direct = paragraph.paragraphFormat;
    const defaults = inherit(direct?.styleId);
    const paragraphFormat = mergeParagraphFormats(defaults.paragraph, direct);
    return {
        ...run, fontSize:run.fontSize ?? defaults.run.fontSize,
        fontFamily:run.fontFamily ?? defaults.run.fontFamily,
        eastAsiaFont:run.eastAsiaFont ?? defaults.run.eastAsiaFont ?? run.fontFamily,
        bold:run.bold ?? defaults.run.bold, italic:run.italic ?? defaults.run.italic,
        paragraphFormat, insets:story.insets, wrap:story.wrap,
    };
}
