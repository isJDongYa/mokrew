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
import type { ListContext, ParagraphProperties, RunProperties } from './model.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, findOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { nextListMarker, parseEastAsianLayout, parseRunProperties } from './word.part04.js';
import { mergeParagraphFormats, parseParagraphProperties } from './word.part03.js';
import { wordShapeTextNode, singleTextNode } from '../ast/shapeLabel.js';
import { wordArtPresets } from '@mokrew/docx-shared/word-art';
import { paint } from './wordDiagramDrawing.js';

const wsh = OOXML_NAMESPACE.wordprocessingShape;
const word = new Set<string>([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);
const drawing = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const namespace = (node: OoxmlXmlElement, families: ReadonlySet<string>) => node && families.has(node.name.namespaceUri);
const children = (node: OoxmlXmlElement | undefined, name?: string) => node ? childOoxmlElements(node, undefined, name) : [];
const pick = (node: OoxmlXmlElement | undefined, families: ReadonlySet<string>, name: string) => children(node, name).find(item => namespace(item, families));
const wsp = (node: OoxmlXmlElement, name: string) => childOoxmlElements(node, wsh, name)[0];
const prop = (node: OoxmlXmlElement | undefined, key: string) => getOoxmlAttribute(node, undefined, key);
const point = (value: string | undefined, fallback: number) => Number.isFinite(Number(value)) && value !== undefined ? Number(value) / 12_700 : fallback;
const unsignedShort = (value: string | undefined) => /^\d{1,5}$/u.test(value ?? '') && Number(value) <= 65_535 ? Number(value) : undefined;
const text = (node: OoxmlXmlElement) => node?.children?.filter(child => child.kind === 'text').map(child => child.value).join('') ?? '';

function wordArtEffects(properties: OoxmlXmlElement) {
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

function directBoxRun(properties: OoxmlXmlElement | undefined, wordArt: boolean) {
    const font = prop(pick(properties, word, 'sz'), 'val');
    const fonts = pick(properties, word, 'rFonts');
    const fontFamily = prop(fonts, 'ascii');
    const eastAsiaFont = prop(fonts, 'eastAsia');
    const color = prop(pick(properties, word, 'color'), 'val');
    const explicit = (kind: string) => {
        const flag = pick(properties, word, kind);
        return flag ? !['false', '0', 'off'].includes(prop(flag, 'val') ?? '') : undefined;
    };
    const layout=parseEastAsianLayout(pick(properties,word,'eastAsianLayout'));
    return { ...(wordArt && properties ? wordArtEffects(properties) : {}), ...(layout?{eastAsianLayout:layout}:{}), ...(font && Number(font) > 0 ? { fontSize: Number(font) / 2 } : {}),
        ...(fontFamily ? { fontFamily } : {}), ...(eastAsiaFont ? { eastAsiaFont } : {}),
        ...(/^[0-9a-f]{6}$/iu.test(color ?? '') ? { color: '#' + color } : {}),
        ...(pick(properties,word,'rtl') ? {rightToLeft:explicit('rtl')} : {}),
        bold: explicit('b'), italic: explicit('i') };
}

type PictureReader = (child: OoxmlXmlElement) => object | undefined;
type BoxStyles = {
    paragraph(id?: string): {paragraph: ParagraphProperties;run: RunProperties};
    run(properties: OoxmlXmlElement | undefined, defaults: RunProperties): RunProperties;
};
type BoxRun = (RunProperties | ReturnType<typeof directBoxRun>) & {
    text: string; image?:object; ruby?: {annotationRuns:BoxRun[];baseRuns:BoxRun[];language?:string;
        fontSize:number;baseFontSize:number;alignment?:string};
};
function wordStoryParagraph(paragraph: OoxmlXmlElement,insideRuby=false,readPicture?: PictureReader,wordArt=false,styles?: BoxStyles) {
    const nativeId = getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId');
    const style = pick(paragraph, word, 'pPr');
    const directParagraphFormat = parseParagraphProperties(style);
    const defaults = styles?.paragraph(directParagraphFormat.styleId);
    const paragraphFormat = defaults ? mergeParagraphFormats(defaults.paragraph, directParagraphFormat) : directParagraphFormat;
    const alignment = prop(pick(style, word, 'jc'), 'val');
    const runs: BoxRun[] = childOoxmlElements(paragraph, undefined, 'r').filter(item => namespace(item, word)).flatMap(run => {
        const properties = pick(run, word, 'rPr');
        const phonetic=!insideRuby&&pick(run,word,'ruby');
        const annotation=phonetic&&pick(phonetic,word,'rt'),base=phonetic&&pick(phonetic,word,'rubyBase');
        const settings=phonetic&&pick(phonetic,word,'rubyPr');
        const ruby=annotation&&base&&settings?{
            annotationRuns:wordStoryParagraph(annotation,true).runs, baseRuns:wordStoryParagraph(base,true).runs,
            language:prop(pick(settings,word,'lid'),'val'),fontSize:Number(prop(pick(settings,word,'hps'),'val'))/2||6,
            baseFontSize:Number(prop(pick(settings,word,'hpsBaseText'),'val'))/2||11,
            alignment:prop(pick(settings,word,'rubyAlign'),'val')}:undefined;
        const renderText = (child: OoxmlXmlElement) => {
            if (!namespace(child, word)) return '';
            if (child.name.localName === 't') return text(child);
            if (child===phonetic && ruby)return ruby.baseRuns.map(r=>r.text).join('');
            if (child.name.localName === 'tab') return '\t';
            if (['br', 'cr'].includes(child.name.localName)) return '\n';
            return '';
        };
        const format: RunProperties | ReturnType<typeof directBoxRun> = defaults && styles ? styles.run(properties, defaults.run) : directBoxRun(properties, wordArt);
        if (ruby) Object.assign(format, {ruby});
        const result: BoxRun[] = [];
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
    return { runs, ...(defaults && styles ? { directParagraphFormat,
            ...(!runs.length ? { paragraphMark: styles.run(pick(style,word,'rPr'),defaults.run) } : {}) } : {}),
        ...(Object.keys(paragraphFormat).length ? {paragraphFormat} : {}), ...(nativeId ? { nativeId } : {}), ...(alignment ? { alignment } : {}), text: runs.map(run => run.text).join('') };
}

export {wordArtPresets};

export function wordArtPreset(shape: OoxmlXmlElement | undefined) {
    const body = shape && wsp(shape, 'bodyPr');
    const preset = prop(pick(body, drawing, 'prstTxWarp'), 'prst');
    return (wordArtPresets as readonly (string | undefined)[]).includes(preset) ? preset : undefined;
}

export function wordArtTextNode(shape: OoxmlXmlElement) {
    return wordArtPreset(shape) ? singleTextNode(shape) : undefined;
}

export function wordShapeInsets(body: OoxmlXmlElement | undefined) {
    return {
        left: Math.max(0, point(prop(body, 'lIns'), 7.2)), right: Math.max(0, point(prop(body, 'rIns'), 7.2)),
        top: Math.max(0, point(prop(body, 'tIns'), 3.6)), bottom: Math.max(0, point(prop(body, 'bIns'), 3.6)),
    };
}

export function readWordTextBox(drawingElement: OoxmlXmlElement, theme: Record<string, string>, readPicture?: PictureReader, numbering?: ListContext['numbering'], styles?: BoxStyles) {
    if (!drawingElement) return;
    const shapes = drawingElement.name?.namespaceUri===wsh && drawingElement.name.localName==='wsp'
        ? [drawingElement] : findOoxmlElements(drawingElement, wsh, 'wsp');
    if (shapes.length !== 1) return;
    const shape = itemAt(shapes, 0);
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
    const rotatedLegacy = ['true', '1'].includes(prop(shape, 'normalEastAsianFlow') ?? '');
    const paragraphs = children(contents, 'p').filter(node => namespace(node, word));
    const editable = !!initial && !!contents && !preset
        && childOoxmlElements(contents).every(item => paragraphs.includes(item))
        && paragraphs.every(paragraph => childOoxmlElements(paragraph).every(item => namespace(item, word)
            && (item.name.localName === 'pPr' || item.name.localName === 'r' && childOoxmlElements(item).every(child =>
                namespace(child, word) && ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen','ruby'].includes(child.name.localName)))));
    const simple = !!initial && !!contents
        && childOoxmlElements(contents).every(item => paragraphs.includes(item))
        && paragraphs.every(paragraph => childOoxmlElements(paragraph).every(run => namespace(run, word)
            && run.name.localName === 'r' && childOoxmlElements(run).every(child => namespace(child, word) && ['t','tab','br','cr'].includes(child.name.localName))));
    // A box owns its own list counters, including when its overflow is
    // displayed in later frames. Never advance the outer document's lists.
    const storyLists: ListContext | undefined = numbering && {numbering, listCounters:new Map<string, (number | undefined)[]>()};
    // Only an independent horizontal text box uses this paragraph layout.
    // Linked stories, rotated text and shape captions have their own flows.
    const independent = initial && !linked && prop(initial,'id') === undefined && !preset && !rotatedLegacy
        && (direction ?? 'horz') === 'horz' && ['1','true'].includes(prop(wsp(shape,'cNvSpPr'),'txBox') ?? '');
    const readParagraph = (p: OoxmlXmlElement) => {
        const parsed = wordStoryParagraph(p,false,readPicture,Boolean(preset),independent ? styles : undefined);
        const {numberingId,numberingLevel=0} = parsed.paragraphFormat ?? {};
        if (storyLists && numberingId && numberingId !== '0') {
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

export function shapeCaption(story: ReturnType<typeof readWordTextBox>, inherit: BoxStyles['paragraph']) {
    const paragraph = story?.shapeLabel ? story.paragraphs[0] : undefined;
    const run = paragraph?.runs?.[0];
    if (!run || !story || !paragraph) return;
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
