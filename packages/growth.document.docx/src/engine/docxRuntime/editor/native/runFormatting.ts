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
import { optionalField, isList, object as parseFields } from '@mokrew/contracts/field-values';
import type { WordRunPatch, WordDirectRunPatch } from '../../wordCommandInputs.js';
import type { WordAstContext } from '../../wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { glyphDefaults } from '@mokrew/document/drawing/glyph-defaults';
import {wordLigatures} from '@mokrew/docx-shared/open-type';
import { OOXML_NAMESPACE, childOoxmlElements, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import {nextDocumentIdentifierBytes} from './wordIdentifiers.js';
import { patchWordShading } from './wordDocumentEditor.part06.js';
import { splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { cloneOoxmlNode, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { nextNumericId, usedWordRevisionIds, validatedRevisionMetadata } from './wordDocumentEditor.part05.js';
import { directWordChild, ensureIgnorableNamespace, ensureWordChild, isWord, normalizeColor, patchToggleChild, patchValChild,
    removeNode, wordAttribute, wordName, wordElement } from './wordDocumentEditor.part09.js';

const underlineStyles = new Set(['none', 'single', 'words', 'double', 'thick', 'dotted', 'dottedHeavy', 'dash', 'dashedHeavy',
    'dashLong', 'dashLongHeavy', 'dotDash', 'dashDotHeavy', 'dotDotDash', 'dashDotDotHeavy', 'wave', 'wavyHeavy', 'wavyDouble']);
const highlightNames = new Set(['none', 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue',
    'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray']);
const verticalPositions = new Set(['baseline', 'superscript', 'subscript']);
const toggles = new Map([['bold', ['b', 'bCs']], ['italic', ['i', 'iCs']], ['strike', ['strike']], ['doubleStrike', ['dstrike']], ['hidden', ['vanish']], ['complexBold',['bCs']], ['complexItalic',['iCs']], ['snapToGrid',['snapToGrid']]] as const);
const toggleNames = new Set<string>(toggles.keys());
const tokens = new Map([['ligatures',new Set(wordLigatures.map(item=>item.value))],['underlineStyle', underlineStyles], ['highlightName', highlightNames], ['verticalAlign', verticalPositions], ['capitalization',new Set(['none','uppercase','small-caps'])]]);
const pointRanges = new Map<string, [number, number]>([['fontSize', [1, 1638]], ['complexScriptFontSize',[1,1638]], ['kerning',[0,400]], ['characterSpacing', [-1584, 1584]], ['position', [-1584, 1584]], ['scaling', [1,600]]]);
const eastAsianBrackets = new Set(['none', 'round', 'square', 'angle', 'curly']);
const eastAsianToggles: Record<string,string> = { combine: 'combine', vertical: 'vert', verticalCompress: 'vertCompress' };
const themeColors = /^(?:dark[12]|light[12]|accent[1-6]|hyperlink|followedHyperlink)$/u;
const word14 = OOXML_NAMESPACE.word2010;
const effectOrder = ['glow', 'shadow', 'reflection', 'textOutline', 'textFill', 'scene3d', 'props3d',
    'ligatures', 'numForm', 'numSpacing', 'stylisticSets', 'cntxtAlts'];

type GlyphPaint = { color:string; angle?:number; endColor?:string; transparency?:number; width?:number };
type GlyphEffect = WordRunPatch['glyphShadow'] | WordRunPatch['glyphFill'] | WordRunPatch['glyphOutline'];

export function validateWordRunFormat(format: WordRunPatch | undefined, allowCharacterStyle = false): asserts format is WordDirectRunPatch {
    if (!format || typeof format !== 'object' || isList(format) || !Object.keys(format).length) {
        throw new TypeError('DOCX character format must specify at least one property');
    }
    const validColor = (value: unknown) => typeof value === 'string' && /^#?[\da-f]{6}$/iu.test(value);
    const fraction = (n: number) => Number.isFinite(n) && n>=0 && n<=1;
    const distance = (n: number) => Number.isFinite(n) && n>=0 && n<=1584;
    const angle = (n: number) => Number.isFinite(n) && n>=0 && Math.round(n*60000)<21600000;
    for (const [key, value] of Object.entries(format)) {
        if (allowCharacterStyle && key === 'styleId' && (value === null ||
            typeof value === 'string' && value.trim() && value.length <= 255)) continue;
        if (key === 'clear' && value === true) continue;
        if (toggleNames.has(key) && typeof value === 'boolean') continue;
        if (typeof value === 'string' && tokens.get(key)?.has(value)) continue;
        const bounds = pointRanges.get(key);
        if (bounds && typeof value === 'number' && Number.isFinite(value) && value >= bounds[0] && value <= bounds[1]) continue;
        if (key === 'underlineColor' && (value === 'auto' || validColor(value))) continue;
        if (key === 'fitWidth' && (value === null || typeof value === 'number' && Number.isFinite(value) && value > 0 && value <= 1584)) continue;
        if (key === 'emphasis' && typeof value === 'string' && ['none','dot','comma','circle','underDot'].includes(value)) continue;
        if ((key === 'latinFontTheme' && format.asciiFont === undefined ||
             key === 'eastAsiaFontTheme' && format.eastAsiaFont === undefined) &&
             (value === 'major' || value === 'minor')) continue;
        if (['fontFamily','asciiFont','complexScriptFont','eastAsiaFont'].includes(key) && typeof value === 'string' && value.trim() && value.length <= 255) continue;
        if (key === 'eastAsianLayout' && validEastAsianLayout(value)) continue;
        if (key === 'language' && typeof value === 'string' && value.length <= 63 && validLanguage(value)) continue;
        if (key === 'color' && (value === null || value === 'auto' || validColor(value))) continue;
        if (key === 'themeColor' && (value === null || typeof value === 'string' && themeColors.test(value) && validColor(format.color))) continue;
        if ((key === 'themeTint' || key === 'themeShade') && typeof value === 'string' && /^[0-9a-f]{2}$/iu.test(value) &&
            format.themeColor && validColor(format.color) && !(format.themeTint && format.themeShade)) continue;
        const border = format.border;
        if (key === 'border' && (border === null || border && ['single','double','dashed','dotted','thick'].includes(border.style)
            && typeof border.width === 'number' && Number.isInteger(border.width * 8) && border.width >= .25 && border.width <= 12
            && typeof border.space === 'number' && Number.isInteger(border.space) && border.space >= 0 && border.space <= 31
            && (border.color === undefined || validColor(border.color))
            && Object.keys(border).every(k => ['style', 'width', 'space', 'color'].includes(k)))) continue;
        const shading = format.shading;
        if (key === 'shading' && (shading === null || shading?.pattern === 'nil' && Object.keys(shading).length === 1
            || shading?.pattern && ['clear','pct25','pct50'].includes(shading.pattern) && validColor(shading.fill)
            && (shading.color === undefined || validColor(shading.color)) && Object.keys(shading).every(k => ['pattern', 'fill', 'color'].includes(k)))) continue;
        if (['glyphShadow','glyphGlow','glyphReflection','glyphDepth'].includes(key) && typeof value==='boolean') continue;
        if (key==='glyphShadow' || key==='glyphGlow' || key==='glyphReflection') {
            const effect = format[key];
            if (effect && typeof effect==='object' && fraction(effect.alpha)
                && Object.keys(effect).every(field => Object.hasOwn(glyphDefaults[key],field))) {
                if (key==='glyphShadow' && 'blur' in effect && validColor(effect.color) && angle(effect.direction) && distance(effect.distance) && distance(effect.blur)) continue;
                if (key==='glyphGlow' && 'radius' in effect && validColor(effect.color) && distance(effect.radius)) continue;
                if (key==='glyphReflection' && 'extent' in effect && distance(effect.distance) && fraction(effect.extent)) continue;
            }
        }
        if (key==='glyphFill' || key==='glyphOutline') {
            if (value === null || value === 'none' || key === 'glyphFill' && validColor(value)) continue;
            const paint: GlyphPaint|string|null|undefined = format[key];
            if (paint && typeof paint==='object' && validColor(paint.color)
                && (paint.angle===undefined || paint.endColor && angle(paint.angle))
                && (paint.endColor===undefined || validColor(paint.endColor))
                && (paint.transparency===undefined || Number.isFinite(paint.transparency) && paint.transparency>=0 && paint.transparency<=100)
                && (key==='glyphFill' || typeof paint.width==='number' && Number.isFinite(paint.width) && paint.width >= 0 && paint.width <= 1584)) continue;
        }
        throw new TypeError(`Invalid DOCX character format property: ${key}`);
    }
}

function validEastAsianLayout(input: WordRunPatch[keyof WordRunPatch]) {
    const value = parseFields(input);
    const properties = Object.keys(value);
    return properties.length > 0 && properties.every(property => {
        const setting = value[property];
        return Object.hasOwn(eastAsianToggles, property) && typeof setting === 'boolean'
            || property === 'combineBrackets' && typeof setting==='string' && eastAsianBrackets.has(setting)
            || property === 'id' && Number.isSafeInteger(setting);
    });
}

function validLanguage(value: string) {
    try { return Intl.getCanonicalLocales(value).length === 1; }
    catch { return false; }
}

// Direct run properties are singletons. Retaining a second declaration after
// changing the first lets different consumers pick different effective values.
// Inspect just the affected run, leaving opaque extension elements untouched.
function unambiguousRunProperties(context: WordAstContext, run: OoxmlXmlElement, paragraphId: string | undefined, offset: number) {
    const properties = childOoxmlElements(run).filter(node => isWord(node, 'rPr'));
    const fail = (suffix: string) => {
        const path = `${context.partPath}/${paragraphId}/run[offset=${offset}]/w:rPr${suffix}`;
        throw new Error(`Duplicate DOCX run property at ${path}`);
    };
    if (properties.length > 1) fail('');
    const direct = properties[0];
    if (!direct) return;
    const seen = new Set<string>();
    for (const { name } of childOoxmlElements(direct)) {
        const { namespaceUri, localName } = name;
        const prefix = namespaceUri === context.wordNamespace ? 'w'
          : namespaceUri === word14 && effectOrder.includes(localName) ? 'w14' : undefined;
        if (!prefix) continue;
        const key = prefix + ':' + localName;
        if (seen.has(key)) fail('/' + key);
        seen.add(key);
    }
    return direct;
}

export function formatWordRunRange(context: WordAstContext, paragraph: OoxmlXmlElement | undefined, command: {
    startOffset:number; endOffset:number; format?:WordRunPatch; paragraphId?:string; revisionAuthor?:string; revisionDate?:string;
}, trackChanges: boolean) {
    const { startOffset, endOffset } = command;
    const fitId = (command.format?.fitWidth ?? 0)>0 ? String(nextDocumentIdentifierBytes(4).readUInt32BE()) : undefined;
    validateWordRunFormat(command.format, true);
    const format = command.format;
    // §17.3.2.10 links runs in one two-line span by w:id, including
    // fragments separated by a change of font, weight, or language.
    const combineId = format.eastAsianLayout?.combine === true && format.eastAsianLayout.id === undefined
        ? String(nextDocumentIdentifierBytes(4).readUInt32BE()) : undefined;
    if (!paragraph || !Number.isSafeInteger(startOffset) || !Number.isSafeInteger(endOffset) || startOffset < 0
        || endOffset <= startOffset || endOffset > wordVisibleTextLength(paragraph)) {
        throw new RangeError('DOCX character format range is outside the paragraph');
    }
    const revisionIds = trackChanges ? usedWordRevisionIds(context) : undefined;
    let cursor = 0;
    let changed = false;
    function formatChildren(parent: OoxmlXmlElement) {
        parent.children = parent.children.flatMap(child => {
            const length = wordVisibleTextLength(child);
            if (child.kind !== 'element' || !length || cursor >= endOffset || cursor + length <= startOffset) {
                cursor += length;
                return [child];
            }
            if (!isWord(child, 'r')) {
                if (isWord(child, 'hyperlink') || isWord(child, 'smartTag') || isWord(child, 'customXml')) formatChildren(child);
                else cursor += length;
                return [child];
            }
            const from = Math.max(0, startOffset - cursor);
            const to = Math.min(length, endOffset - cursor);
            cursor += length;
            const direct = unambiguousRunProperties(context, child, command.paragraphId, cursor - length);
            const updated = direct ? cloneOoxmlNode(direct) : wordElement(context, 'rPr');
            if (directWordChild(updated, 'rPrChange')) throw new Error('Resolve the existing DOCX format revision before editing this text');
            patchRunProperties(context, updated, format);
            if (format.styleId !== undefined) {
                if (format.styleId !== null) ensureWordChild(context, updated, 'rStyle', 0);
                patchValChild(context, updated, 'rStyle', format.styleId);
            }
            if(combineId)setOoxmlAttribute(ensureWordChild(context,updated,'eastAsianLayout'),wordName(context,'id'),combineId);
            if(fitId)setOoxmlAttribute(ensureWordChild(context,updated,'fitText'),wordName(context,'id'),fitId);
            if (JSON.stringify(direct?.children ?? []) === JSON.stringify(updated.children)) return [child];
            const { before, after: tail } = splitWordNodeAtOffset(context, child, from);
            if (tail?.kind !== 'element') throw new Error('Missing DOCX run after leading text');
            const { before: selected, after } = splitWordNodeAtOffset(context, tail, to - from);
            if (selected?.kind !== 'element') throw new Error('Missing selected DOCX run');
            const old = directWordChild(selected, 'rPr');
            if (old) removeNode(selected, old);
            if (revisionIds) {
                const { author, date } = validatedRevisionMetadata({ ...optionalField('author', command.revisionAuthor), ...optionalField('date', command.revisionDate) });
                const id = nextNumericId(revisionIds, 0);
                revisionIds.add(id);
                updated.children.push(wordElement(context, 'rPrChange', [wordAttribute(context, 'id', id),
                    wordAttribute(context, 'author', author), wordAttribute(context, 'date', date)], [old ?? wordElement(context, 'rPr')]));
            }
            if (updated.attributes.length || updated.children.length) selected.children.unshift(updated);
            changed = true;
            return [before, selected, after].filter(node => node !== undefined);
        });
    }
    formatChildren(paragraph);
    return changed;
}

type RunContext = Pick<WordAstContext, 'root'|'wordNamespace'|'wordPrefix'>;

export function patchRunProperties(context: RunContext, properties: OoxmlXmlElement, format: WordDirectRunPatch) {
    if (format.clear) {
        const word = context.wordNamespace;
        properties.children = properties.children.filter(node => node.kind !== 'element'
            || node.name.namespaceUri !== word && node.name.namespaceUri !== word14
            || ['rStyle', 'lang', 'rtl', 'cs', 'noProof', 'specVanish', 'oMath'].some(name => isWord(node, name)));
    }
    for (const [key, names] of toggles) for (const name of names) patchToggleChild(context, properties, name, format[key]);
    if (format.capitalization !== undefined) {
        patchToggleChild(context,properties,'caps',format.capitalization === 'uppercase');
        patchToggleChild(context,properties,'smallCaps',format.capitalization === 'small-caps');
    }
    if (format.ligatures !== undefined) patchGlyphEffect(context,properties,'ligatures',format.ligatures);
    if (format.kerning !== undefined) patchValChild(context,properties,'kern',String(Math.round(format.kerning*2)));
    if (format.doubleStrike && directWordChild(properties,'strike')) patchToggleChild(context, properties, 'strike', false);
    if (format.strike !== undefined && !format.doubleStrike && directWordChild(properties, 'dstrike')) patchToggleChild(context, properties, 'dstrike', false);
    if (format.fontFamily !== undefined) {
        const fonts = ensureWordChild(context, properties, 'rFonts', directWordChild(properties, 'rStyle') ? 1 : 0);
        for (const theme of ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'csTheme', 'cstheme']) {
            setOoxmlAttribute(fonts, wordName(context, theme), undefined);
        }
        for (const name of ['ascii', 'hAnsi', 'eastAsia', 'cs']) setOoxmlAttribute(fonts, wordName(context, name), format.fontFamily.trim());
    }
    for (const [key, slots] of [['asciiFont',['ascii','hAnsi']], ['eastAsiaFont',['eastAsia']], ['complexScriptFont',['cs']]] as const) {
        if (format[key] === undefined) continue;
        const fonts = ensureWordChild(context, properties, 'rFonts', directWordChild(properties, 'rStyle') ? 1 : 0);
        for (const slot of slots) {
            setOoxmlAttribute(fonts, wordName(context, slot + 'Theme'), undefined);
            if (slot === 'cs') setOoxmlAttribute(fonts, wordName(context, 'cstheme'), undefined);
            setOoxmlAttribute(fonts, wordName(context, slot), format[key].trim());
        }
    }
    // A theme choice targets a script. Leave explicit faces in the other slots alone.
    for (const [key, slots] of [['latinFontTheme',['ascii','hAnsi']], ['eastAsiaFontTheme',['eastAsia']]] as const) {
        if (format[key] === undefined) continue;
        const fonts = ensureWordChild(context, properties, 'rFonts', directWordChild(properties, 'rStyle') ? 1 : 0);
        for (const slot of slots) {
            const suffix = slot === 'ascii' ? 'Ascii' : slot === 'hAnsi' ? 'HAnsi' : 'EastAsia';
            setOoxmlAttribute(fonts, wordName(context, slot), undefined);
            setOoxmlAttribute(fonts, wordName(context, slot + 'Theme'), format[key] + suffix);
        }
    }
    if (format.position !== undefined) patchValChild(context, properties, 'position', String(Math.round(format.position*2)));
    if (format.fitWidth !== undefined) {
        patchValChild(context, properties, 'fitText', format.fitWidth === null ? null : String(Math.round(format.fitWidth * 20)));
        const fit = directWordChild(properties,'fitText');
        if (fit) setOoxmlAttribute(fit,wordName(context,'id'),undefined);
    }
    if (format.scaling !== undefined) patchValChild(context, properties, 'w', String(Math.round(format.scaling)));
    patchValChild(context, properties, 'em', format.emphasis);
    if (format.fontSize !== undefined) {
        const halfPoints = String(Math.round(format.fontSize * 2));
        for (const name of ['sz', 'szCs']) patchValChild(context, properties, name, halfPoints);
    }
    if (format.complexScriptFontSize !== undefined)
        patchValChild(context,properties,'szCs',String(Math.round(format.complexScriptFontSize*2)));
    patchValChild(context, properties, 'u', format.underlineStyle);
    if (format.underlineColor !== undefined) {
        const line = ensureWordChild(context, properties, 'u');
        setOoxmlAttribute(line, wordName(context, 'color'), format.underlineColor === 'auto' ? 'auto' : normalizeColor(format.underlineColor));
        for (const name of ['themeColor','themeShade','themeTint']) setOoxmlAttribute(line, wordName(context, name), undefined);
    }
    patchValChild(context, properties, 'vertAlign', format.verticalAlign);
    patchValChild(context, properties, 'highlight', format.highlightName);
    if (format.border !== undefined) {
        const existing = directWordChild(properties, 'bdr');
        if (existing) removeNode(properties, existing);
        if (format.border) {
            const edge = ensureWordChild(context, properties, 'bdr');
            setOoxmlAttribute(edge, wordName(context,'val'), format.border.style);
            setOoxmlAttribute(edge, wordName(context,'sz'), String(Number(format.border.width) * 8));
            setOoxmlAttribute(edge, wordName(context,'space'), String(format.border.space));
            if (format.border.color !== undefined)
                setOoxmlAttribute(edge, wordName(context,'color'), normalizeColor(format.border.color));
        }
    }
    patchWordShading(context, properties, format.shading);
    if (format.characterSpacing !== undefined) patchValChild(context, properties, 'spacing', String(Math.round(format.characterSpacing * 20)));
    if (format.eastAsianLayout !== undefined) {
        const layout = ensureWordChild(context, properties, 'eastAsianLayout');
        for (const [property, value] of Object.entries(format.eastAsianLayout)) {
            const target = eastAsianToggles[property] ?? property;
            setOoxmlAttribute(layout, wordName(context, target), typeof value === 'boolean' ? value ? '1' : '0' : String(value));
        }
    }
    if (format.language !== undefined) {
        const locale = ensureWordChild(context, properties, 'lang');
        setOoxmlAttribute(locale, wordName(context, 'val'), Intl.getCanonicalLocales(format.language)[0]);
    }
    if (format.color !== undefined) {
        const direct = typeof format.color !== 'string' || format.color === 'auto' ? format.color : normalizeColor(format.color);
        patchValChild(context, properties, 'color', direct);
        const color = directWordChild(properties, 'color');
        if (color) {
            for (const attribute of ['themeTint', 'themeShade'] as const) setOoxmlAttribute(color, wordName(context, attribute), format[attribute]?.toUpperCase());
            setOoxmlAttribute(color, wordName(context, 'themeColor'), format.themeColor ?? undefined);
        }
    }
    patchGlyphEffect(context, properties, 'textFill', format.glyphFill === undefined && format.color !== undefined ? null : format.glyphFill);
    patchGlyphEffect(context, properties, 'textOutline', format.glyphOutline);
    for (const [key,name] of [['glyphShadow','shadow'],['glyphGlow','glow'],['glyphReflection','reflection'],['glyphDepth','props3d']] as const) {
        if (format[key] !== undefined) {
            const effect = format[key]===true && key!=='glyphDepth' ? glyphDefaults[key] : format[key];
            patchGlyphEffect(context,properties,name,effect||null);
        }
    }
}

function patchGlyphEffect(context: RunContext, properties: OoxmlXmlElement, name: string, effect: GlyphEffect) {
    if (effect === undefined) return;
    const existing = childOoxmlElements(properties).find(node => node.name.namespaceUri === word14 && node.name.localName === name);
    if (effect === null) {
        if (existing) removeNode(properties, existing);
        return;
    }
    ensureIgnorableNamespace(context.root, 'w14', word14);
    const w14 = (local: string) => ooxmlName('w14', local, word14);
    const make = (tag: string, attrs: Record<string, string|number|undefined>={}, children: OoxmlXmlElement[]=[]) => ooxmlElement(w14(tag),
        Object.entries(attrs).map(([key,value])=>({name:w14(key),value:String(value)})),children);
    const rgb = (color: string,transparency=0) => make('srgbClr',{val:normalizeColor(color)},
        transparency?[make('alpha',{val:Math.round((100-transparency)*1000)})]:[]);
    let child: OoxmlXmlElement;
    if (name==='ligatures' && typeof effect==='string') {
        if (existing) {
            setOoxmlAttribute(existing,w14('val'),effect);
            return;
        }
        child=make(name,{val:effect});
    } else if (name==='shadow' && typeof effect==='object' && 'blur' in effect) child=make(name,{blurRad:Math.round(effect.blur*12700),dist:Math.round(effect.distance*12700),
        dir:Math.round(effect.direction*60000),algn:'ctr'},[rgb(effect.color,100*(1-effect.alpha))]);
    else if (name==='glow' && typeof effect==='object' && 'radius' in effect) child=make(name,{rad:Math.round(effect.radius*12700)},[rgb(effect.color,100*(1-effect.alpha))]);
    else if (name==='reflection' && typeof effect==='object' && 'extent' in effect) child=make(name,{blurRad:6350,stA:Math.round(effect.alpha*100000),stPos:0,endA:0,
        endPos:Math.round(effect.extent*100000),dist:Math.round(effect.distance*12700),dir:5400000,sy:-100000,algn:'b'});
    else if (name==='props3d') child=make(name,{extrusionH:38100,prstMaterial:'plastic'},[make('bevelT',{w:12700,h:12700,prst:'circle'})]);
    else {
        if (typeof effect==='boolean' || typeof effect==='object' && !('color' in effect)) throw new TypeError('Invalid DOCX glyph paint');
        const paint: GlyphPaint = typeof effect==='object'?effect:{color:effect};
        const color=paint.color;
        const fill=color==='none'?make('noFill'):paint.endColor?make('gradFill',{},[
            make('gsLst',{},[make('gs',{pos:0},[rgb(color,paint.transparency)]),make('gs',{pos:100000},[rgb(paint.endColor,paint.transparency)])]),
            make('lin',{ang:Math.round((paint.angle??90)*60000),scaled:1}),
        ]):make('solidFill',{},[rgb(color,paint.transparency)]);
        child=make(name,name==='textOutline'&&paint.width!==undefined?{w:Math.round(paint.width*12700)}:{},[fill]);
    }
    if (existing) properties.children.splice(properties.children.indexOf(existing), 1, child);
    else {
        const following = properties.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === word14
            && effectOrder.indexOf(node.name.localName) > effectOrder.indexOf(name));
        properties.children.splice(following < 0 ? properties.children.length : following, 0, child);
    }
}
