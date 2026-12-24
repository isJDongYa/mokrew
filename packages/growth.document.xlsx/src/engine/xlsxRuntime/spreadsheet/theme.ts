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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxPackageInspection } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
    setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';

type ColorTransform = {kind:string;value?:number};
type ThemeColor = {kind:string;rgb:string;sourceRgb?:string;transforms?:readonly ColorTransform[];value?:string;unresolved?:boolean};
export type Theme = ReturnType<typeof parseXlsxThemeModel>;
type ThemeEdit = {kind?:string;name?:string;themeName?:string;effect?:string;
    colors?:Readonly<Record<string,string>>;fonts?:{name:string;major:string;minor:string;eastAsian:string}};
const COLOR_ROLES = Object.freeze([
    'dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4',
    'accent5', 'accent6', 'hlink', 'folHlink',
] as const);
const THEME_INDEX_ROLES = Object.freeze([
    'lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4',
    'accent5', 'accent6', 'hlink', 'folHlink',
] as const);
// CT_Percentage permits modifiers beyond 100% (e.g. a gradient's lumMod).
// Clamp each result in colour space, not the incoming multiplier.
const PERCENTAGE=[-2147483648,2147483647] as const;
const COLOR_TRANSFORM_RANGES: Readonly<Record<string, readonly [number, number]>> = Object.freeze({
    alpha: [0, 100_000], alphaMod: [0, 2147483647], alphaOff: [-100_000, 100_000],
    blue: PERCENTAGE, blueMod: PERCENTAGE, blueOff: PERCENTAGE,
    green: PERCENTAGE, greenMod: PERCENTAGE, greenOff: PERCENTAGE,
    hue: [0, 21_600_000], hueMod: [0, 2147483647], hueOff: [-2147483648, 2147483647],
    lum: PERCENTAGE, lumMod: PERCENTAGE, lumOff: PERCENTAGE,
    red: PERCENTAGE, redMod: PERCENTAGE, redOff: PERCENTAGE,
    sat: PERCENTAGE, satMod: PERCENTAGE, satOff: PERCENTAGE,
    shade: [0, 100_000], tint: [0, 100_000],
});
const VALUELESS_COLOR_TRANSFORMS = new Set(['comp', 'gamma', 'gray', 'inv', 'invGamma']);

export function parseXlsxThemeModel(entries: OoxmlArchiveEntries) {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.theme;
    if (!partPath)
        return undefined;
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.drawingml || root.name.localName !== 'theme')
        throw new Error(`XLSX theme root is invalid: ${partPath}`);
    const namespaceUri = inspection.profile.drawingml;
    const themeElements = requiredSingleChild(root, namespaceUri, 'themeElements', 'theme');
    const colorScheme = optionalSingleChild(themeElements, namespaceUri, 'clrScheme', 'themeElements');
    const fontScheme = optionalSingleChild(themeElements, namespaceUri, 'fontScheme', 'themeElements');
    const formatScheme = optionalSingleChild(themeElements, namespaceUri, 'fmtScheme', 'themeElements');
    const colors: Record<string, ThemeColor> = colorScheme ? {} : { ...DEFAULT_THEME_COLORS };
    if (colorScheme) {
        for (const role of COLOR_ROLES) {
            const element = requiredSingleChild(colorScheme, namespaceUri, role, 'theme color scheme');
            colors[role] = parseThemeColor(element, namespaceUri, role);
        }
    }
    return Object.freeze({
        partPath,
        name: getOoxmlAttribute(root, undefined, 'name') ?? '',
        colorSchemeName: getOoxmlAttribute(colorScheme, undefined, 'name') ?? '',
        colors: Object.freeze(colors),
        fonts: Object.freeze({
            major: fontScheme ? parseThemeFontCollection(requiredSingleChild(fontScheme, namespaceUri, 'majorFont', 'theme font scheme'), namespaceUri) : DEFAULT_THEME_FONTS.major,
            minor: fontScheme ? parseThemeFontCollection(requiredSingleChild(fontScheme, namespaceUri, 'minorFont', 'theme font scheme'), namespaceUri) : DEFAULT_THEME_FONTS.minor,
        }),
        fontSchemeName: getOoxmlAttribute(fontScheme, undefined, 'name') ?? '',
        formatScheme: Object.freeze({
            name: getOoxmlAttribute(formatScheme, undefined, 'name') ?? '',
            fillStyleCount: childCount(formatScheme, namespaceUri, 'fillStyleLst'),
            lineStyleCount: childCount(formatScheme, namespaceUri, 'lnStyleLst'),
            effectStyleCount: childCount(formatScheme, namespaceUri, 'effectStyleLst'),
            backgroundFillStyleCount: childCount(formatScheme, namespaceUri, 'bgFillStyleLst'),
        }),
    });
}

type Palette = {colors:Readonly<Record<string,{rgb:string;kind?:string}>>};
export function resolveXlsxThemeColor(theme: Palette|undefined, index: number, tint = 0) {
    if (!Number.isSafeInteger(index) || index < 0 || index >= THEME_INDEX_ROLES.length)
        throw new RangeError(`XLSX theme color index is outside 0:${THEME_INDEX_ROLES.length - 1}: ${index}`);
    if (!Number.isFinite(tint) || tint < -1 || tint > 1)
        throw new RangeError(`XLSX color tint is outside -1:1: ${tint}`);
    const role = itemAt(THEME_INDEX_ROLES, index);
    const color = (theme?.colors ?? DEFAULT_THEME_COLORS)[role];
    if (!color)
        return Object.freeze({ role, rgb: applyTint('FF000000', tint), unresolved: true });
    return Object.freeze({ ...color, role, rgb: applyTint(color.rgb, tint), ...(tint ? { tint } : {}) });
}

export function xlsxThemePalette(theme: Palette|undefined) {
    return THEME_INDEX_ROLES.map((role,index)=>{
        const rgb=resolveXlsxThemeColor(theme,index).rgb;
        const shades=index===0?[-.05,-.15,-.25,-.35,-.5]:index===1?[.5,.35,.25,.15,.05]:
            index===2?[-.1,-.25,-.5,-.75,-.9]:[.8,.6,.4,-.25,-.5];
        return {role,index,color:'#'+rgb.slice(-6),
            variants:shades.map(tint=>({tint,color:'#'+applyTint(rgb,tint).slice(-6)}))};
    });
}

export function applyXlsxThemeColors(entries: Map<string, Uint8Array>, command: ThemeEdit) {
    if (command.name !== undefined && (typeof command.name !== 'string' || !command.name.trim() || command.name.length > 64)) {
        throw new TypeError('Enter a workbook color scheme name of 1 to 64 characters');
    }
    const colors = command.colors;
    if (colors !== undefined && (!colors || typeof colors !== 'object' || isList(colors))) {
        throw new TypeError('Workbook theme colors must be keyed by DrawingML color slot');
    }
    const updates = Object.entries(colors ?? {}).map(([role, color]) => {
        if (!COLOR_ROLES.some(slot => slot === role) || typeof color !== 'string' || !/^#?[0-9a-f]{6}$/iu.test(color)) {
            throw new TypeError(`Invalid workbook theme color: ${role}`);
        }
        return [role, color.slice(-6).toUpperCase()] as const;
    });
    if (!updates.length && command.name === undefined && !command.fonts && !command.effect) return;
    const inspection = inspectXlsxPackage(entries);
    const ns = inspection.profile.drawingml;
    const partPath = inspection.parts.theme ?? createThemePart(entries, inspection);
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find(node => node.kind === 'element');
    if (root?.name.namespaceUri !== ns || root.name.localName !== 'theme') throw new Error('The workbook theme has no DrawingML root');
    const elements = requiredSingleChild(root, ns, 'themeElements', 'theme');
    const scheme = requiredSingleChild(elements, ns, 'clrScheme', 'themeElements');
    const current = parseXlsxThemeModel(entries);
    if (!current) throw new Error('XLSX edit requires a theme part');
    let changed = false;
    for (const [role, rgb] of updates) {
        if (current.colors[role]?.rgb === `FF${rgb}`) continue;
        const slot = requiredSingleChild(scheme, ns, role, 'theme color scheme');
        const existing = itemAt(childOoxmlElements(slot, ns), 0);
        const replacement = ooxmlElement(ooxmlName(slot.name.prefix, 'srgbClr', ns), [
            { name: ooxmlName('', 'val', ''), value: rgb },
        ]);
        slot.children.splice(slot.children.indexOf(existing), 1, replacement);
        changed = true;
    }
    if (command.name !== undefined && command.name.trim() !== current.colorSchemeName) {
        setOoxmlAttribute(scheme, ooxmlName('', 'name', ''), command.name.trim());
        changed = true;
    }
    const label = (value: string) => {
        if (typeof value !== 'string' || !value.trim() || value.length > 64 || /[\x00-\x1f]/u.test(value)) throw new TypeError('Invalid theme typeface or name');
        return value.trim();
    };
    const attr = (node: OoxmlXmlElement, name: string, value: string) => {
        if (getOoxmlAttribute(node, undefined, name) === value) return;
        setOoxmlAttribute(node, ooxmlName('', name, ''), value);
        changed = true;
    };
    if (command.themeName) attr(root, 'name', label(command.themeName));
    if (command.fonts) {
        const fonts = requiredSingleChild(elements, ns, 'fontScheme', 'themeElements');
        attr(fonts, 'name', label(command.fonts.name));
        for (const role of ['major', 'minor'] as const) {
            const font = requiredSingleChild(fonts, ns, role + 'Font', 'fontScheme');
            attr(requiredSingleChild(font, ns, 'latin', role), 'typeface', label(command.fonts[role]));
            const east = label(command.fonts.eastAsian);
            attr(requiredSingleChild(font, ns, 'ea', role), 'typeface', east);
            for (const script of childOoxmlElements(font, ns, 'font')) {
                if (getOoxmlAttribute(script, undefined, 'script') === 'Hans') attr(script, 'typeface', east);
            }
        }
    }
    if (command.effect) {
        const effect = command.effect;
        if (!['Plain','Soft','Deep'].includes(effect)) throw new TypeError('Invalid theme effect');
        const format = requiredSingleChild(elements, ns, 'fmtScheme', 'themeElements');
        attr(format, 'name', effect);
        const styles = requiredSingleChild(format, ns, 'effectStyleLst', 'fmtScheme');
        for (const style of childOoxmlElements(styles, ns, 'effectStyle')) {
            const list = optionalSingleChild(style, ns, 'effectLst', 'effectStyle');
            if (!list) continue;
            const node = (name: string, attrs: Record<string,string>, children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(style.name.prefix, name, ns),
                Object.entries(attrs).map(([k, value]) => ({ name: ooxmlName('', k, ''), value })), children);
            const old = optionalSingleChild(list, ns, 'outerShdw', 'effectLst');
            if (old) {list.children.splice(list.children.indexOf(old), 1); changed = true;}
            if (effect === 'Plain') continue;
            const deep = effect === 'Deep';
            const next = list.children.find(n => n.kind === 'element' && ['prstShdw','reflection','softEdge'].includes(n.name.localName));
            list.children.splice(next ? list.children.indexOf(next) : list.children.length, 0,
                node('outerShdw', {blurRad:deep?'93000':'48000',dist:deep?'48000':'19050',dir:'5400000',rotWithShape:'0'},
                    [node('srgbClr',{val:'000000'},[node('alpha',{val:deep?'40000':'18000'})])]));
            changed = true;
        }
    }
    if (changed) writeXlsxPartTree(entries, partPath, document);
}

function createThemePart(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection) {
    const workbook = inspection.parts.workbook;
    const directory = posix.dirname(workbook);
    const ns = inspection.profile.drawingml;
    let suffix = 1;
    let path: string;
    do path = posix.join(directory, 'theme', `theme${suffix++}.xml`); while (entries.has(path));
    const colors = COLOR_ROLES.map(role => `<a:${role}><a:srgbClr val="${DEFAULT_THEME_COLORS[role].rgb.slice(-6)}"/></a:${role}>`).join('');
    const fonts = (['major', 'minor'] as const).map(role => `<a:${role}Font><a:latin typeface="${DEFAULT_THEME_FONTS[role].latin}"/><a:ea typeface=""/><a:cs typeface=""/></a:${role}Font>`).join('');
    const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
    const lines = [6350, 12700, 19050].map(width => `<a:ln w="${width}">${fill}</a:ln>`).join('');
    const effects = '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3);
    writeXlsxTemplatePart(entries, path, `<a:theme xmlns:a="${ns}" name="Office"><a:themeElements>`
        + `<a:clrScheme name="Office">${colors}</a:clrScheme><a:fontScheme name="Office">${fonts}</a:fontScheme>`
        + `<a:fmtScheme name="Office"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${lines}</a:lnStyleLst>`
        + `<a:effectStyleLst>${effects}</a:effectStyleLst><a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`);
    updateOoxmlContentTypes(entries, { overrides: { [path]: 'application/vnd.openxmlformats-officedocument.theme+xml' } }, xlsxPartDrafts(entries));
    const sourceRelations = readXlsxPackageGraph(entries).relationshipSets.find(set => set.sourcePart === workbook)?.relationships ?? [];
    const ids = new Set(sourceRelations.map(item => item.id));
    let id = 'rTheme';
    for (let index = 1; ids.has(id); index += 1) id = `rTheme${index}`;
    updateOoxmlRelationships(entries, workbook, { upsert: [{ id, type: `${inspection.profile.documentRelationships}/theme`,
        target: posix.relative(directory, path), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    return path;
}

export function applyXlsxColorTint(argb: string, tint: number) {
    if (!/^[0-9A-F]{8}$/u.test(argb) || !Number.isFinite(tint) || tint < -1 || tint > 1)
        throw new TypeError('XLSX ARGB color or tint is invalid');
    return applyTint(argb, tint);
}

// DrawingML style matrix references carry their own placeholder colour. Keep
// matrix nodes local to the parser; the public AST contains only resolved data.
export function worksheetDrawingTheme(entries: OoxmlArchiveEntries, model: Theme) {
    if (!model) return;
    const root = readXlsxPartTree(entries, model.partPath).children.find(node=>node.kind==='element');
    if (!root) throw new Error('Invalid XLSX theme root');
    const ns = root.name.namespaceUri;
    const elements = requiredSingleChild(root, ns, 'themeElements', 'theme');
    const matrix = firstOoxmlElement(elements, ns, 'fmtScheme');
    return {model, ...(matrix && { matrix }),
        fontScheme:!!firstOoxmlElement(elements, ns, 'fontScheme')};
}

type DrawingColor = {kind:string;value?:string;unresolved?:string;rgb?:string;opacity?:number;
    transforms?:readonly {kind:string;value?:number}[]};
export function drawingThemeColor(parent: OoxmlXmlElement | undefined,theme: Palette|undefined,placeholder?:DrawingColor):DrawingColor|undefined {
    if (!parent) return;
    const ns=parent.name.namespaceUri;
    const color=childOoxmlElements(parent,ns).find(n=>
        ['srgbClr','sysClr','prstClr','schemeClr','hslClr','scrgbClr'].includes(n.name.localName));
    if(!color)return;
    const kind=color.name.localName;
    const value=getOoxmlAttribute(color,'','val');
    try{
        const transforms=parseThemeColorTransforms(color,ns,'shape');
        const aliases:Record<string,string>={bg1:'lt1',bg2:'lt2',tx1:'dk1',tx2:'dk2'};
        const role=value===undefined?undefined:aliases[value]??value;
        const base=kind==='schemeClr' ?
            role==='phClr'?placeholder?.rgb&&'FF'+placeholder.rgb.slice(1):role===undefined?undefined:theme?.colors[role]?.rgb :
            parseThemeColor(parent,ns,'shape').sourceRgb;
        if(!base)return {kind,...optionalField('value', value),transforms,unresolved:!theme&&kind==='schemeClr'?'theme':'color'};
        const rgb=applyThemeColorTransforms(base,transforms);
        // Keep alpha in its native 1/1000 percent units until rasterization.
        let opacity=role==='phClr'?placeholder?.opacity??100000:Number.parseInt(base.slice(0,2),16)/255*100000;
        for(const transform of transforms){
            if (transform.value===undefined)continue;
            if(transform.kind==='alpha')opacity=transform.value;
            if(transform.kind==='alphaMod')opacity*=transform.value/100000;
            if(transform.kind==='alphaOff')opacity+=transform.value;
            opacity=Math.max(0,Math.min(100000,opacity));
        }
        return {kind,...optionalField('value', value),rgb:'#'+rgb.slice(2),opacity:Math.round(opacity),transforms};
    }catch{
        return {kind,...optionalField('value', value),unresolved:'color'};
    }
}

function parseThemeColor(element: OoxmlXmlElement, namespaceUri: string, role: string) {
    const children = childOoxmlElements(element, namespaceUri);
    if (children.length !== 1)
        throw new Error(`XLSX theme color ${role} must contain exactly one color declaration`);
    const color = itemAt(children, 0);
    const value = getOoxmlAttribute(color, undefined, 'val');
    const transforms = parseThemeColorTransforms(color, namespaceUri, role);
    if (color.name.localName === 'srgbClr') {
        if (!value || !/^[0-9A-Fa-f]{6}$/u.test(value))
            throw new Error(`XLSX theme RGB color is invalid for ${role}: ${value ?? '<missing>'}`);
        return transformedThemeColor({ kind: 'rgb', sourceRgb: `FF${value.toUpperCase()}` }, transforms);
    }
    if (color.name.localName === 'scrgbClr' || color.name.localName === 'hslClr') {
        const channel = (key: string) => {
            const raw = getOoxmlAttribute(color, '', key);
            const result = raw?.endsWith('%') ? Number(raw.slice(0,-1))/100 : Number(raw)/100000;
            if (!Number.isFinite(result)) throw new Error('Invalid theme color channel '+key);
            return result;
        };
        const channels = color.name.localName==='scrgbClr' ?
            ['r','g','b'].map(k=>linearToSrgb(clampUnit(channel(k)))) :
            hslToRgb(angleToHue(channel('hue')*100000),clampUnit(channel('sat')),clampUnit(channel('lum')));
        return transformedThemeColor({kind:color.name.localName,sourceRgb:'FF'+channels.map(c=>hex(Math.round(c*255))).join('')},transforms);
    }
    if (color.name.localName === 'sysClr') {
        const lastColor = getOoxmlAttribute(color, undefined, 'lastClr');
        if (!value || !lastColor || !/^[0-9A-Fa-f]{6}$/u.test(lastColor))
            throw new Error(`XLSX theme system color is invalid for ${role}`);
        return transformedThemeColor({
            kind: 'system', value, lastColor: lastColor.toUpperCase(), sourceRgb: `FF${lastColor.toUpperCase()}`,
        }, transforms);
    }
    if (color.name.localName === 'prstClr') {
        if (!value)
            throw new Error(`XLSX theme preset color is missing for ${role}`);
        const rgb = PRESET_COLORS[value];
        if (!rgb)
            throw new Error(`Unsupported XLSX theme preset color for ${role}: ${value}`);
        return transformedThemeColor({ kind: 'preset', value, sourceRgb: rgb }, transforms);
    }
    throw new Error(`Unsupported XLSX theme color declaration for ${role}: ${color.name.localName}`);
}

function parseThemeColorTransforms(color: OoxmlXmlElement, namespaceUri: string, role: string) {
    const transforms: ColorTransform[] = [];
    for (const element of childOoxmlElements(color)) {
        if (element.name.namespaceUri !== namespaceUri)
            throw new Error(`Unsupported XLSX theme color transform namespace for ${role}: ${element.name.namespaceUri}`);
        const kind = element.name.localName;
        if (VALUELESS_COLOR_TRANSFORMS.has(kind)) {
            if (getOoxmlAttribute(element, undefined, 'val') !== undefined)
                throw new Error(`XLSX theme color transform ${kind} cannot have a value`);
            transforms.push(Object.freeze({ kind }));
            continue;
        }
        const range = COLOR_TRANSFORM_RANGES[kind];
        if (!range)
            throw new Error(`Unsupported XLSX theme color transform for ${role}: ${kind}`);
        const raw = getOoxmlAttribute(element, undefined, 'val');
        const percent = kind !== 'hue' && kind !== 'hueOff' && /^-?\d+(?:\.\d+)?%$/u.test(raw ?? '');
        if (raw === undefined || !percent && !/^-?\d+$/u.test(raw))
            throw new Error(`XLSX theme color transform ${kind} has an invalid value: ${raw ?? '<missing>'}`);
        const parsed = percent ? Number(raw.slice(0,-1)) * 1000 : Number(raw);
        if (!Number.isFinite(parsed) || parsed < range[0] || parsed > range[1])
            throw new RangeError(`XLSX theme color transform ${kind} is outside ${range[0]}:${range[1]}: ${raw}`);
        transforms.push(Object.freeze({ kind, value: parsed }));
    }
    return Object.freeze(transforms);
}

function transformedThemeColor(base: {kind:string;sourceRgb:string;value?:string;lastColor?:string;unresolved?:boolean}, transforms: readonly ColorTransform[]) {
    return Object.freeze({
        ...base,
        transforms,
        rgb: applyThemeColorTransforms(base.sourceRgb, transforms),
    });
}

function applyThemeColorTransforms(argb: string, transforms: readonly ColorTransform[]) {
    let alpha = Number.parseInt(argb.slice(0, 2), 16) / 255;
    let red = Number.parseInt(argb.slice(2, 4), 16) / 255;
    let green = Number.parseInt(argb.slice(4, 6), 16) / 255;
    let blue = Number.parseInt(argb.slice(6, 8), 16) / 255;
    for (const transform of transforms) {
        // Value-less transforms (invert, gamma, grayscale, etc.) do not consume a magnitude.
        const magnitude = transform.value ?? 0;
        const amount = magnitude / 100_000;
        switch (transform.kind) {
            case 'alpha': alpha = amount; break;
            case 'alphaMod': alpha *= amount; break;
            case 'alphaOff': alpha += amount; break;
            case 'red': red = amount; break;
            case 'redMod': red *= amount; break;
            case 'redOff': red += amount; break;
            case 'green': green = amount; break;
            case 'greenMod': green *= amount; break;
            case 'greenOff': green += amount; break;
            case 'blue': blue = amount; break;
            case 'blueMod': blue *= amount; break;
            case 'blueOff': blue += amount; break;
            case 'hue': [red, green, blue] = transformHsl(red, green, blue, ([, saturation, lightness]) => [angleToHue(magnitude), saturation, lightness]); break;
            case 'hueMod': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue * amount, saturation, lightness]); break;
            case 'hueOff': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue + angleToHue(magnitude), saturation, lightness]); break;
            case 'sat': [red, green, blue] = transformHsl(red, green, blue, ([hue, , lightness]) => [hue, amount, lightness]); break;
            case 'satMod': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue, saturation * amount, lightness]); break;
            case 'satOff': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue, saturation + amount, lightness]); break;
            case 'lum': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation]) => [hue, saturation, amount]); break;
            case 'lumMod': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue, saturation, lightness * amount]); break;
            case 'lumOff': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue, saturation, lightness + amount]); break;
            case 'shade': red *= amount; green *= amount; blue *= amount; break;
            case 'tint': red += (1 - red) * amount; green += (1 - green) * amount; blue += (1 - blue) * amount; break;
            case 'comp': [red, green, blue] = transformHsl(red, green, blue, ([hue, saturation, lightness]) => [hue + 0.5, saturation, lightness]); break;
            case 'inv': red = 1 - red; green = 1 - green; blue = 1 - blue; break;
            case 'gray': red = green = blue = red * 0.299 + green * 0.587 + blue * 0.114; break;
            case 'gamma': red = linearToSrgb(red); green = linearToSrgb(green); blue = linearToSrgb(blue); break;
            case 'invGamma': red = srgbToLinear(red); green = srgbToLinear(green); blue = srgbToLinear(blue); break;
            default: throw new Error(`Unsupported XLSX theme color transform: ${transform.kind}`);
        }
        alpha = clampUnit(alpha);
        red = clampUnit(red);
        green = clampUnit(green);
        blue = clampUnit(blue);
    }
    return `${hex(Math.round(alpha * 255))}${hex(Math.round(red * 255))}${hex(Math.round(green * 255))}${hex(Math.round(blue * 255))}`;
}

function transformHsl(red: number, green: number, blue: number, transform: (color: [number, number, number]) => [number, number, number]): [number, number, number] {
    const [hue, saturation, lightness] = transform(rgbToHsl(red, green, blue));
    return hslToRgb(normalizeHue(hue), clampUnit(saturation), clampUnit(lightness));
}

function angleToHue(value: number) {
    return value / 21_600_000;
}

function normalizeHue(value: number) {
    return ((value % 1) + 1) % 1;
}

function clampUnit(value: number) {
    return Math.max(0, Math.min(1, value));
}

function srgbToLinear(value: number) {
    return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
}

function linearToSrgb(value: number) {
    return value <= 0.0031308 ? 12.92 * value : 1.055 * value ** (1 / 2.4) - 0.055;
}

function parseThemeFontCollection(element: OoxmlXmlElement, namespaceUri: string) {
    const latin = requiredTypeface(element, namespaceUri, 'latin');
    const eastAsian = requiredTypeface(element, namespaceUri, 'ea');
    const complexScript = requiredTypeface(element, namespaceUri, 'cs');
    const scripts: Record<string, string> = {};
    for (const font of childOoxmlElements(element, namespaceUri, 'font')) {
        const script = getOoxmlAttribute(font, undefined, 'script');
        const typeface = getOoxmlAttribute(font, undefined, 'typeface');
        if (!script || !typeface || scripts[script] !== undefined)
            throw new Error(`XLSX theme supplemental font is invalid or duplicated: ${script ?? '<missing>'}`);
        scripts[script] = typeface;
    }
    return Object.freeze({ latin, eastAsian, complexScript, scripts: Object.freeze(scripts) });
}

function requiredTypeface(parent: OoxmlXmlElement, namespaceUri: string, localName: string) {
    const element = requiredSingleChild(parent, namespaceUri, localName, 'theme font collection');
    const value = getOoxmlAttribute(element, undefined, 'typeface');
    if (value === undefined)
        throw new Error(`XLSX theme ${localName} typeface is required`);
    return value;
}

function requiredSingleChild(parent: OoxmlXmlElement | undefined, namespaceUri: string, localName: string | undefined, label: string) {
    const children = parent ? childOoxmlElements(parent, namespaceUri, localName) : [];
    if (children.length !== 1 || !children[0])
        throw new Error(`XLSX ${label} must contain exactly one ${localName}`);
    return children[0];
}

function optionalSingleChild(parent: OoxmlXmlElement | undefined, namespaceUri: string, localName: string, label: string) {
    const children = parent ? childOoxmlElements(parent, namespaceUri, localName) : [];
    if (children.length > 1)
        throw new Error(`XLSX ${label} contains duplicate ${localName}`);
    return children[0];
}

function childCount(parent: OoxmlXmlElement | undefined, namespaceUri: string, localName: string) {
    if (!parent)
        return 0;
    const container = firstOoxmlElement(parent, namespaceUri, localName);
    return container ? childOoxmlElements(container, namespaceUri).length : 0;
}

function applyTint(argb: string, tint: number) {
    if (tint === 0)
        return argb;
    const red = Number.parseInt(argb.slice(2, 4), 16) / 255;
    const green = Number.parseInt(argb.slice(4, 6), 16) / 255;
    const blue = Number.parseInt(argb.slice(6, 8), 16) / 255;
    const [hue, saturation, lightness] = rgbToHsl(red, green, blue);
    const adjusted = tint < 0 ? lightness * (1 + tint) : lightness + (1 - lightness) * tint;
    const rgb = hslToRgb(hue, saturation, adjusted);
    return argb.slice(0, 2) + rgb.map(value => hex(Math.round(value * 255))).join('');
}

function rgbToHsl(red: number, green: number, blue: number): [number,number,number] {
    const max = Math.max(red, green, blue);
    const min = Math.min(red, green, blue);
    const lightness = (max + min) / 2;
    if (max === min)
        return [0, 0, lightness];
    const delta = max - min;
    const saturation = lightness > 0.5 ? delta / (2 - max - min) : delta / (max + min);
    let hue = max === red
        ? (green - blue) / delta + (green < blue ? 6 : 0)
        : max === green ? (blue - red) / delta + 2 : (red - green) / delta + 4;
    hue /= 6;
    return [hue, saturation, lightness];
}

function hslToRgb(hue: number, saturation: number, lightness: number): [number,number,number] {
    if (saturation === 0)
        return [lightness, lightness, lightness];
    const q = lightness < 0.5 ? lightness * (1 + saturation) : lightness + saturation - lightness * saturation;
    const p = 2 * lightness - q;
    function channel(value: number) {
        const normalized = value < 0 ? value + 1 : value > 1 ? value - 1 : value;
        if (normalized < 1 / 6)
            return p + (q - p) * 6 * normalized;
        if (normalized < 1 / 2)
            return q;
        if (normalized < 2 / 3)
            return p + (q - p) * (2 / 3 - normalized) * 6;
        return p;
    }
    return [channel(hue + 1 / 3),channel(hue),channel(hue - 1 / 3)];
}

function hex(value: number) {
    return Math.max(0, Math.min(255, value)).toString(16).padStart(2, '0').toUpperCase();
}

const PRESET_COLORS: Readonly<Record<string, string>> = Object.freeze({
    black: 'FF000000', white: 'FFFFFFFF', red: 'FFFF0000', green: 'FF008000',
    blue: 'FF0000FF', yellow: 'FFFFFF00', gray: 'FF808080', grey: 'FF808080',
});

const DEFAULT_THEME_COLORS = Object.freeze({
    dk1: Object.freeze({ kind: 'rgb', rgb: 'FF000000' }), lt1: Object.freeze({ kind: 'rgb', rgb: 'FFFFFFFF' }),
    dk2: Object.freeze({ kind: 'rgb', rgb: 'FF44546A' }), lt2: Object.freeze({ kind: 'rgb', rgb: 'FFE7E6E6' }),
    accent1: Object.freeze({ kind: 'rgb', rgb: 'FF4472C4' }), accent2: Object.freeze({ kind: 'rgb', rgb: 'FFED7D31' }),
    accent3: Object.freeze({ kind: 'rgb', rgb: 'FFA5A5A5' }), accent4: Object.freeze({ kind: 'rgb', rgb: 'FFFFC000' }),
    accent5: Object.freeze({ kind: 'rgb', rgb: 'FF5B9BD5' }), accent6: Object.freeze({ kind: 'rgb', rgb: 'FF70AD47' }),
    hlink: Object.freeze({ kind: 'rgb', rgb: 'FF0563C1' }), folHlink: Object.freeze({ kind: 'rgb', rgb: 'FF954F72' }),
});
const DEFAULT_THEME_FONTS:Readonly<Record<'major'|'minor',ReturnType<typeof parseThemeFontCollection>>> = Object.freeze({
    major: Object.freeze({ latin: 'Aptos Display', eastAsian: '', complexScript: '', scripts: Object.freeze({}) }),
    minor: Object.freeze({ latin: 'Aptos', eastAsian: '', complexScript: '', scripts: Object.freeze({}) }),
});
