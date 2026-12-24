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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfEnvironment, PdfFileSystem as FontFileSystem } from '../pdfTypes.js';
import type { PdfCffFont, PdfSystemFontCandidate, PdfSystemFontMatch, PdfSystemFontSource, PdfTrueTypeFont } from '../pdfTypes.js';
import { createHash } from 'node:crypto';
import { win32 } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parsePdfTrueTypeFont, } from './pdfTruetype.js';
import { parsePdfCffFont, } from './pdfCff.js';
import { parsePdfTrueTypeCmap } from './pdfTruetypeCmap.js';
import { pdfSfntTableSlice, readPdfSfntTables } from './pdfTruetypeReader.js';
const SYSTEM_FONT_CACHES = new WeakMap<FontFileSystem, Map<string, ReturnType<typeof loadSystemOutlineFont>>>();
function normalizeFontName(value: string | null | undefined): string {
    return (value ?? '')
        .replace(/^[A-Z]{6}\+/, '')
        .replace(/[^A-Za-z0-9]+/g, '')
        .toLowerCase();
}
function parseEnvFontMappings(environment: { ECHO_PDF_SYSTEM_FONT_PATHS?: string } = {}): Map<string, { path: string; source: PdfSystemFontSource }> {
    const mappings = new Map<string, { path: string; source: PdfSystemFontSource }>();
    const raw = environment.ECHO_PDF_SYSTEM_FONT_PATHS;
    if (!raw) {
        return mappings;
    }
    for (const entry of raw.split(/[;\n]/)) {
        const separator = entry.indexOf('=');
        if (separator <= 0) {
            continue;
        }
        let rawName = entry.slice(0, separator).trim();
        let source: PdfSystemFontSource = 'system-substitute';
        if (rawName.startsWith('exact:')) {
            rawName = rawName.slice('exact:'.length);
            source = 'system-font';
        }
        else if (rawName.startsWith('standard:')) {
            rawName = rawName.slice('standard:'.length);
            source = 'standard-font';
        }
        else if (rawName.startsWith('substitute:')) {
            rawName = rawName.slice('substitute:'.length);
        }
        const name = normalizeFontName(rawName);
        const fontPath = entry.slice(separator + 1).trim();
        if (name && fontPath) {
            mappings.set(name, { path: fontPath, source });
        }
    }
    return mappings;
}
const fontFace = (name: string, style: string) => name + (style === 'Regular' ? '' : ' ' + style.replace('BoldItalic', 'Bold Italic'));
const windowsFont = (file: string) => win32.join(process.env.SystemRoot || process.env.WINDIR || 'C:\\Windows', 'Fonts', file);
type LatinFamily = 'Arial'|'Times New Roman'|'Courier New';
type LatinStyle = 'Regular'|'Bold'|'Italic'|'BoldItalic';
function latinPaths(name: LatinFamily, style: LatinStyle) {
    if (process.platform === 'darwin') {
        const file = '/System/Library/Fonts/Supplemental/' + fontFace(name, style) + '.ttf';
        if (name === 'Times New Roman') return [file, '/System/Library/Fonts/Times.ttc'];
        if (name === 'Arial' && style === 'Regular') {
            return [file, '/System/Library/Fonts/Helvetica.ttc', '/System/Library/Fonts/ArialHB.ttc'];
        }
        return [file];
    } else if (process.platform === 'win32') {
        const base:Record<LatinFamily,string> = { Arial: 'arial', 'Times New Roman': 'times', 'Courier New': 'cour' };
        const variant:Record<LatinStyle,string> = { Regular: '', Bold: 'bd', Italic: 'i', BoldItalic: 'bi' };
        return [windowsFont(base[name] + variant[style] + '.ttf')];
    } else {
        const family = { Arial: 'Sans', 'Times New Roman': 'Serif', 'Courier New': 'Mono' }[name];
        const substitute = family === 'Mono' ? 'SansMono' : family;
        const dejavuStyle = family === 'Serif' ? style : style.replace('Italic', 'Oblique');
        const fallback = 'DejaVu' + substitute + (style === 'Regular' ? '' : '-' + dejavuStyle) + '.ttf';
        const filename = 'Liberation' + family + '-' + style + '.ttf';
        return ['/usr/share/fonts/truetype/liberation2/' + filename, '/usr/share/fonts/truetype/liberation/' + filename,
            '/usr/share/fonts/truetype/dejavu/' + fallback];
    }
}
const SERIF_REGULAR_PATHS = latinPaths('Times New Roman', 'Regular');
const SERIF_ITALIC_PATHS = latinPaths('Times New Roman', 'Italic');
const SERIF_BOLD_PATHS = latinPaths('Times New Roman', 'Bold');
const SERIF_BOLD_ITALIC_PATHS = latinPaths('Times New Roman', 'BoldItalic');
const SANS_REGULAR_PATHS = latinPaths('Arial', 'Regular');
const CJK_SERIF_PATHS = process.platform === 'darwin' ? [
    '/System/Library/Fonts/Supplemental/Songti.ttc', '/System/Library/Fonts/Supplemental/NISC18030.ttf',
    '/System/Library/Fonts/Supplemental/Arial Unicode.ttf', '/System/Library/Fonts/STHeiti Light.ttc',
    '/System/Library/Fonts/STHeiti Medium.ttc',
] : process.platform === 'win32' ? [windowsFont('simsun.ttc'), windowsFont('msyh.ttc')] : [
    '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc', '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
];
const HIRAGINO_PATHS = process.platform === 'darwin' ? ['/System/Library/Fonts/ヒラギノ明朝 ProN.ttc'] : [];
const JAPAN_SERIF_PATHS = process.platform === 'darwin' ? HIRAGINO_PATHS
    : process.platform === 'win32' ? [windowsFont('yumin.ttf'), windowsFont('msmincho.ttc')] : [
        '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc', '/usr/share/fonts/opentype/ipafont-mincho/ipam.ttf',
    ];
const STIX_PATHS = process.platform === 'darwin' ? ['/System/Library/Fonts/Supplemental/STIXGeneral.otf']
    : process.platform === 'win32' ? [windowsFont('STIXGeneral-Regular.otf')] : [
        '/usr/share/fonts/opentype/stix/STIXGeneral-Regular.otf', '/usr/share/fonts/truetype/stix/STIXGeneral.ttf',
    ];
const STANDARD_LATIN: Record<string, [LatinFamily, LatinStyle]> = {
    helvetica: ['Arial', 'Regular'],
    helveticabold: ['Arial', 'Bold'],
    helveticaoblique: ['Arial', 'Italic'],
    helveticaboldoblique: ['Arial', 'BoldItalic'],
    timesroman: ['Times New Roman', 'Regular'],
    timesbold: ['Times New Roman', 'Bold'],
    timesitalic: ['Times New Roman', 'Italic'],
    timesbolditalic: ['Times New Roman', 'BoldItalic'],
    courier: ['Courier New', 'Regular'],
    courierbold: ['Courier New', 'Bold'],
    courieroblique: ['Courier New', 'Italic'],
    courierboldoblique: ['Courier New', 'BoldItalic'],
};
// Only unembedded Standard 14 names use the packaged outlines. In
// particular, don't masquerade as a match for an arbitrary missing font.
const base14Faces = new Map([
    ['Helvetica', 'heros-regular'], ['Helvetica-Bold', 'heros-bold'],
    ['Helvetica-Oblique', 'heros-italic'], ['Helvetica-BoldOblique', 'heros-bolditalic'],
    ['Times-Roman', 'termes-regular'], ['Times-Bold', 'termes-bold'],
    ['Times-Italic', 'termes-italic'], ['Times-BoldItalic', 'termes-bolditalic'],
]);
const PLATFORM_FONT_CANDIDATES: Record<string, Array<{ name: string; source: PdfSystemFontSource; paths: string[] }>> = {
    timesnewromanpsmt: [{
            name: 'Times New Roman',
            source: 'system-font',
            paths: SERIF_REGULAR_PATHS,
        }],
    timesnewromanpsitalicmt: [{
            name: 'Times New Roman Italic',
            source: 'system-font',
            paths: SERIF_ITALIC_PATHS,
        }],
    timesnewromanpsboldmt: [{
            name: 'Times New Roman Bold',
            source: 'system-font',
            paths: SERIF_BOLD_PATHS,
        }],
    timesnewromanpsbolditalicmt: [{
            name: 'Times New Roman Bold Italic',
            source: 'system-font',
            paths: SERIF_BOLD_ITALIC_PATHS,
        }],
    timesnewroman: [{
            name: 'Times New Roman',
            source: 'system-font',
            paths: SERIF_REGULAR_PATHS,
        }],
    timesnewromanbold: [{
            name: 'Times New Roman Bold',
            source: 'system-font',
            paths: SERIF_BOLD_PATHS,
        }],
    timesroman: [{
            name: 'Times New Roman',
            source: 'standard-font',
            paths: SERIF_REGULAR_PATHS,
        }],
    stixgeneralregular: [{
            name: 'STIXGeneral-Regular',
            source: 'system-font',
            paths: STIX_PATHS,
        }],
    stixgeneral: [{
            name: 'STIXGeneral',
            source: 'system-font',
            paths: STIX_PATHS,
        }],
    stsonglight: [{
            name: 'Songti SC',
            source: 'standard-font',
            paths: CJK_SERIF_PATHS,
        }],
    hiraminprow3: [{ name:'HiraMinPro-W3', source:'system-font', paths:HIRAGINO_PATHS }],
    hiraminpronw3: [{ name:'HiraMinProN-W3', source:'system-font', paths:HIRAGINO_PATHS }],
    hiraminprow6: [{ name:'HiraMinPro-W6', source:'system-font', paths:HIRAGINO_PATHS }],
    hiraminpronw6: [{ name:'HiraMinProN-W6', source:'system-font', paths:HIRAGINO_PATHS }],
    graphiknaturelregular: [{
            name: 'Arial',
            source: 'system-substitute',
            paths: SANS_REGULAR_PATHS,
        }],
    helvetica: [{
            name: 'Helvetica',
            source: 'standard-font',
            paths: SANS_REGULAR_PATHS,
        }],
    arial: [{
            name: 'Arial',
            source: 'system-font',
            paths: SANS_REGULAR_PATHS,
        }],
    simsun: [{
            name: 'Songti SC',
            source: 'system-substitute',
            paths: CJK_SERIF_PATHS,
        }],
};
export function listPdfSystemFontCandidates(fontName: string, environment: { ECHO_PDF_SYSTEM_FONT_PATHS?: string } = {}, base14 = false): PdfSystemFontCandidate[] {
    const normalized = normalizeFontName(fontName);
    const entries: PdfSystemFontCandidate[] = [];
    const envMappings = parseEnvFontMappings(environment);
    const explicit = envMappings.get(normalized);
    if (explicit) {
        entries.push({ name: fontName, path: explicit.path, source: explicit.source });
    }
    if (base14 && base14Faces.has(fontName)) {
        const file = 'texgyre' + base14Faces.get(fontName) + '.otf';
        const path = fileURLToPath(new URL('../../../../assets/standard-fonts/' + file, import.meta.url));
        entries.push({ name:fontName, path, source:'standard-font', packaged:true });
    }
    const standard = Object.hasOwn(STANDARD_LATIN,normalized) ? STANDARD_LATIN[normalized] : undefined;
    if (standard) {
        const [family, style] = standard;
        const name = fontFace(family, style);
        for (const path of latinPaths(family, style)) entries.push({ name, path, source: 'standard-font' });
    }
    for (const candidate of PLATFORM_FONT_CANDIDATES[normalized] ?? []) {
        for (const candidatePath of candidate.paths) {
            entries.push({ name: candidate.name, path: candidatePath, source: candidate.source });
        }
    }
    return entries;
}
function genericPdfSystemFontCandidates(fontName: string, descriptorFlags: number) {
    const name = normalizeFontName(fontName);
    const fixed = Boolean(descriptorFlags & 1) || /mono|courier|typewriter/.test(name);
    const serif = Boolean(descriptorFlags & 2) || (!name.includes('sans') && /serif|roman/.test(name));
    const bold = Boolean(descriptorFlags & (1 << 18)) || /bold|black|heavy|semibold|demi/.test(name);
    const italic = Boolean(descriptorFlags & 64) || /italic|oblique/.test(name);
    const family = fixed ? 'courier' : serif ? 'times' : 'helvetica';
    const regular = family === 'times' && !bold && !italic ? 'roman' : '';
    const style = (bold ? 'bold' : '') + (italic ? (family === 'times' ? 'italic' : 'oblique') : '');
    return listPdfSystemFontCandidates(family + regular + style).map(candidate=>({
        ...candidate, source:'system-substitute' as const,
    }));
}
function cffFontFromOpenType(data: Buffer, preferred: string) {
    if (data.length < 12) return null;
    const collection = data.toString('ascii',0,4)==='ttcf';
    const count = collection ? data.readUInt32BE(8) : 1;
    if (count<1 || collection && 12+count*4>data.length) return null;
    let fallback: PdfCffFont | undefined;
    for (let index=0;index<count;index++) {
        const offset = collection ? data.readUInt32BE(12+index*4) : 0;
        const tables = readPdfSfntTables(data,offset);
        const cff = tables && pdfSfntTableSlice(data,tables,'CFF ');
        if (!cff) continue;
        const font = parsePdfCffFont(cff);
        if (!font) continue;
        const cmap = pdfSfntTableSlice(data,tables,'cmap');
        const unicode = cmap && parsePdfTrueTypeCmap(cmap).unicode;
        const hhea=pdfSfntTableSlice(data,tables,'hhea');
        const hmtx=pdfSfntTableSlice(data,tables,'hmtx');
        const count=hhea && hhea.length>=36 ? hhea.readUInt16BE(34) : 0;
        const face = {...font,glyphIndexForCodePoint:(code: number)=>unicode?.get(code) ?? null,
            advanceWidth(index: number) {
                if (!Number.isInteger(index) || index<0 || !count || !hmtx || count*4>hmtx.length) return null;
                return hmtx.readUInt16BE(Math.min(index,count-1)*4);
            },
        };
        if (normalizeFontName(font.postScriptName)===preferred) return face;
        fallback ??= face;
    }
    return fallback ?? null;
}
function loadSystemOutlineFont(fontPath: string, filesystem: FontFileSystem | undefined, fontName: string): { trueTypeFont: PdfTrueTypeFont | null; cffFont: PdfCffFont | null; sha256: string } | null {
    if (!filesystem || (typeof filesystem !== 'object' && typeof filesystem !== 'function')) {
        return null;
    }
    let cache = SYSTEM_FONT_CACHES.get(filesystem);
    if (!cache) {
        cache = new Map<string, ReturnType<typeof loadSystemOutlineFont>>();
        SYSTEM_FONT_CACHES.set(filesystem, cache);
    }
    const preferred=normalizeFontName(fontName);
    const key=fontPath+'\0'+preferred;
    if (cache.has(key)) {
        return cache.get(key) ?? null;
    }
    let font: ReturnType<typeof loadSystemOutlineFont> = null;
    try {
        if (filesystem?.existsSync(fontPath)) {
            const data = filesystem.readFileSync(fontPath);
            const trueTypeFont = parsePdfTrueTypeFont(data);
            // Explicit local mappings may point to stand-alone CFF1 programs, without a surrounding sfnt.
            const [major,minor,headerSize,offsetSize] = data;
            const standalone = major===1 && minor===0 && headerSize!==undefined && headerSize>=4 && headerSize<data.length
                && offsetSize!==undefined && offsetSize>=1 && offsetSize<=4;
            const cffFont = trueTypeFont ? null : standalone ? parsePdfCffFont(data) : cffFontFromOpenType(data,preferred);
            if (trueTypeFont || cffFont) {
                font = { trueTypeFont, cffFont, sha256:createHash('sha256').update(data).digest('hex') };
            }
        }
    }
    catch {
        font = null;
    }
    cache.set(key, font);
    return font;
}
/** Only bundled programs can serve as a fallback in authored field appearances. */
export function packagedPdfStandardFace(fontName:string, filesystem:FontFileSystem | undefined) {
    const candidate=listPdfSystemFontCandidates(fontName,{},true).find(item=>item.packaged);
    if (!candidate) return null;
    const face=loadSystemOutlineFont(candidate.path,filesystem,fontName);
    return face?.cffFont ? {path:candidate.path,sha256:face.sha256,cffFont:face.cffFont} : null;
}

export function resolvePdfSystemFont(fontName: string, environmentBonds: PdfEnvironment | undefined, accepts = (_font: NonNullable<ReturnType<typeof loadSystemOutlineFont>>) => true, substitute: {ordering?: string; descriptorFlags?: number; base14?: boolean} | undefined = undefined): PdfSystemFontMatch | null {
    const process = environmentBonds?.requireById('mokrew.trait.environment.process');
    const environment = process && 'environment' in process ? process.environment(['ECHO_PDF_SYSTEM_FONT_PATHS']) : {};
    const candidates = listPdfSystemFontCandidates(fontName, environment, substitute?.base14);
    if (substitute?.ordering==='Japan1') {
        candidates.push(...JAPAN_SERIF_PATHS.map(path=>({name:'Japanese serif',path,source:'system-substitute' as const})));
    }
    if (substitute && !((substitute.descriptorFlags ?? 0) & 4)) {
        candidates.push(...genericPdfSystemFontCandidates(fontName,substitute.descriptorFlags ?? 0));
    }
    for (const candidate of candidates) {
        const files=environmentBonds?.requireById('mokrew.trait.environment.filesystem');
        const font = loadSystemOutlineFont(candidate.path, files && 'readFileSync' in files ? files : undefined,candidate.name);
        if (font && (!candidate.packaged || font.cffFont?.postScriptName) && accepts(font)) {
            return {
                requestedName: fontName,
                substituteName: candidate.packaged ? font.cffFont?.postScriptName ?? candidate.name : candidate.name,
                ...optionalField('packaged', candidate.packaged),
                source: candidate.source,
                path: candidate.path,
                sha256: font.sha256,
                trueTypeFont: font.trueTypeFont,
                cffFont: font.cffFont,
            };
        }
    }
    return null;
}
