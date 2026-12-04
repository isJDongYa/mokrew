// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfSystemFonts.mjs
import { parsePdfTrueTypeFont, } from './pdfTruetype.js';
import { parsePdfCffFont, } from './pdfCff.js';
import { parsePdfTrueTypeCmap } from './pdfTruetypeCmap.js';
import { pdfSfntTableSlice, readPdfSfntTables } from './pdfTruetypeReader.js';
const SYSTEM_FONT_CACHES = new WeakMap();
function normalizeFontName(value) {
    return (value ?? '')
        .replace(/^[A-Z]{6}\+/, '')
        .replace(/[^A-Za-z0-9]+/g, '')
        .toLowerCase();
}
function parseEnvFontMappings(environment = {}) {
    const mappings = new Map();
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
        let source = 'system-substitute';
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
const SERIF_REGULAR_PATHS = [
    '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
    '/System/Library/Fonts/Times.ttc',
    'C:/Windows/Fonts/times.ttf',
    '/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf',
];
const SERIF_ITALIC_PATHS = [
    '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
    '/System/Library/Fonts/Times.ttc',
    'C:/Windows/Fonts/timesi.ttf',
    '/usr/share/fonts/truetype/liberation2/LiberationSerif-Italic.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf',
];
const SERIF_BOLD_PATHS = [
    '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
    '/System/Library/Fonts/Times.ttc',
    'C:/Windows/Fonts/timesbd.ttf',
    '/usr/share/fonts/truetype/liberation2/LiberationSerif-Bold.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf',
];
const SERIF_BOLD_ITALIC_PATHS = [
    '/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf',
    '/System/Library/Fonts/Times.ttc',
    'C:/Windows/Fonts/timesbi.ttf',
    '/usr/share/fonts/truetype/liberation2/LiberationSerif-BoldItalic.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif-BoldItalic.ttf',
];
const SANS_REGULAR_PATHS = [
    '/System/Library/Fonts/Helvetica.ttc',
    '/System/Library/Fonts/Supplemental/Arial.ttf',
    '/System/Library/Fonts/ArialHB.ttc',
    'C:/Windows/Fonts/arial.ttf',
    '/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
];
const CJK_SERIF_PATHS = [
    '/System/Library/Fonts/Supplemental/Songti.ttc',
    '/System/Library/Fonts/Supplemental/NISC18030.ttf',
    '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
    '/System/Library/Fonts/STHeiti Light.ttc',
    '/System/Library/Fonts/STHeiti Medium.ttc',
    'C:/Windows/Fonts/simsun.ttc',
    '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
];
const JAPAN_SERIF_PATHS = [
    '/System/Library/Fonts/ヒラギノ明朝 ProN.ttc',
    'C:/Windows/Fonts/yumin.ttf',
    'C:/Windows/Fonts/msmincho.ttc',
    '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc',
    '/usr/share/fonts/opentype/ipafont-mincho/ipam.ttf',
];
const STANDARD_LATIN = {
    helvetica: ['Arial', 'arial', 'LiberationSans', 'Regular'],
    helveticabold: ['Arial', 'arialbd', 'LiberationSans', 'Bold'],
    helveticaoblique: ['Arial', 'ariali', 'LiberationSans', 'Italic'],
    helveticaboldoblique: ['Arial', 'arialbi', 'LiberationSans', 'BoldItalic'],
    timesroman: ['Times New Roman', 'times', 'LiberationSerif', 'Regular'],
    timesbold: ['Times New Roman', 'timesbd', 'LiberationSerif', 'Bold'],
    timesitalic: ['Times New Roman', 'timesi', 'LiberationSerif', 'Italic'],
    timesbolditalic: ['Times New Roman', 'timesbi', 'LiberationSerif', 'BoldItalic'],
    courier: ['Courier New', 'cour', 'LiberationMono', 'Regular'],
    courierbold: ['Courier New', 'courbd', 'LiberationMono', 'Bold'],
    courieroblique: ['Courier New', 'couri', 'LiberationMono', 'Italic'],
    courierboldoblique: ['Courier New', 'courbi', 'LiberationMono', 'BoldItalic'],
};
const PLATFORM_FONT_CANDIDATES = {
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
            paths: [
                '/System/Library/Fonts/Supplemental/STIXGeneral.otf',
                'C:/Windows/Fonts/STIXGeneral-Regular.otf',
                '/usr/share/fonts/opentype/stix/STIXGeneral-Regular.otf',
                '/usr/share/fonts/truetype/stix/STIXGeneral.ttf',
            ],
        }],
    stixgeneral: [{
            name: 'STIXGeneral',
            source: 'system-font',
            paths: [
                '/System/Library/Fonts/Supplemental/STIXGeneral.otf',
                'C:/Windows/Fonts/STIXGeneral-Regular.otf',
                '/usr/share/fonts/opentype/stix/STIXGeneral-Regular.otf',
                '/usr/share/fonts/truetype/stix/STIXGeneral.ttf',
            ],
        }],
    stsonglight: [{
            name: 'Songti SC',
            source: 'standard-font',
            paths: CJK_SERIF_PATHS,
        }],
    hiraminprow3: [{ name:'HiraMinPro-W3', source:'system-font', paths:JAPAN_SERIF_PATHS.slice(0,1) }],
    hiraminpronw3: [{ name:'HiraMinProN-W3', source:'system-font', paths:JAPAN_SERIF_PATHS.slice(0,1) }],
    hiraminprow6: [{ name:'HiraMinPro-W6', source:'system-font', paths:JAPAN_SERIF_PATHS.slice(0,1) }],
    hiraminpronw6: [{ name:'HiraMinProN-W6', source:'system-font', paths:JAPAN_SERIF_PATHS.slice(0,1) }],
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
export function listPdfSystemFontCandidates(fontName, environment = {}) {
    const normalized = normalizeFontName(fontName);
    const entries = [];
    const envMappings = parseEnvFontMappings(environment);
    const explicit = envMappings.get(normalized);
    if (explicit) {
        entries.push({ name: fontName, path: explicit.path, source: explicit.source });
    }
    if (Object.hasOwn(STANDARD_LATIN, normalized)) {
        const [mac, windows, linux, style] = STANDARD_LATIN[normalized];
        const name = mac + (style === 'Regular' ? '' : ' ' + style.replace('BoldItalic', 'Bold Italic'));
        for (const path of [
            '/System/Library/Fonts/Supplemental/' + name + '.ttf',
            'C:/Windows/Fonts/' + windows + '.ttf',
            '/usr/share/fonts/truetype/liberation2/' + linux + '-' + style + '.ttf',
            '/usr/share/fonts/truetype/liberation/' + linux + '-' + style + '.ttf',
        ]) entries.push({ name, path, source: 'standard-font' });
    }
    for (const candidate of PLATFORM_FONT_CANDIDATES[normalized] ?? []) {
        for (const candidatePath of candidate.paths) {
            entries.push({ name: candidate.name, path: candidatePath, source: candidate.source });
        }
    }
    return entries;
}
function genericPdfSystemFontCandidates(fontName, descriptorFlags) {
    const name = normalizeFontName(fontName);
    const fixed = Boolean(descriptorFlags & 1) || /mono|courier|typewriter/.test(name);
    const serif = Boolean(descriptorFlags & 2) || (!name.includes('sans') && /serif|roman/.test(name));
    const bold = Boolean(descriptorFlags & (1 << 18)) || /bold|black|heavy|semibold|demi/.test(name);
    const italic = Boolean(descriptorFlags & 64) || /italic|oblique/.test(name);
    const family = fixed ? 'courier' : serif ? 'times' : 'helvetica';
    const regular = family === 'times' && !bold && !italic ? 'roman' : '';
    const style = (bold ? 'bold' : '') + (italic ? (family === 'times' ? 'italic' : 'oblique') : '');
    return listPdfSystemFontCandidates(family + regular + style).map(candidate=>({
        ...candidate, source:'system-substitute',
    }));
}
function cffFontFromOpenType(data, preferred) {
    if (data.length < 12) return null;
    const collection = data.toString('ascii',0,4)==='ttcf';
    const count = collection ? data.readUInt32BE(8) : 1;
    if (count<1 || collection && 12+count*4>data.length) return null;
    let fallback;
    for (let index=0;index<count;index++) {
        const offset = collection ? data.readUInt32BE(12+index*4) : 0;
        const tables = readPdfSfntTables(data,offset);
        const cff = tables && pdfSfntTableSlice(data,tables,'CFF ');
        if (!cff) continue;
        const font = parsePdfCffFont(cff);
        if (!font) continue;
        const cmap = pdfSfntTableSlice(data,tables,'cmap');
        const unicode = cmap && parsePdfTrueTypeCmap(cmap).unicode;
        const face = {...font,glyphIndexForCodePoint:code=>unicode?.get(code) ?? null};
        if (normalizeFontName(font.postScriptName)===preferred) return face;
        fallback ??= face;
    }
    return fallback ?? null;
}
function loadSystemOutlineFont(fontPath, filesystem, fontName) {
    if (!filesystem || (typeof filesystem !== 'object' && typeof filesystem !== 'function')) {
        return null;
    }
    let cache = SYSTEM_FONT_CACHES.get(filesystem);
    if (!cache) {
        cache = new Map();
        SYSTEM_FONT_CACHES.set(filesystem, cache);
    }
    const preferred=normalizeFontName(fontName);
    const key=fontPath+'\0'+preferred;
    if (cache.has(key)) {
        return cache.get(key) ?? null;
    }
    let font = null;
    try {
        if (filesystem?.existsSync(fontPath)) {
            const data = filesystem.readFileSync(fontPath);
            const trueTypeFont = parsePdfTrueTypeFont(data);
            const cffFont = trueTypeFont ? null : cffFontFromOpenType(data,preferred);
            if (trueTypeFont || cffFont) {
                font = { trueTypeFont, cffFont };
            }
        }
    }
    catch {
        font = null;
    }
    cache.set(key, font);
    return font;
}
export function resolvePdfSystemFont(fontName, environmentBonds, accepts = (_font) => true, substitute = undefined) {
    const environment = environmentBonds?.requireById('mokrew.trait.environment.process')?.environment([
        'ECHO_PDF_SYSTEM_FONT_PATHS',
    ]) ?? {};
    const candidates = listPdfSystemFontCandidates(fontName, environment);
    if (substitute?.ordering==='Japan1') {
        candidates.push(...JAPAN_SERIF_PATHS.map(path=>({name:'Japanese serif',path,source:'system-substitute'})));
    }
    if (substitute && !(substitute.descriptorFlags & 4)) {
        candidates.push(...genericPdfSystemFontCandidates(fontName,substitute.descriptorFlags));
    }
    for (const candidate of candidates) {
        const font = loadSystemOutlineFont(candidate.path, environmentBonds?.requireById('mokrew.trait.environment.filesystem'),candidate.name);
        if (font && accepts(font)) {
            return {
                requestedName: fontName,
                substituteName: candidate.name,
                source: candidate.source,
                path: candidate.path,
                trueTypeFont: font.trueTypeFont,
                cffFont: font.cffFont,
            };
        }
    }
    return null;
}
