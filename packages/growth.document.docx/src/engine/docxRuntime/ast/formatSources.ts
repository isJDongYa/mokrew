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
import { optionalField, stringFields, isObject } from '@mokrew/contracts/field-values';
type Format = Record<string,unknown>;
function format(value: unknown) { return isObject(value) ? value : undefined }
type Formatting = {
    defaultRun?:Format; tableRun?:Format; styleRun?:Format;
    formatSources:readonly (Format | undefined)[];
    styles:ReadonlyMap<string,{run?:Format}>;
};
type Paragraph = {runs:readonly unknown[]; paragraphFormat?:Format; directParagraphFormat?:unknown};
const bindings = new WeakMap<readonly unknown[],Formatting>();

export function bindWordFormatSources(runs:readonly unknown[], input:Formatting) {
    bindings.set(runs,input);
}

// Resolve origins only on a bounded Agent read. Keep the source layers on
// the exact projected run array, including undo revisions and nested stories.
export function wordFormatSources(paragraph:Paragraph, run:Format | undefined, keys:readonly string[]) {
    const input = bindings.get(paragraph.runs);
    if (!input) return;
    const layers: [string, Format | undefined][] = run ? [
        ['document', input.defaultRun], ['table', input.tableRun],
        ['paragraphStyle', input.styleRun],
        ['characterStyle', typeof run.styleId==='string' ? input.styles.get(run.styleId)?.run : undefined],
        ['direct', format(run.directFormat)],
    ] : [
        ['document', input.formatSources[0]], ['table', input.formatSources[1]],
        ['numbering', input.formatSources[2]], ['paragraphStyle', input.formatSources[3]],
        ['direct', format(paragraph.directParagraphFormat)],
    ];
    const effective = run ?? paragraph.paragraphFormat;
    const sources:Record<string,string> = {};
    for (const [origin, values] of layers) {
        if (!values) continue;
        for (const key of keys) if (effective?.[key] !== undefined && values[key] === effective[key]) sources[key] = origin;
    }
    return sources;
}

type Style = {id:string; type?:unknown; basedOn?:unknown; default?:unknown; runFormat?:Format; paragraphFormat?:Format};
type Source = {partPath?:string; owner?:string; property:string; layer:string; runIndex?:number};
const paragraphNames:Record<string,string> = {
    lineSpacing:'spacing/@line',lineRule:'spacing/@lineRule',spaceBefore:'spacing/@before',spaceAfter:'spacing/@after',
    keepLines:'keepLines',keepWithNext:'keepNext',widowControl:'widowControl',pageBreakBefore:'pageBreakBefore',
    bidi:'bidi',mirrorIndents:'mirrorIndents',alignment:'jc',leftIndent:'ind/@left',rightIndent:'ind/@right',hangingIndent:'ind/@hanging',
    firstLineIndent:'ind/@firstLine',numberingId:'numPr/numId',numberingLevel:'numPr/ilvl',
};
const runNames:Record<string,string> = {
    fontSize:'sz',complexScriptFontSize:'szCs',bold:'b',complexBold:'bCs',italic:'i',complexItalic:'iCs',
    complexScript:'cs',rightToLeft:'rtl',fontHint:'rFonts/@hint',color:'color',themeColor:'color/@themeColor',
    themeTint:'color/@themeTint',themeShade:'color/@themeShade',asciiFont:'rFonts/@ascii',highAnsiFont:'rFonts/@hAnsi',
    eastAsiaFont:'rFonts/@eastAsia',complexScriptFont:'rFonts/@cs',
};
const themes:Record<string,string> = {
    asciiFont:'asciiTheme',highAnsiFont:'hAnsiTheme',eastAsiaFont:'eastAsiaTheme',complexScriptFont:'cstheme',
};

// Keep source identities separate from computed values. A child style may
// inherit the same displayed value as its parent without authoring that key.
export function wordFormatOwners(paragraph:Paragraph & {id:string;styleId?:string},partPath:string|undefined,
    sheet:{partPath?:string;styles:readonly Style[]}|undefined,
    slice:{formatSources?:Record<string,string>;runs:readonly Format[]}) {
    const byId=new Map(sheet?.styles.map(s=>[s.id,s]));
    const paragraphStyle=paragraph.styleId ?? sheet?.styles.find(s=>s.type==='paragraph' && s.default)?.id;
    const selected=bindings.get(paragraph.runs);
    function owners(sources:Record<string,string>|undefined,run?:Format) {
        const result:Record<string,Source>={};
        for(const [key,layer] of Object.entries(sources ?? {})) {
            let name=(run?runNames:paragraphNames)[key];
            if(!name)continue;
            const direct=layer==='direct';
            const fallback=layer==='document';
            let owner:string|undefined;
            let authored:Format|undefined;
            if(direct) {
                owner=paragraph.id;
                authored=format(run ? run.directFormat : paragraph.directParagraphFormat);
            }else if(fallback) {
                owner='docDefaults';
                authored=run?selected?.defaultRun:selected?.formatSources[0];
            }else if(layer==='characterStyle'||layer==='paragraphStyle'){
                let id=layer==='characterStyle'?run?.styleId:paragraphStyle;
                const seen=new Set<string>();
                while(typeof id==='string'&&!seen.has(id)) {
                    seen.add(id);
                    const style=byId.get(id);
                    if(!style)break;
                    authored=run?style.runFormat:style.paragraphFormat;
                    if(authored?.[key]!==undefined){owner=id;break}
                    id=style.basedOn;
                }
            }
            if(!owner)continue;
            const theme=themes[key];
            if(theme && format(authored?.fontReferences)?.[theme]!==undefined)name='rFonts/@'+theme;
            result[key]={...optionalField('partPath', direct?partPath:sheet?.partPath),owner,layer,
                property:(run?'rPr/':'pPr/')+name,...(direct && typeof run?.runIndex === 'number' ? {runIndex:run.runIndex} : {})};
        }
        return result;
    }
    return {paragraph:owners(slice.formatSources),runs:slice.runs.map(run=>owners(stringFields(run.formatSources) ? run.formatSources : undefined, run))};
}
