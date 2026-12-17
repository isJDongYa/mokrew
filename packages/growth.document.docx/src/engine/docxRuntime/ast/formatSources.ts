type Format = Record<string,unknown>;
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
        ['direct', run.directFormat as Format | undefined],
    ] : [
        ['document', input.formatSources[0]], ['table', input.formatSources[1]],
        ['numbering', input.formatSources[2]], ['paragraphStyle', input.formatSources[3]],
        ['direct', paragraph.directParagraphFormat as Format | undefined],
    ];
    const effective = run ?? paragraph.paragraphFormat;
    const sources:Record<string,string> = {};
    for (const [origin, values] of layers) {
        if (!values) continue;
        for (const key of keys) if (effective?.[key] !== undefined && values[key] === effective[key]) sources[key] = origin;
    }
    return sources;
}
