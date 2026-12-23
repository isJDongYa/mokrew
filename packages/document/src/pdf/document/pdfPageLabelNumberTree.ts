
export function pdfPageLabelNumberTree(ranges: any[], { dict, name }: Record<string, any>) {
    return dict({
        Nums: ranges.flatMap((range) => {
            const entries: Record<string, any> = { Type: name('PageLabel') };
            if (range.style) entries.S = name(range.style);
            if (range.prefix !== undefined) entries.P = range.prefix;
            if (range.start !== 1) entries.St = range.start;
            return [range.pageIndex, dict(entries)];
        }),
    });
}
