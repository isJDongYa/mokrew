// @ts-nocheck
// Ported from the Echo Ink Studio PDF canvas renderer.
const MIN_PAGE_SIZE = 1;
const normalizeCacheNumber = (value, precision) => (Number.isFinite(value) ? value.toFixed(precision) : '0');
export const serializePdfPageRenderCacheKey = (key) => [
    key.filePath,
    key.renderOpsVersion,
    key.pageNumber,
    normalizeCacheNumber(key.scale, 4),
    normalizeCacheNumber(key.devicePixelRatio, 3),
    normalizeCacheNumber(key.rotation, 2),
].join('|');
export class PdfPageRenderCache {
    maxEntries;
    entries = new Map();
    constructor(maxEntries = 24) {
        this.maxEntries = Math.max(1, Math.floor(maxEntries));
    }
    get(key) {
        const serializedKey = serializePdfPageRenderCacheKey(key);
        const value = this.entries.get(serializedKey);
        if (typeof value === 'undefined') {
            return undefined;
        }
        this.entries.delete(serializedKey);
        this.entries.set(serializedKey, value);
        return value;
    }
    has(key) {
        return this.entries.has(serializePdfPageRenderCacheKey(key));
    }
    set(key, value) {
        const serializedKey = serializePdfPageRenderCacheKey(key);
        if (this.entries.has(serializedKey)) {
            this.entries.delete(serializedKey);
        }
        this.entries.set(serializedKey, value);
        while (this.entries.size > this.maxEntries) {
            const oldestKey = this.entries.keys().next().value;
            if (!oldestKey) {
                break;
            }
            this.entries.delete(oldestKey);
        }
    }
    clear() {
        this.entries.clear();
    }
}
export const resolvePdfPageLayouts = (pages, scale, viewportWidth, pageGap) => {
    const normalizedScale = Number.isFinite(scale) && scale > 0 ? scale : 1;
    const scaledPages = pages.map((page) => ({
        pageNumber: page.pageNumber,
        sourceWidth: page.width,
        sourceHeight: page.height,
        width: Math.max(MIN_PAGE_SIZE, Math.floor(page.width * normalizedScale)),
        height: Math.max(MIN_PAGE_SIZE, Math.floor(page.height * normalizedScale)),
    }));
    const contentWidth = Math.max(Math.max(0, Math.floor(viewportWidth)), ...scaledPages.map((page) => page.width));
    let top = 0;
    return scaledPages.map((page) => {
        const layout = {
            ...page,
            top,
            left: Math.max(0, Math.floor((contentWidth - page.width) / 2)),
        };
        top += page.height + pageGap;
        return layout;
    });
};
export const resolvePdfSpreadPageNumbers = (currentPageNumber, pageCount, oddPageSide = 'left') => {
    const total = Number.isSafeInteger(pageCount) && pageCount > 0 ? pageCount : 0;
    if (total === 0) return [];
    const selected = Math.min(total, Math.max(1, Number.isSafeInteger(currentPageNumber) ? currentPageNumber : 1));
    const oddOnRight = oddPageSide === 'right';
    if (oddOnRight && selected === 1) return [1];
    const first = oddOnRight
        ? (selected % 2 === 0 ? selected : selected - 1)
        : (selected % 2 === 1 ? selected : selected - 1);
    return [first, first + 1].filter((pageNumber) => pageNumber >= 1 && pageNumber <= total);
};

function resolvePdfTwoColumnPageLayouts(pages, scale, viewportWidth, pageGap, oddPageSide) {
    const scaledPages = resolvePdfPageLayouts(pages, scale, 0, pageGap);
    if (scaledPages.length === 0) return [];
    const columnWidth = Math.max(...scaledPages.map(({ width }) => width));
    const spreadWidth = columnWidth * 2 + pageGap;
    const spreadLeft = Math.max(0, Math.floor((Math.max(0, viewportWidth) - spreadWidth) / 2));
    const rows = new Map();
    for (const page of scaledPages) {
        const rowKey = oddPageSide === 'right'
            ? page.pageNumber === 1 ? 1 : page.pageNumber % 2 === 0 ? page.pageNumber : page.pageNumber - 1
            : page.pageNumber % 2 === 1 ? page.pageNumber : page.pageNumber - 1;
        const row = rows.get(rowKey) ?? [];
        row.push(page);
        rows.set(rowKey, row);
    }
    const layouts = [];
    let top = 0;
    for (const row of [...rows.entries()].sort(([left], [right]) => left - right).map(([, value]) => value)) {
        const rowHeight = Math.max(...row.map(({ height }) => height));
        for (const page of row) {
            const pageOnLeft = page.pageNumber % 2 === 1 ? oddPageSide === 'left' : oddPageSide === 'right';
            const slotLeft = spreadLeft + (pageOnLeft ? 0 : columnWidth + pageGap);
            layouts.push({
                ...page,
                top,
                left: slotLeft + Math.floor((columnWidth - page.width) / 2),
            });
        }
        top += rowHeight + pageGap;
    }
    return layouts.sort((left, right) => left.top - right.top || left.left - right.left);
}

export const resolvePdfViewPageLayouts = (pages, scale, viewportWidth, pageGap, viewMode, options = {}) => {
    const oddPageSide = options.oddPageSide === 'right' ? 'right' : 'left';
    if (viewMode === 'two-column') {
        return resolvePdfTwoColumnPageLayouts(pages, scale, viewportWidth, pageGap, oddPageSide);
    }
    if (viewMode !== 'two-page' || pages.length <= 1) {
        const layouts = resolvePdfPageLayouts(pages, scale, viewMode === 'two-page' ? 0 : viewportWidth, pageGap);
        if (viewMode !== 'two-page' || layouts.length !== 1) return layouts;
        const [layout] = layouts;
        const pageOnRight = layout.pageNumber % 2 === 1
            ? oddPageSide === 'right'
            : oddPageSide === 'left';
        const spreadWidth = layout.width * 2 + pageGap;
        const spreadLeft = Math.max(0, Math.floor((Math.max(0, viewportWidth) - spreadWidth) / 2));
        return [{ ...layout, top: 0, left: spreadLeft + (pageOnRight ? layout.width + pageGap : 0) }];
    }
    const layouts = resolvePdfPageLayouts(pages, scale, 0, pageGap).sort((left, right) => {
        const leftOnLeft = left.pageNumber % 2 === 1 ? oddPageSide === 'left' : oddPageSide === 'right';
        const rightOnLeft = right.pageNumber % 2 === 1 ? oddPageSide === 'left' : oddPageSide === 'right';
        return Number(rightOnLeft) - Number(leftOnLeft);
    });
    const spreadWidth = layouts.reduce((total, layout) => total + layout.width, 0)
        + pageGap * Math.max(0, layouts.length - 1);
    let left = Math.max(0, Math.floor((Math.max(0, viewportWidth) - spreadWidth) / 2));
    return layouts.map((layout) => {
        const spreadLayout = { ...layout, top: 0, left };
        left += layout.width + pageGap;
        return spreadLayout;
    });
};
export const resolvePdfDocumentExtent = (layouts, viewportWidth, viewportHeight) => {
    const contentWidth = Math.max(Math.max(0, Math.floor(viewportWidth)), ...layouts.map((layout) => layout.left + layout.width));
    const contentHeight = Math.max(0, ...layouts.map((layout) => layout.top + layout.height));
    return {
        width: Math.max(Math.floor(viewportWidth), contentWidth),
        height: Math.max(Math.floor(viewportHeight), contentHeight),
    };
};
export const resolveVisiblePdfPageNumbers = (layouts, viewport) => {
    if (layouts.length === 0 || viewport.viewportHeight <= 0) {
        return [];
    }
    const viewportTop = Math.max(0, viewport.scrollTop);
    const viewportBottom = viewportTop + viewport.viewportHeight;
    const firstVisibleIndex = layouts.findIndex((layout) => (layout.top + layout.height >= viewportTop && layout.top <= viewportBottom));
    if (firstVisibleIndex < 0) {
        return [layouts[Math.max(0, layouts.length - 1)].pageNumber];
    }
    let lastVisibleIndex = firstVisibleIndex;
    for (let index = firstVisibleIndex + 1; index < layouts.length; index += 1) {
        const layout = layouts[index];
        if (layout.top > viewportBottom) {
            break;
        }
        lastVisibleIndex = index;
    }
    const overscan = Math.max(0, Math.floor(viewport.overscanPages));
    const startIndex = Math.max(0, firstVisibleIndex - overscan);
    const endIndex = Math.min(layouts.length - 1, lastVisibleIndex + overscan);
    return layouts.slice(startIndex, endIndex + 1).map((layout) => layout.pageNumber);
};
export const resolveVisiblePdfPageLayouts = (layouts, viewport) => {
    const visiblePageNumbers = new Set(resolveVisiblePdfPageNumbers(layouts, viewport));
    return layouts.filter((layout) => visiblePageNumbers.has(layout.pageNumber));
};
