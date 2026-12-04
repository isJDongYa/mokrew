// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfResourceIds.mjs
export function sanitizePdfResourceToken(value) {
    return value.replace(/[^A-Za-z0-9_-]+/g, '-').replace(/^-+|-+$/g, '') || 'resource';
}
export function pdfImageResourceId(name, pageNumber, ref) {
    const token = sanitizePdfResourceToken(name);
    return ref
        ? `pdf-image:${ref.objectNumber}:${ref.generationNumber}:${pageNumber}:${token}`
        : `pdf-image:0:0:${pageNumber}:${token}`;
}
export function pdfFontResourceId(resourceName, ref) {
    if (!ref) {
        return null;
    }
    return `pdf-font:${ref.objectNumber}:${ref.generationNumber}:${sanitizePdfResourceToken(resourceName)}`;
}
export function pdfFontFamilyFromResourceId(resourceId) {
    return `echo-pdf-font-${sanitizePdfResourceToken(resourceId).toLowerCase()}`;
}
export function parsePdfFontResourceId(resourceId) {
    const match = /^pdf-font:(\d+):(\d+):/.exec(resourceId);
    if (!match) {
        return null;
    }
    return {
        objectNumber: Number(match[1]),
        generationNumber: Number(match[2]),
    };
}
export function parsePdfImageResourceId(resourceId) {
    const match = /^pdf-image:(\d+):(\d+):(\d+):(.+)$/.exec(resourceId);
    if (!match) {
        return null;
    }
    return {
        objectNumber: Number(match[1]),
        generationNumber: Number(match[2]),
        pageNumber: Number(match[3]),
        name: match[4] ?? 'image',
    };
}
