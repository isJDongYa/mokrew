// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/geometry/pdfPageGeometry.mjs
export function pdfPageBoxSize(box) {
    const [x1 = 0, y1 = 0, x2 = 612, y2 = 792] = box;
    return {
        width: Math.abs(x2 - x1),
        height: Math.abs(y2 - y1),
    };
}
export function pdfPageViewportSize(page) {
    const size = pdfPageBoxSize(page.cropBox);
    const userUnit = positiveUserUnit(page.userUnit);
    return page.rotation === 90 || page.rotation === 270
        ? { width: size.height * userUnit, height: size.width * userUnit }
        : { width: size.width * userUnit, height: size.height * userUnit };
}
export function pdfPageUserSpaceTransform(page) {
    const [x1 = 0, y1 = 0, x2 = 612, y2 = 792] = page.cropBox;
    const width = Math.abs(x2 - x1);
    const height = Math.abs(y2 - y1);
    const userUnit = positiveUserUnit(page.userUnit);
    const matrix = page.rotation === 90
        ? [0, -1, 1, 0, -y1, width + x1]
        : page.rotation === 180
            ? [-1, 0, 0, -1, width + x1, height + y1]
            : page.rotation === 270
                ? [0, 1, -1, 0, height + y1, -x1]
                : [1, 0, 0, 1, -x1, -y1];
    return matrix.map((value) => value * userUnit);
}
function positiveUserUnit(value) {
    return Number.isFinite(value) && value > 0 ? value : 1;
}
