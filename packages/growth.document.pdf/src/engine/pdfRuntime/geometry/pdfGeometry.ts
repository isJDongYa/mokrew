// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/geometry/pdfGeometry.mjs
export const IDENTITY_PDF_MATRIX = [1, 0, 0, 1, 0, 0];
export function multiplyPdfMatrix(left, right) {
    return [
        left[0] * right[0] + left[2] * right[1],
        left[1] * right[0] + left[3] * right[1],
        left[0] * right[2] + left[2] * right[3],
        left[1] * right[2] + left[3] * right[3],
        left[0] * right[4] + left[2] * right[5] + left[4],
        left[1] * right[4] + left[3] * right[5] + left[5],
    ];
}
export function invertPdfMatrix([a,b,c,d,e,f]) {
    const determinant = a*d - b*c;
    if (!Number.isFinite(determinant) || determinant === 0) return null;
    return [d/determinant, -b/determinant, -c/determinant, a/determinant,
        (c*f-d*e)/determinant, (b*e-a*f)/determinant];
}
export function pdfMatrixScale(matrix) {
    const xScale = Math.hypot(matrix[0], matrix[1]);
    const yScale = Math.hypot(matrix[2], matrix[3]);
    return Math.max(1, xScale, yScale);
}
export function isIdentityPdfMatrix(matrix) {
    return matrix.every((value, index) => Math.abs(value - IDENTITY_PDF_MATRIX[index]) < Number.EPSILON);
}
