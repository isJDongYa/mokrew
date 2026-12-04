// @ts-nocheck
// Ported from the Echo Ink Studio PDF canvas renderer.
export const applyPdfMatrixToContext = (context, matrix) => {
    if (matrix.length < 6) {
        return;
    }
    context.transform(matrix[0] ?? 1, matrix[1] ?? 0, matrix[2] ?? 0, matrix[3] ?? 1, matrix[4] ?? 0, matrix[5] ?? 0);
};
