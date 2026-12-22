export const applyPdfMatrixToContext = (context: {transform(a:number,b:number,c:number,d:number,e:number,f:number):void}, matrix: ArrayLike<number>) => {
    if (matrix.length < 6) {
        return;
    }
    context.transform(matrix[0] ?? 1, matrix[1] ?? 0, matrix[2] ?? 0, matrix[3] ?? 1, matrix[4] ?? 0, matrix[5] ?? 0);
};
