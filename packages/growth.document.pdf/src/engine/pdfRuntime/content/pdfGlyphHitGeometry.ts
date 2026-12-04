// @ts-nocheck
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';

export function appendPdfHitPath(output, command, [a,b,c,d,e,f]) {
    const point = (x,y) => [a*x+c*y+e,b*x+d*y+f];
    switch (command.type) {
        case 'moveTo': output.push(0,...point(command.x,command.y)); break;
        case 'lineTo': output.push(1,...point(command.x,command.y)); break;
        case 'curveTo': output.push(2,...point(command.x1,command.y1),...point(command.x2,command.y2),...point(command.x3,command.y3)); break;
        case 'closePath': output.push(3); break;
        case 'rectangle': {
            const { x,y,width,height } = command;
            output.push(0,...point(x,y),1,...point(x+width,y),1,...point(x+width,y+height),1,...point(x,y+height),3);
            break;
        }
    }
}

export function outlinePdfGlyphHit(path, matrix) {
    if (path.length > 2000) return undefined;
    const points = [];
    for (const command of path) appendPdfHitPath(points,command,matrix);
    return [{ points, rule:'nonzero' }];
}

const complexPaintOps = new Set([
    'stroke','fillStroke','paintShading','showGlyphRun','drawImage','drawImageMask','drawInlineImage',
    'beginTransparencyGroup','setSoftMask','clip',
]);
export function type3PdfGlyphHit(commands, matrix) {
    if (commands.length > 2000) return undefined;
    const matrices = [];
    const fills = [];
    let points = [];
    for (const command of commands) {
        if (complexPaintOps.has(command.type)) return undefined;
        switch (command.type) {
            case 'save': matrices.push(matrix); break;
            case 'restore': matrix = matrices.pop() ?? matrix; break;
            case 'transform': matrix = multiplyPdfMatrix(matrix,command.matrix); break;
            case 'beginPath':
            case 'endPath': points=[]; break;
            case 'fill': if (points.length) fills.push({ points, rule:command.rule }); break;
            default: appendPdfHitPath(points,command,matrix);
        }
    }
    return fills;
}
