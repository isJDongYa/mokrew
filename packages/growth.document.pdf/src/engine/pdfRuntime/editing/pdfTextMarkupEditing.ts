// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfTextMarkupEditing.mjs
export const PDF_TEXT_MARKUP_TYPES = Object.freeze(['Highlight', 'Underline', 'StrikeOut', 'Squiggly']);

export function validatePdfTextMarkupType(value) {
    if (!PDF_TEXT_MARKUP_TYPES.includes(value)) {
        throw new RangeError(`PDF text-markup type must be one of ${PDF_TEXT_MARKUP_TYPES.join(', ')}`);
    }
}

export function validatePdfTextMarkupOpacity(value) {
    if (!Number.isFinite(value) || value < 0 || value > 1) {
        throw new RangeError('PDF opacity must be a number from 0 through 1');
    }
}

export function validatePdfTextMarkupQuadPoints(value) {
    if (!Array.isArray(value) || value.length === 0 || value.length % 8 !== 0
        || value.some((item) => !Number.isFinite(item))) {
        throw new TypeError('PDF text-markup QuadPoints must contain one or more groups of eight finite coordinates');
    }
    for (let index = 0; index < value.length; index += 8) {
        const points = value.slice(index, index + 8);
        const xs = [points[0], points[2], points[4], points[6]];
        const ys = [points[1], points[3], points[5], points[7]];
        if (Math.max(...xs) <= Math.min(...xs) || Math.max(...ys) <= Math.min(...ys)) {
            throw new RangeError('PDF text-markup quadrilaterals must have positive width and height');
        }
    }
}

export function pdfTextMarkupRect(quadPoints) {
    const xs = [];
    const ys = [];
    for (let index = 0; index < quadPoints.length; index += 2) {
        xs.push(quadPoints[index]);
        ys.push(quadPoints[index + 1]);
    }
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

export function createPdfTextMarkupAppearanceStream(markupType, quadPoints, color, opacity) {
    validatePdfTextMarkupType(markupType);
    const [left, bottom, right, top] = pdfTextMarkupRect(quadPoints);
    const commands = ['q', '/GS0 gs'];
    if (markupType === 'Highlight') {
        commands.push(`${color.map(formatNumber).join(' ')} rg`);
        appendHighlightPaths(commands, quadPoints, left, bottom);
    }
    else {
        commands.push(`${color.map(formatNumber).join(' ')} RG`, '1 J');
        appendLineMarkupPaths(commands, markupType, quadPoints, left, bottom);
    }
    commands.push('Q');
    return stream(Buffer.from(commands.join('\n'), 'latin1'), {
        Type: name('XObject'),
        Subtype: name('Form'),
        FormType: 1,
        BBox: [0, 0, right - left, top - bottom],
        Resources: dict({
            ExtGState: dict({
                GS0: dict({
                    Type: name('ExtGState'), ca: opacity, CA: opacity,
                    BM: name(markupType === 'Highlight' ? 'Multiply' : 'Normal'),
                }),
            }),
        }),
        Group: dict({ S: name('Transparency'), CS: name('DeviceRGB'), I: true }),
    });
}

function appendHighlightPaths(commands, quadPoints, left, bottom) {
    for (let index = 0; index < quadPoints.length; index += 8) {
        const [x1, y1, x2, y2, x3, y3, x4, y4] = quadPoints.slice(index, index + 8);
        commands.push(
            `${formatNumber(x1 - left)} ${formatNumber(y1 - bottom)} m`,
            `${formatNumber(x2 - left)} ${formatNumber(y2 - bottom)} l`,
            `${formatNumber(x4 - left)} ${formatNumber(y4 - bottom)} l`,
            `${formatNumber(x3 - left)} ${formatNumber(y3 - bottom)} l`,
            'h', 'f',
        );
    }
}

function appendLineMarkupPaths(commands, markupType, quadPoints, left, bottom) {
    for (let index = 0; index < quadPoints.length; index += 8) {
        const [x1, y1, x2, y2, x3, y3, x4, y4] = quadPoints.slice(index, index + 8);
        const height = Math.max(Math.hypot(x1 - x3, y1 - y3), Math.hypot(x2 - x4, y2 - y4));
        commands.push(`${formatNumber(Math.min(height * .25, Math.max(0.5, height * 0.08)))} w`);
        if (markupType === 'Underline') {
            appendLine(commands, [x3 + .09 * (x1 - x3), y3 + .09 * (y1 - y3)], [x4 + .09 * (x2 - x4), y4 + .09 * (y2 - y4)], left, bottom);
        }
        else if (markupType === 'StrikeOut') {
            appendLine(commands, [(x1 + x3) / 2, (y1 + y3) / 2], [(x2 + x4) / 2, (y2 + y4) / 2], left, bottom);
        }
        else {
            appendSquiggle(commands, [x3 + .22 * (x1 - x3), y3 + .22 * (y1 - y3)], [x4 + .22 * (x2 - x4), y4 + .22 * (y2 - y4)], height, left, bottom);
        }
    }
}

function appendLine(commands, start, end, left, bottom) {
    commands.push(
        `${formatNumber(start[0] - left)} ${formatNumber(start[1] - bottom)} m`,
        `${formatNumber(end[0] - left)} ${formatNumber(end[1] - bottom)} l`,
        'S',
    );
}

function appendSquiggle(commands, start, end, height, left, bottom) {
    const dx = end[0] - start[0];
    const dy = end[1] - start[1];
    const length = Math.hypot(dx, dy);
    const segmentCount = Math.max(2, Math.ceil(length / Math.max(2, height * 0.35)));
    const normalX = length > 0 ? -dy / length : 0;
    const normalY = length > 0 ? dx / length : 1;
    const amplitude = Math.min(height * .15, Math.max(0.75, height * 0.12));
    commands.push(`${formatNumber(start[0] - left)} ${formatNumber(start[1] - bottom)} m`);
    for (let index = 1; index <= segmentCount; index += 1) {
        const progress = index / segmentCount;
        const offset = index === segmentCount ? 0 : (index % 2 === 0 ? -amplitude : amplitude);
        const x = start[0] + dx * progress + normalX * offset;
        const y = start[1] + dy * progress + normalY * offset;
        commands.push(`${formatNumber(x - left)} ${formatNumber(y - bottom)} l`);
    }
    commands.push('S');
}

function name(value) {
    return { kind: 'name', value };
}

function dict(entries) {
    return { kind: 'dict', entries };
}

function stream(data, entries) {
    return { kind: 'stream', dict: dict(entries), data };
}

function formatNumber(value) {
    return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6)));
}
