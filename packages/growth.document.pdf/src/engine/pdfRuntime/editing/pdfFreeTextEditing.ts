// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfFreeTextEditing.mjs
export function validatePdfFreeTextCommand(command, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'];
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF FreeText geometry requires finite x, y, width, and height');
        }
        if (command.width <= 0 || command.height <= 0) {
            throw new RangeError('PDF FreeText size must be positive');
        }
    }
    if (!update || command.text !== undefined) validateFreeText(command.text);
    if (command.fontSize !== undefined && (!Number.isFinite(command.fontSize) || command.fontSize <= 0)) {
        throw new RangeError('PDF FreeText fontSize must be positive');
    }
    if (command.color !== undefined) validateRgb(command.color, 'color');
    if (command.fillColor !== undefined) validateRgb(command.fillColor, 'fillColor');
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF FreeText opacity must be a number from 0 through 1');
    }
    if (update && !hasGeometry && command.text === undefined && command.fontSize === undefined
        && command.color === undefined && command.fillColor === undefined && command.opacity === undefined) {
        throw new TypeError('PDF FreeText update must change geometry, text, fontSize, color, fillColor, or opacity');
    }
}

export function pdfFreeTextRect(command, fallback) {
    if (command.x !== undefined) return [command.x, command.y, command.x + command.width, command.y + command.height];
    if (!Array.isArray(fallback) || fallback.length !== 4) throw new Error('PDF FreeText annotation has no editable Rect');
    return [...fallback];
}

export function pdfFreeTextStyle(command, entries = {}) {
    const rect = pdfFreeTextRect(command, entries.Rect);
    return Object.freeze({
        rect,
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        fontSize: command.fontSize ?? parseDefaultAppearanceFontSize(entries.DA) ?? 12,
        color: command.color ?? rgb(entries.C, [0, 0, 0]),
        fillColor: command.fillColor ?? rgb(entries.IC, [1, 1, 1]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
    });
}

export function pdfFreeTextDefaultAppearance(style) {
    return `/Helv ${formatNumber(style.fontSize)} Tf ${style.color.map(formatNumber).join(' ')} rg`;
}

export function createPdfFreeTextAppearanceStream(style) {
    const width = style.rect[2] - style.rect[0];
    const height = style.rect[3] - style.rect[1];
    const commands = [
        'q', '/GS0 gs', `${style.fillColor.map(formatNumber).join(' ')} rg`,
        `0 0 ${formatNumber(width)} ${formatNumber(height)} re`, 'f',
        `${style.color.map(formatNumber).join(' ')} RG`, '1 w',
        `0.5 0.5 ${formatNumber(Math.max(0, width - 1))} ${formatNumber(Math.max(0, height - 1))} re`, 'S',
        'BT', `/Helv ${formatNumber(style.fontSize)} Tf`, `${style.color.map(formatNumber).join(' ')} rg`,
    ];
    const lines = style.text.split(/\r\n?|\n/u);
    const lineHeight = style.fontSize * 1.2;
    const startY = Math.max(style.fontSize * 0.25, height - style.fontSize * 1.15);
    for (const [index, line] of lines.entries()) {
        commands.push(`1 0 0 1 4 ${formatNumber(startY - index * lineHeight)} Tm`, `(${escapeLiteralString(line)}) Tj`);
    }
    commands.push('ET', 'Q');
    return stream(Buffer.from(commands.join('\n'), 'latin1'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, width, height],
        Resources: dict({
            Font: dict({ Helv: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }) }),
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), ca: style.opacity, CA: style.opacity }) }),
        }),
    });
}

function validateFreeText(value) {
    if (typeof value !== 'string' || value.length === 0) throw new TypeError('PDF FreeText text must not be empty');
    if (!/^[\u0000-\u00ff]*$/u.test(value)) throw new Error('PDF FreeText outside Latin-1 requires an explicit embedded font');
}

function validateRgb(value, nameValue) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError(`PDF FreeText ${nameValue} must contain three numbers from 0 through 1`);
    }
}

function parseDefaultAppearanceFontSize(value) {
    if (typeof value !== 'string') return undefined;
    const match = /(?:^|\s)(?:\/[A-Za-z0-9#]+\s+)?([+-]?(?:\d+\.?\d*|\.\d+))\s+Tf(?:\s|$)/u.exec(value);
    const result = Number(match?.[1]);
    return Number.isFinite(result) && result > 0 ? result : undefined;
}

function rgb(value, fallback) {
    return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite) ? [...value] : [...fallback];
}

function escapeLiteralString(value) {
    return value.replaceAll('\\', '\\\\').replaceAll('(', '\\(').replaceAll(')', '\\)');
}

function name(value) { return { kind: 'name', value }; }
function dict(entries) { return { kind: 'dict', entries }; }
function stream(data, entries) { return { kind: 'stream', dict: dict(entries), data }; }
function formatNumber(value) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
