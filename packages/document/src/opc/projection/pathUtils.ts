// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/projection/pathUtils.mjs
import * as path from 'node:path';
export function stripUtf8Bom(value) { return value.charCodeAt(0) === 0xfeff ? value.slice(1) : value; }
export function parsePositiveInteger(value) {
    if (!value)
        return null;
    const parsed = Number.parseInt(value, 10);
    return Number.isFinite(parsed) && parsed >= 0 ? parsed : null;
}
export function normalizePartPath(partPath) {
    const normalized = path.posix.normalize(partPath.replace(/\\/g, '/').replace(/^\/+/, ''));
    if (!normalized || normalized === '.' || normalized.startsWith('../') || normalized === '..') {
        return '';
    }
    return normalized;
}
export function getMimeTypeByPartPath(partPath) {
    const ext = path.extname(partPath).toLowerCase();
    if (ext === '.png')
        return 'image/png';
    if (ext === '.jpg' || ext === '.jpeg')
        return 'image/jpeg';
    if (ext === '.gif')
        return 'image/gif';
    if (ext === '.bmp')
        return 'image/bmp';
    if (ext === '.webp')
        return 'image/webp';
    if (ext === '.svg')
        return 'image/svg+xml';
    if (ext === '.tif' || ext === '.tiff')
        return 'image/tiff';
    if (ext === '.mp4' || ext === '.m4v')
        return 'video/mp4';
    if (ext === '.webm')
        return 'video/webm';
    if (ext === '.ogv')
        return 'video/ogg';
    if (ext === '.mp3')
        return 'audio/mpeg';
    if (ext === '.m4a')
        return 'audio/mp4';
    if (ext === '.wav')
        return 'audio/wav';
    if (ext === '.oga' || ext === '.ogg')
        return 'audio/ogg';
    return 'application/octet-stream';
}
