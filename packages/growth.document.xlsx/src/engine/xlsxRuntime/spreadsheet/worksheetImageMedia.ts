import { readXlsxPackageGraph, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { allocateXlsxRelationshipId } from './metadataPackage.js';

const raster = new Map([
    ['image/png', { extension: 'png', signature: /^89504e470d0a1a0a/u }],
    ['image/jpeg', { extension: 'jpg', signature: /^ffd8ff/u }],
    ['image/gif', { extension: 'gif', signature: /^47494638(?:3761|3961)/u }],
]);
const maxImageBytes = 50 * 1024 * 1024;
type Media = { mimeType: unknown; dataBase64: unknown };
type Profile = { documentRelationships: string };

export function storeWorksheetImage(entries: Map<string, Uint8Array>, workbookPart: string, media: Media): string {
    const format = typeof media.mimeType === 'string' ? raster.get(media.mimeType) : undefined;
    const encoded = media.dataBase64;
    if (!format || typeof encoded !== 'string' || encoded.length > Math.ceil(maxImageBytes / 3) * 4
        || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(encoded))
        throw new TypeError('XLSX picture requires PNG, JPEG or GIF data');
    const bytes = Buffer.from(encoded, 'base64');
    if (!bytes.length || bytes.length > maxImageBytes) throw new RangeError('XLSX picture must contain 1 byte to 50 MiB');
    if (!format.signature.test(bytes.subarray(0, 8).toString('hex'))) throw new TypeError('XLSX picture content does not match its format');
    const directory = posix.join(posix.dirname(workbookPart), 'media');
    let index = 1;
    const candidate = () => posix.join(directory, 'image' + index + '.' + format.extension);
    while (entries.has(candidate())) index++;
    const part = candidate();
    entries.set(part, bytes);
    updateOoxmlContentTypes(entries, { overrides: { [part]: String(media.mimeType) } }, xlsxPartDrafts(entries));
    return part;
}

export function linkWorksheetImage(entries: Map<string, Uint8Array>, owner: string, mediaPart: string, profile: Profile): string {
    const relationships = readXlsxPackageGraph(entries).relationshipSets.find(set => set.sourcePart === owner)?.relationships ?? [];
    const id: string = allocateXlsxRelationshipId(relationships.map((item: { id: string }) => item.id), 'rIdImage');
    updateOoxmlRelationships(entries, owner, { upsert: [{ id, type: profile.documentRelationships + '/image',
        target: posix.relative(posix.dirname(owner), mediaPart), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    return id;
}
