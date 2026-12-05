import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { PPTX_PICTURE_PAYLOAD_LIMIT, pptxSelectedPictureSource, resolvePptxPictureSelection } from '../ast/pictureBatch.js';
import type { PictureRasterMime } from '../ast/pictureBatch.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas, pptxRasterFormats } from '../presentation/pictureRaster.js';

type Snapshot = Parameters<typeof resolvePptxPictureSelection>[0] & Parameters<typeof readPptxResourceBytes>[0];
type Request = Parameters<typeof resolvePptxPictureSelection>[1] & Readonly<Record<string, unknown>>;

export function exportPptxPictureSelection(ast: Snapshot, sourceEntries: ReadonlyMap<string, Uint8Array>, request: Request) {
  const pictures = resolvePptxPictureSelection(ast, request);
  const format = request.format ?? 'source';
  const names = request.names ?? 'original';
  const prefix = typeof request.prefix === 'string' ? request.prefix : '';
  if (typeof format !== 'string' || format !== 'source' && !Object.hasOwn(pptxRasterFormats, format)) {
    throw new TypeError('Unsupported picture export format');
  }
  if (names !== 'original' && (names !== 'numbered' || !prefix.trim())) {
    throw new TypeError('Enter a prefix for the numbered image names');
  }
  const output = new Map<string, Uint8Array>();
  const filenames = new Set<string>();
  const members = [];
  let budget = PPTX_PICTURE_PAYLOAD_LIMIT;
  for (const [index, picture] of pictures.entries()) {
    const { part, mime: originalMime } = pptxSelectedPictureSource(picture);
    const original = readPptxResourceBytes(ast, sourceEntries, part);
    if (!original) throw new Error('PPTX picture source is missing: ' + part);
    let bytes = original;
    let mime = originalMime;
    let extension = part.match(/\.[a-z0-9]{1,8}$/iu)?.[0] ?? '';
    if (format !== 'source') {
      const target = format as PictureRasterMime;
      const image = decodePptxStaticPicture(original, originalMime);
      const canvas = pptxPictureCanvas(image.width, image.height);
      if (target === 'image/jpeg') {
        canvas.fillStyle = '#ffffff';
        canvas.fillRect(0, 0, image.width, image.height);
      }
      canvas.drawImage(image, 0, 0);
      bytes = encodePptxPicture(canvas, target);
      mime = target;
      extension = '.' + pptxRasterFormats[target];
    }
    budget -= bytes.byteLength;
    if (budget < 0) throw new RangeError('The selected pictures are too large to export together');
    const display = (picture.name ?? '').replace(/\.(?:png|jpe?g|gif|svg|bmp|tiff?|webp|emf|wmf)$/iu, '');
    const stem = names === 'numbered' ? safeName(prefix) + '-' + String(index + 1).padStart(2, '0') : safeName(display);
    let filename = stem + extension;
    for (let i = 2; filenames.has(filename.toLowerCase()); i++) filename = stem + '-' + i + extension;
    filenames.add(filename.toLowerCase());
    output.set(filename, bytes);
    members.push({ filename, mime, shapeId: picture.id, resourceId: part });
  }
  const only = members.length === 1 ? members[0] : undefined;
  const bytes = only ? output.get(only.filename)! : writeOoxmlArchive(output);
  return {
    filename: only?.filename ?? 'slide-pictures.zip', mime: only?.mime ?? 'application/zip',
    base64: Buffer.from(bytes).toString('base64'), members,
  };
}

function safeName(name: string) {
  const safe = name.normalize('NFC').replace(/[\x00-\x1f\x7f\/:*?"<>|]/gu, '_')
    .trim().replace(/^[.]+|[.\s]+$/gu, '').slice(0, 120);
  return !safe || /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu.test(safe) ? 'picture' : safe;
}
