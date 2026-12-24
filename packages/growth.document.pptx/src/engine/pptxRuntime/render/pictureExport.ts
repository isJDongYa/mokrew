/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { pictureExportNames } from '@mokrew/document/drawing/picture-export';
import { pictureRewrite } from '../presentation/pictureRewrite.js';
import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { PPTX_PICTURE_PAYLOAD_LIMIT, pptxSelectedPictureSource, resolvePptxPictureSelection } from '../ast/pictureBatch.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';

type Snapshot = Parameters<typeof resolvePptxPictureSelection>[0] & Parameters<typeof readPptxResourceBytes>[0];
type Request = Parameters<typeof resolvePptxPictureSelection>[1] & {
  picturePositions?: readonly {slideId:string;shapeId:string}[];
  format?: string; names?: string; prefix?:string; start?:number; interval?:number;
  adjustment?: Parameters<typeof pictureRewrite>[0];
};

export function exportPptxPictureSelection(ast: Snapshot, sourceEntries: ReadonlyMap<string, Uint8Array>, request: Request) {
  const positions = request.picturePositions;
  if (positions !== undefined && (!isList(request.picturePositions) || !positions.length || positions.length > 1000)) {
    throw new RangeError('Select between 1 and 1000 picture positions');
  }
  const seen = new Set<string>();
  const pictures = positions ? positions.map(position => {
    if (!position || typeof position.slideId !== 'string' || typeof position.shapeId !== 'string')
      throw new TypeError('Expected slide and picture identifiers');
    const { slideId, shapeId } = position;
    const key = JSON.stringify([slideId,shapeId]);
    if (seen.has(key)) throw new TypeError('Duplicate picture position');
    seen.add(key);
    const [picture] = resolvePptxPictureSelection(ast,{ slideId,shapeIds:[shapeId] });
    if (!picture) throw new Error('PPTX picture was not found: ' + shapeId);
    return picture;
  }) : resolvePptxPictureSelection(ast,request);
  const format = request.format ?? 'source';
  const filenames = pictureExportNames(pictures.map(picture => ({
    part: pptxSelectedPictureSource(picture).part, ...optionalField('name', picture.name),
  })), { format, ...optionalField('names', request.names), ...optionalField('prefix', request.prefix), ...optionalField('start', request.start), ...optionalField('interval', request.interval) });
  const rewrite = request.adjustment === undefined ? undefined : pictureRewrite(request.adjustment);
  if (rewrite && format !== 'image/png') throw new TypeError('Adjusted picture exports require PNG');
  const output = new Map<string, Uint8Array>();
  const members: { correction?: number; filename: string; mime: string; shapeId: string; resourceId: string; slideId?: string }[] = [];
  let budget = PPTX_PICTURE_PAYLOAD_LIMIT;
  for (const [index, picture] of pictures.entries()) {
    const { part, mime: originalMime } = pptxSelectedPictureSource(picture);
    const original = readPptxResourceBytes(ast, sourceEntries, part);
    if (!original) throw new Error('PPTX picture source is missing: ' + part);
    let bytes = original;
    let mime = originalMime;
    let correction: number | undefined;
    if (rewrite) {
      const result = rewrite(decodePptxStaticPicture(original, originalMime));
      bytes = encodePptxPicture(result.surface, 'image/png');
      mime = 'image/png';
      correction = result.correction;
    } else if (format !== 'source') {
      if (format !== 'image/jpeg' && format !== 'image/png' && format !== 'image/webp')
        throw new TypeError('Unsupported PPTX picture export format');
      const target = format;
      const image = decodePptxStaticPicture(original, originalMime);
      const canvas = pptxPictureCanvas(image.width, image.height);
      if (target === 'image/jpeg') {
        canvas.fillStyle = '#ffffff';
        canvas.fillRect(0, 0, image.width, image.height);
      }
      canvas.drawImage(image, 0, 0);
      bytes = encodePptxPicture(canvas, target);
      mime = target;
    }
    budget -= bytes.byteLength;
    if (budget < 0) throw new RangeError('The selected pictures are too large to export together');
    const filename = filenames[index];
    if (!filename) throw new Error('Missing picture export filename');
    output.set(filename, bytes);
    members.push({ ...(positions ? { ...optionalField('slideId', positions[index]?.slideId) } : {}), filename, mime, shapeId: picture.id, resourceId: part, ...(correction === undefined ? {} : { correction }) });
  }
  const only = members.length === 1 ? members[0] : undefined;
  const bytes = only ? output.get(only.filename) : writeOoxmlArchive(output);
  if (!bytes) throw new Error('Missing picture export data');
  return {
    filename: only?.filename ?? 'slide-pictures.zip', mime: only?.mime ?? 'application/zip',
    base64: Buffer.from(bytes).toString('base64'), members,
  };
}
