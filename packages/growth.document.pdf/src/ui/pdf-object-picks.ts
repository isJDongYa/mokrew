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
import { isList, isObject } from '@mokrew/contracts/field-values';
import { isMatrix } from '@mokrew/contracts/pdf-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pdfHitClips } from './pdf-path-hit.js';
import type { PdfHitClip, PdfHitShape } from './pdf-path-hit.js';

export type PdfPickBox = readonly [left: number, bottom: number, right: number, top: number];
type Matrix = readonly [number, number, number, number, number, number];
export type PdfObjectPick = {
  key: string;
  kind: 'path' | 'form' | 'image';
  value: Fields;
  bounds: PdfPickBox;
  originalBounds: PdfPickBox;
  clips: PdfHitClip[];
  order: number;
  transparent?: boolean;
};

function record(value: unknown): Fields {
  return isObject(value) ? value : {};
}
const list = (value: unknown) => isList(value) ? value.map(record) : [];
const number = (value: unknown) => typeof value === 'number' && Number.isFinite(value) ? value : 0;

function transform(value: unknown): Matrix | undefined {
  return isMatrix(value) ? value : undefined;
}

function intersect(a: PdfPickBox, b: PdfPickBox): PdfPickBox | undefined {
  const bounds: PdfPickBox = [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])];
  return bounds[2] > bounds[0] && bounds[3] > bounds[1] ? bounds : undefined;
}

function transformed(box: PdfPickBox, [a,b,c,d,e,f]: Matrix): PdfPickBox {
  const corners = [box[0], box[2]].flatMap(x => [box[1], box[3]].map(y => [a*x+c*y+e,b*x+d*y+f] as const));
  const xs = corners.map(([x]) => x), ys = corners.map(([,y]) => y);
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

function sourceKey(kind: 'path' | 'form', source: Fields): string {
  return [kind, source.streamObjectNumber, source.streamGenerationNumber, source.operatorIndex, source.paintOrder].join(':');
}

export function pdfObjectKey(kind: PdfObjectPick['kind'], source: Fields | undefined): string | undefined {
  if (!source) return;
  if (kind !== 'image') return sourceKey(kind, source);
  // One image resource can be drawn by several independent content operations.
  if (typeof source.occurrenceId === 'string') return 'image:' + source.occurrenceId;
  return typeof source.resourceId === 'string' ? 'image:' + source.resourceId : undefined;
}

export function pdfObjectPicks(content: Fields, shapes: PdfHitShape[], width: number, height: number): PdfObjectPick[] {
  const paper: PdfPickBox = [0,0,width,height];
  const shapesFound = shapes.flatMap(({local, clips, stroke, source, fill}): PdfObjectPick[] => {
    const kind = typeof source.formName === 'string' ? 'form' : 'path';
    if (!fill && !stroke) return [];
    const padding = stroke ? Math.max(.2, stroke.width / 2) : 0;
    const localBounds: PdfPickBox = [local.bounds[0]-padding, local.bounds[1]-padding, local.bounds[2]+padding, local.bounds[3]+padding];
    const originalBounds=transformed(localBounds,local.transform);
    let bounds = intersect(originalBounds,paper);
    for (const clip of clips) {
      if (!bounds) break;
      bounds = intersect(bounds, transformed(clip.bounds,clip.transform));
    }
    return bounds ? [{key:sourceKey(kind,source),kind,value:source,bounds,originalBounds,clips,order:number(source.paintOrder)}] : [];
  });
  const images = list(content.images).flatMap((image): PdfObjectPick[] => {
    const key = pdfObjectKey('image',image);
    const matrix = transform(image.transform);
    if (!key || !matrix || (image.inPageResources===false && !image.formPath) || image.hitClips===null) return [];
    const clips=pdfHitClips(image.hitClips) ?? [];
    const crop = record(image.editableCrop);
    const originalBounds=transformed([0,0,1,1],matrix);
    const local=transformed([number(crop.left),number(crop.bottom),1-number(crop.right),1-number(crop.top)],matrix);
    let bounds=intersect(local,paper);
    for (const clip of clips) if (bounds) bounds=intersect(bounds,transformed(clip.bounds,clip.transform));
    return bounds ? [{key,kind:'image',value:image,bounds,originalBounds,clips,order:number(image.paintOrder),transparent:image.opacity===0}] : [];
  });
  return [...shapesFound, ...images].sort((left,right)=>left.order-right.order);
}

export function containingPdfObjects(objects: readonly PdfObjectPick[], region: PdfPickBox): PdfObjectPick[] {
  return objects.filter(({bounds,transparent}) => !transparent && bounds[0] >= region[0] && bounds[1] >= region[1]
    && bounds[2] <= region[2] && bounds[3] <= region[3]);
}

export function updatePdfObjectSelection(previous: readonly PdfObjectPick[], candidates: readonly PdfObjectPick[], toggle: boolean): PdfObjectPick[] {
  if (!toggle) return [...candidates];
  const together=new Map(previous.map(item=>[item.key,item]));
  for (const candidate of candidates) {
    if (together.has(candidate.key)) together.delete(candidate.key);
    else together.set(candidate.key,candidate);
  }
  return [...together.values()];
}

export function nextPdfObject(objects: readonly PdfObjectPick[], selected: readonly PdfObjectPick[], direction: -1 | 1): PdfObjectPick | undefined {
  if (!objects.length) return;
  const active=objects.findIndex(item=>item.key===selected.at(-1)?.key);
  const index=active<0 ? direction===1 ? 0 : objects.length-1 : (active+direction+objects.length)%objects.length;
  return objects[index];
}
