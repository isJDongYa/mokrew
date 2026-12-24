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
export type PptxModel3dSource = Readonly<{
  relationshipId: string;
  relationshipType?: string;
  targetMode?: string;
  target?: string;
  partPath?: string;
  contentType?: string;
  byteLength?: number;
  resourceId?: string;
  validRelationship: boolean;
}>;

type SourceChoices = Readonly<{ embedded?: PptxModel3dSource; linked?: PptxModel3dSource }>;

export type PptxModel3d = Readonly<{
  drawingId?: string;
  pairedDrawing?: boolean;
  display?: Readonly<{
    camera?: Readonly<Record<string, unknown>>;
    transform?: Readonly<Record<string, unknown>>;
    viewport?: Readonly<Record<string, unknown>>;
    lightCount?: number;
    lighting?: readonly Readonly<Record<string, unknown>>[];
  }>;
  primaryDrawingId?: string;
  relationshipId?: string;
  relationshipType?: string;
  targetMode?: string;
  partPath?: string;
  contentType?: string;
  byteLength?: number;
  externalTarget?: string;
  resourceId?: string;
  sources: SourceChoices;
  attribution?: PptxModel3dSource;
  posterFrame?: ModelAnimationReference & Readonly<{ frame: number }>;
  embeddedAnimation?: ModelAnimationReference & Readonly<{ properties?: Readonly<Record<string, string>> }>;
  raster?: Readonly<{
    relationshipId?: string;
    partPath?: string;
    mimeType?: string;
    renderer?: string;
    rendererVersion?: string;
    resourceId?: string;
    sources: SourceChoices;
  }>;
}>;

type ModelAnimationReference = Readonly<{
  animationId: number;
  status: 'missing-model' | 'missing-clip' | 'unknown' | 'matched';
  clipName?: string;
}>;

export function modelPerspective(model?: PptxModel3d) {
  const camera = model?.display?.camera;
  if (!model?.pairedDrawing || !model.primaryDrawingId || !model.sources.embedded?.validRelationship ||
    !model.resourceId || !camera?.perspective || camera.orthographic) return;
  const value = (camera.perspective as {fov?:string}).fov;
  if (!value || !/^\d+$/u.test(value)) return;
  const angle = Number(value) / 60_000;
  if (angle > 0 && angle < 180) return angle;
}

export function withModelFieldOfView(model: PptxModel3d, settings: {fieldOfView?:number}) {
  const previous = modelPerspective(model);
  if (previous === undefined || !model.display?.camera) throw new Error('PPTX camera requires an unambiguous embedded perspective model');
  if (!settings || Object.keys(settings).length !== 1 || typeof settings.fieldOfView !== 'number'
    || !Number.isFinite(settings.fieldOfView)) throw new TypeError('Expected a single numeric model fieldOfView');
  const units = Math.round(settings.fieldOfView * 60_000);
  if (units <= 0 || units >= 180 * 60_000) throw new RangeError('PPTX model fieldOfView must be between 0 and 180 degrees');
  if (units === Math.round(previous * 60_000)) return model;
  const camera = model.display.camera;
  const perspective = Object.freeze({ fov: String(units) });
  const display = Object.freeze({ ...model.display, camera:Object.freeze({ ...camera, perspective }) });
  return Object.freeze({ ...model, display });
}

// A paired p:pic and the raster embedded under am3d:model3d are distinct
// relationships. Project a usable picture without rewriting either binding
// or requesting a linked model from outside the package.
export function staticModelPreview(model: PptxModel3d, picture: unknown) {
  const source = model.resourceId ? 'embedded' : model.externalTarget ? 'external' : 'missing';
  const primary = typeof picture === 'string' && picture ? picture : undefined;
  const raster = model.raster?.resourceId;
  const image = primary ?? raster;
  return {
    source,
    preview: primary ? 'fallback-picture' : raster ? 'model-raster' : 'unavailable',
    previewResourceId: image,
    issues: [
      ...(!primary ? [image ? 'missing-model-picture' : 'missing-model-preview'] : []),
      ...(source === 'missing' ? ['missing-model'] : []),
    ],
  };
}
