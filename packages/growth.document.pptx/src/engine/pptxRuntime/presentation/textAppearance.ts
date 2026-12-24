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
import type { PresentationNamespaces, PresentationTheme, TextScene, TextStyle } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { attribute, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren, removeNode, validateColor } from './editorXmlSupport.js';
import { pptxDrawingEffectElement } from './pictureShapeEffects.js';

const effectOrder = ['blur', 'fillOverlay', 'glow', 'innerShdw', 'outerShdw', 'prstShdw', 'reflection', 'softEdge'];
const editableEffects = new Set(['glow', 'innerShdw', 'outerShdw', 'reflection']);
const materials = ['matte', 'plastic', 'metal', 'warmMatte', 'flat', 'softmetal'];
const bevels = ['circle', 'angle', 'relaxedInset', 'cross', 'coolSlant', 'softRound', 'convex', 'divot', 'riblet', 'hardEdge', 'artDeco', 'slope'];
const cameras = ['orthographicFront', 'perspectiveFront', 'perspectiveRelaxed', 'perspectiveRelaxedModerately'];
const plain = (key: string, value: unknown) => ({ name: ooxmlName('', key, ''), value: String(value) });
const create = (profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, name: string, props: Record<string, unknown> = {}, children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml),
  [{ name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
    ...Object.entries(props).map(([key, value]) => plain(key, value))], children);
const child = (root: OoxmlXmlElement | undefined, name: string, profile: Pick<PresentationNamespaces, 'drawingml'>) => firstChildInNamespace(root, name, profile.drawingml);

export function patchPptxTextEffect(properties: OoxmlXmlElement, change: TextStyle['textEffect'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, following: string[]) {
  if (change?.kind === 'clear' && change.settings === null) {
    for (const kind of editableEffects) patchPptxTextEffect(properties,{kind,settings:null},profile,following);
    return;
  }
  if (!change || !editableEffects.has(change.kind)) throw new TypeError('Unsupported PPTX text effect');
  if (child(properties, 'effectDag', profile)) throw new Error('PPTX text uses a complex effect container');
  let group = child(properties, 'effectLst', profile);
  const previous = child(group, change.kind, profile);
  if (change.settings === null) {
    if (previous) removeNode(group, previous);
    return;
  }
  if (!change.settings || typeof change.settings !== 'object') throw new TypeError('PPTX text effect settings are required');
  const next = pptxDrawingEffectElement(change.kind, change.settings, profile);
  if (!group) {
    group = create(profile, 'effectLst');
    insertBeforeNamedChildren(properties, group, following);
  }
  if (previous) group.children.splice(group.children.indexOf(previous), 1, next);
  else insertBeforeNamedChildren(group, next, effectOrder.slice(effectOrder.indexOf(change.kind) + 1));
}

export function pptxTextEffectList(effects: TextStyle['textEffects'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!isList(effects)) return;
  const list: NonNullable<TextStyle['textEffects']> = effects;
  const known = effectOrder.filter(kind => editableEffects.has(kind)).flatMap(kind => {
    const effect = list.find(item => item.type === kind);
    return effect ? [pptxDrawingEffectElement(kind, {
      radius: effect.radius ?? 0, distance: effect.distance ?? 0, direction: effect.direction ?? 45,
      color: effect.color ?? '#000000', ...optionalField('opacity', effect.type === 'reflection' ? effect.startOpacity : 100 - (effect.transparency ?? 0)),
      ...(effect.type === 'reflection' ? { extent: Math.max(1, effect.endPosition ?? 100) } : {}),
    }, profile)] : [];
  });
  return create(profile, 'effectLst', {}, known);
}

function checked(value: number | undefined, min: number, max: number, label: string) {
  if (value === undefined || !Number.isFinite(value) || value < min || value > max) throw new RangeError(`PPTX ${label} must be between ${min} and ${max}`);
  return value;
}

export function patchPptxTextScene(layout: OoxmlXmlElement, field: string, value: TextScene | null | undefined, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const isCamera = field === 'textRotation3d';
  const name = isCamera ? 'scene3d' : 'sp3d';
  const current = child(layout, name, profile);
  if (value === null) { if (current) removeNode(layout, current); return Boolean(current); }
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX Text 3D settings must be an object');
  if (isCamera) {
    if (!value.camera || !cameras.includes(value.camera)) throw new TypeError('Unsupported PPTX 3D text camera');
    const normalize = (key: 'x' | 'y' | 'z') => Math.round((checked(value[key], -360, 360, 'camera rotation') + 360) % 360 * 60_000);
    const roll = create(profile, 'rot', { lat: normalize('x'), lon: normalize('y'), rev: normalize('z') });
    const camera = create(profile, 'camera', { prst: value.camera,
      ...(value.camera.startsWith('perspective') ? { fov: Math.round(60_000 * checked(value.fieldOfView ?? 45, 1, 150, 'field of view')) } : {}),
    }, [roll]);
    const existing = child(current, 'camera', profile);
    if (current && existing) current.children.splice(current.children.indexOf(existing), 1, camera);
    else {
      const scene = create(profile, 'scene3d', {}, [camera, create(profile, 'lightRig', { rig: 'threePt', dir: 't' })]);
      if (current) layout.children.splice(layout.children.indexOf(current), 1, scene);
      else insertBeforeNamedChildren(layout, scene, ['sp3d', 'flatTx', 'extLst']);
    }
    return true;
  }
  const points = (part: number | undefined, label: string) => Math.round(checked(part, 0, 200, label) * 12_700);
  if (!value.material || !materials.includes(value.material)) throw new TypeError('Unsupported PPTX 3D text material');
  if (current && Object.keys(value).length === 1) {
    if (attribute(current,'prstMaterial') === value.material) return false;
    setOoxmlAttribute(current,ooxmlName('', 'prstMaterial', ''),value.material);
    return true;
  }
  const extrusion = create(profile, 'sp3d', {
    extrusionH: points(value.depth, 'text extrusion depth'), contourW: points(value.contour, 'text contour width'),
    prstMaterial: value.material,
  });
  const bevel = (item: TextScene['topBevel'], tag: string) => {
    if (!item || !bevels.includes(item.preset)) return;
    return create(profile, tag, { prst: item.preset, w: points(item.width, 'bevel width'), h: points(item.height, 'bevel height') });
  };
  const color = (hex: string | undefined, tag: string) => create(profile, tag, {}, [create(profile, 'srgbClr', { val: validateColor(hex).slice(1) })]);
  const extension = child(current, 'extLst', profile);
  extrusion.children.push(...[bevel(value.topBevel, 'bevelT'), bevel(value.bottomBevel, 'bevelB'),
    color(value.extrusionColor, 'extrusionClr'), color(value.contourColor, 'contourClr'), extension].filter(node => node !== undefined));
  const previousZ = attribute(current, 'z');
  if (previousZ !== undefined) setOoxmlAttribute(extrusion, ooxmlName('', 'z', ''), previousZ);
  const previous = current ?? child(layout, 'flatTx', profile);
  if (previous) layout.children.splice(layout.children.indexOf(previous), 1, extrusion);
  else insertBeforeNamedChildren(layout, extrusion, ['extLst']);
  return true;
}

export function projectPptxTextScene(layout: OoxmlXmlElement | undefined, theme: PresentationTheme | undefined, profile: Pick<PresentationNamespaces, 'drawingml'>, formatColor: (node: OoxmlXmlElement | undefined, theme: PresentationTheme | undefined) => {color?: string},
  asPoint: (raw: string | undefined) => number | undefined, asAngle: (raw: string | undefined) => number | undefined) {
  const choose = (root: OoxmlXmlElement | undefined, key: string) => child(root, key, profile);
  const camera = choose(choose(layout, 'scene3d'), 'camera');
  const rotation = choose(camera, 'rot');
  const extrusion = choose(layout, 'sp3d');
  const bevel = (name: string) => {
    const node = choose(extrusion, name);
    return node && Object.freeze({ preset: attribute(node, 'prst') ?? 'circle', width: asPoint(attribute(node, 'w')) ?? 6,
      height: asPoint(attribute(node, 'h')) ?? 6 });
  };
  const color = (name: string) => formatColor(elementChildrenInNamespace(choose(extrusion, name), undefined, profile.drawingml)[0], theme).color;
  const signed = (key: string) => {
    const degrees = asAngle(attribute(rotation, key)) ?? 0;
    return degrees > 180 ? degrees - 360 : degrees;
  };
  return {
    textRotation3d: camera && !choose(layout, 'flatTx') ? Object.freeze({ camera: attribute(camera, 'prst'),
      x: signed('lat'), y: signed('lon'), z: signed('rev'), fieldOfView: asAngle(attribute(camera, 'fov')) }) : undefined,
    textFormat3d: extrusion ? Object.freeze({ depth: asPoint(attribute(extrusion, 'extrusionH')) ?? 0,
      contour: asPoint(attribute(extrusion, 'contourW')) ?? 0, material: attribute(extrusion, 'prstMaterial') ?? 'warmMatte',
      extrusionColor: color('extrusionClr'), contourColor: color('contourClr'), topBevel: bevel('bevelT'), bottomBevel: bevel('bevelB') }) : undefined,
  };
}
