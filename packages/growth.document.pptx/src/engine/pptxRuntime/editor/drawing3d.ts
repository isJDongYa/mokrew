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
import { isObject } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { isDeepStrictEqual } from 'node:util';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { parseDrawing3d } from '../presentation/drawingModel.js';
import { firstChildInNamespace, insertBeforeNamedChildren, removeNode, validateColor } from '../presentation/editorXmlSupport.js';
type OoxmlElement = OoxmlXmlElement;

const materials = new Set('legacyMatte legacyPlastic legacyMetal legacyWireframe matte plastic metal warmMatte translucentPowder powder dkEdge softEdge clear flat softmetal'.split(' '));
const bevels = new Set('relaxedInset circle slope cross angle softRound convex coolSlant divot riblet hardEdge artDeco'.split(' '));
const lightRigs = new Set('legacyFlat1 legacyFlat2 legacyFlat3 legacyFlat4 legacyNormal1 legacyNormal2 legacyNormal3 legacyNormal4 legacyHarsh1 legacyHarsh2 legacyHarsh3 legacyHarsh4 threePt balanced soft harsh flood contrasting morning sunrise sunset chilly freezing flat twoPt glow brightRoom'.split(' '));
const lightDirections = new Set('tl t tr l r bl b br'.split(' '));
const around = ['TopLeft','Top','TopRight','Left','Front','Right','BottomLeft','Bottom','BottomRight'];
const cameras = new Set([
  ...['legacyOblique','legacyPerspective','oblique'].flatMap(prefix =>
    around.filter(face => prefix !== 'oblique' || face !== 'Front').map(face => prefix + face)),
  ...['Top','Bottom','Left','Right'].flatMap(side => ['Up','Down'].map(direction => 'isometric' + side + direction)),
  ...[[1,'Top'],[2,'Top'],[3,'Bottom'],[4,'Bottom']].flatMap(([axis,side]) =>
    ['Left','Right',side].map(face => 'isometricOffAxis' + axis + face)),
  ...['Front','Left','Right','Above','Below','AboveLeftFacing','AboveRightFacing','ContrastingLeftFacing',
    'ContrastingRightFacing','HeroicLeftFacing','HeroicRightFacing','HeroicExtremeLeftFacing',
    'HeroicExtremeRightFacing','Relaxed','RelaxedModerately'].map(value => 'perspective' + value),
  'orthographicFront',
]);

type Edit = ReturnType<typeof import('./commandInputs.js').readDrawing3d>;
type Shape = Pick<import('../presentationTypes.js').PresentationDrawing, 'type' | 'pictureSources' | 'locks' | 'drawing3dMarkup'>;
type Rotation = Pick<NonNullable<Extract<Edit, { aspect: 'rotation' }>['settings']>, 'latitude' | 'longitude' | 'revolution'>;
type Profile = Readonly<{ drawingml: string; presentationml: string }>;
const formatOrder = ['bevelT','bevelB','extrusionClr','contourClr','extLst'];

function range(value: unknown, label: string, min: number, max: number): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) {
    throw new RangeError('PPTX ' + label + ' must be between ' + min + ' and ' + max);
  }
  return value;
}

function choice(value: unknown, values: Set<string>, label: string): string {
  if (typeof value !== 'string' || !values.has(value)) throw new TypeError('Unsupported PPTX ' + label);
  return value;
}

export function editPptxDrawing3d(shape: Shape, profile: Profile, theme: Parameters<typeof parseDrawing3d>[1], command: Edit) {
  const picture = shape.type === 'image' && shape.pictureSources;
  if (shape.type !== 'shape' && !picture) throw new TypeError('PPTX 3D editing requires a drawing shape or still picture');
  if (shape.locks?.noSelect) throw new Error(`PPTX drawing 3D properties is locked for shape ${command.shapeId} (noSelect)`);
  if (command.aspect === 'rotation' && shape.locks?.noRot) {
    throw new Error(`PPTX drawing 3D rotation is locked for shape ${command.shapeId} (noRot)`);
  }
  const { scene, format, styleIndex } = shape.drawing3dMarkup ?? {};
  const properties: OoxmlElement = ooxmlElement(ooxmlName('p', 'spPr', profile.presentationml));
  if (scene) properties.children.push(cloneOoxmlNode(scene));
  if (format) properties.children.push(cloneOoxmlNode(format));
  patchDrawing3d(properties, profile, command);
  const nextScene = firstChildInNamespace(properties, 'scene3d', profile.drawingml);
  const nextFormat = firstChildInNamespace(properties, 'sp3d', profile.drawingml);
  if (isDeepStrictEqual(scene, nextScene) && isDeepStrictEqual(format, nextFormat)) return undefined;
  return Object.freeze({
    appearance3d: parseDrawing3d(properties, theme, styleIndex),
    drawing3dMarkup: Object.freeze({
      ...(styleIndex ? { styleIndex } : {}),
      ...(nextScene ? { scene: freezePptxTextMarkup(nextScene) } : {}),
      ...(nextFormat ? { format: freezePptxTextMarkup(nextFormat) } : {}),
    }),
  });
}

function patchDrawing3d(properties: OoxmlElement, profile: Profile, command: Edit): void {
  const { aspect, settings } = command;
  if (!['format','rotation','lighting'].includes(aspect)) throw new TypeError('Unsupported PPTX 3D property');
  if (settings !== null && !isObject(settings)) throw new TypeError('Invalid PPTX 3D settings');

  const name = (local: string) => ooxmlName('a',local,profile.drawingml);
  const attr = (node: OoxmlElement, key: string, value: string | number | undefined) =>
    setOoxmlAttribute(node,ooxmlName('',key,''),value === undefined ? undefined : String(value));
  const child = (parent: OoxmlElement, local: string) => firstChildInNamespace(parent,local,profile.drawingml);
  function ensure(parent: OoxmlElement, local: string, following: string[]): OoxmlElement {
    const existing = child(parent,local);
    if (existing) return existing;
    const node = ooxmlElement(name(local));
    insertBeforeNamedChildren(parent,node,following);
    return node;
  }
  function namespace(node: OoxmlElement) {
    setOoxmlAttribute(node,ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns),profile.drawingml);
  }
  function setNumber(target: OoxmlElement, value: number | undefined, field: string, key: string, factor: number, min: number, max: number) {
    if (value !== undefined) attr(target,key,Math.round(range(value,field,min,max)*factor));
  }
  function setRotation(parent: OoxmlElement, values: Rotation) {
    if (values.latitude === undefined && values.longitude === undefined && values.revolution === undefined) return;
    const existing = child(parent,'rot');
    const rotation = existing ?? ensure(parent,'rot',['extLst']);
    for (const [field,key] of [['latitude','lat'],['longitude','lon'],['revolution','rev']] as const) {
      if (values[field] === undefined && existing) continue;
      const degrees = range(values[field] ?? 0,field,-360,360);
      attr(rotation,key,((Math.round(degrees*60000)%21600000)+21600000)%21600000);
    }
  }
  function replaceColor(parent: OoxmlElement, local: string, value: string | null | undefined) {
    if (value === undefined) return;
    const old = child(parent,local);
    if (old) removeNode(parent,old);
    if (value === null) return;
    const wrapper = ensure(parent,local,formatOrder.slice(formatOrder.indexOf(local)+1));
    const ink = ooxmlElement(name('srgbClr'));
    if (typeof value !== 'string') throw new TypeError('PPTX color must be a string');
    attr(ink,'val',validateColor(value).slice(1));
    wrapper.children.push(ink);
  }

  const existingScene = child(properties,'scene3d');
  if (aspect === 'format') {
    const old = child(properties,'sp3d');
    if (settings === null) {
      if (old) removeNode(properties,old);
    } else {
      const format = old ?? ensure(properties,'sp3d',['extLst']);
      namespace(format);
      setNumber(format,settings.depth,'depth','z',12700,-1000,1000);
      setNumber(format,settings.extrusion,'extrusion','extrusionH',12700,0,1000);
      setNumber(format,settings.contourWidth,'contourWidth','contourW',12700,0,1000);
      if (settings.material !== undefined) attr(format,'prstMaterial',choice(settings.material,materials,'3D material'));
      for (const [field, local] of [['bevelTop','bevelT'],['bevelBottom','bevelB']] as const) {
        const value = settings[field];
        const before = child(format,local);
        if (value === null && before) removeNode(format,before);
        if (isObject(value)) {
          const bevel = before ?? ensure(format,local,formatOrder.slice(formatOrder.indexOf(local)+1));
          const options = value;
          if (options.preset !== undefined) attr(bevel,'prst',choice(options.preset,bevels,'bevel'));
          setNumber(bevel,options.width,'width','w',12700,0,500);
          setNumber(bevel,options.height,'height','h',12700,0,500);
        } else if (value !== undefined && value !== null) throw new TypeError('Invalid PPTX bevel');
      }
      replaceColor(format,'extrusionClr',settings.extrusionColor);
      replaceColor(format,'contourClr',settings.contourColor);
    }
  } else if (existingScene || settings !== null) {
    const scene = existingScene ?? ensure(properties,'scene3d',['sp3d','extLst']);
    namespace(scene);
    let camera = child(scene,'camera');
    if (!camera) {
      camera = ensure(scene,'camera',['lightRig','backdrop','extLst']);
      attr(camera,'prst','orthographicFront');
    }
    let light = child(scene,'lightRig');
    if (!light) {
      light = ensure(scene,'lightRig',['backdrop','extLst']);
      attr(light,'rig','threePt');
      attr(light,'dir','t');
    }
    if (aspect === 'rotation') {
      if (settings === null) {
        attr(camera,'prst','orthographicFront');
        attr(camera,'fov',undefined);
        attr(camera,'zoom',undefined);
        const rotation = child(camera,'rot');
        if (rotation) removeNode(camera,rotation);
      } else {
        if (settings.preset !== undefined) attr(camera,'prst',choice(settings.preset,cameras,'camera'));
        setNumber(camera,settings.fieldOfView,'fieldOfView','fov',60000,1,179);
        setNumber(camera,settings.zoom,'zoom','zoom',1000,1,400);
        setRotation(camera,settings);
      }
    } else if (settings === null) {
      attr(light,'rig','threePt');
      attr(light,'dir','t');
      const rotation = child(light,'rot');
      if (rotation) removeNode(light,rotation);
    } else {
      if (settings.rig !== undefined) attr(light,'rig',choice(settings.rig,lightRigs,'light rig'));
      if (settings.direction !== undefined) attr(light,'dir',choice(settings.direction,lightDirections,'light direction'));
      setRotation(light,settings);
    }
  }
}
