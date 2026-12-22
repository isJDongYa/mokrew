import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { isDeepStrictEqual } from 'node:util';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { parseDrawing3d } from '../presentation/drawingModel.js';
import { firstChildInNamespace, insertBeforeNamedChildren, removeNode, validateColor } from '../presentation/editorXmlSupport.js';
type Syntax = Parameters<typeof freezePptxTextMarkup>[0];
type OoxmlElement = { kind: string; name: ReturnType<typeof ooxmlName>;
  attributes: { name: ReturnType<typeof ooxmlName>; value: string }[]; children: Syntax[] };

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

type Fields = Record<string, unknown>;
type Edit = { shapeId: string; aspect: 'format' | 'rotation' | 'lighting'; settings: Fields | null };
type Markup = Readonly<{ scene?: OoxmlElement; format?: OoxmlElement; styleIndex?: number }>;
type Shape = Readonly<{ type: string; pictureSources?: unknown; locks?: { noSelect?: boolean; noRot?: boolean }; drawing3dMarkup?: Markup }>;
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

export function editPptxDrawing3d(shape: Shape, profile: Profile, theme: unknown, command: Edit) {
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
  const nextScene = firstChildInNamespace(properties as OoxmlXmlElement, 'scene3d', profile.drawingml) as OoxmlElement | undefined;
  const nextFormat = firstChildInNamespace(properties as OoxmlXmlElement, 'sp3d', profile.drawingml) as OoxmlElement | undefined;
  if (isDeepStrictEqual(scene, nextScene) && isDeepStrictEqual(format, nextFormat)) return undefined;
  return Object.freeze({
    appearance3d: parseDrawing3d(properties as OoxmlXmlElement, theme as Parameters<typeof parseDrawing3d>[1], styleIndex),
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
  if (settings !== null && (!settings || typeof settings !== 'object' || Array.isArray(settings))) throw new TypeError('Invalid PPTX 3D settings');

  const name = (local: string) => ooxmlName('a',local,profile.drawingml);
  const attr = (node: OoxmlElement, key: string, value: string | number | undefined) =>
    setOoxmlAttribute(node,ooxmlName('',key,''),value === undefined ? undefined : String(value));
  const child = (parent: OoxmlElement, local: string) => firstChildInNamespace(parent as OoxmlXmlElement,local,profile.drawingml) as OoxmlElement | undefined;
  function ensure(parent: OoxmlElement, local: string, following: string[]): OoxmlElement {
    const existing = child(parent,local);
    if (existing) return existing;
    const node = ooxmlElement(name(local));
    insertBeforeNamedChildren(parent as OoxmlXmlElement,node,following);
    return node;
  }
  function namespace(node: OoxmlElement) {
    setOoxmlAttribute(node,ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns),profile.drawingml);
  }
  function setNumber(target: OoxmlElement, values: Fields, field: string, key: string, factor: number, min: number, max: number) {
    if (values[field] !== undefined) attr(target,key,Math.round(range(values[field],field,min,max)*factor));
  }
  function setRotation(parent: OoxmlElement, values: Fields) {
    if (!['latitude','longitude','revolution'].some(field => values[field] !== undefined)) return;
    const existing = child(parent,'rot');
    const rotation = existing ?? ensure(parent,'rot',['extLst']);
    for (const [field,key] of [['latitude','lat'],['longitude','lon'],['revolution','rev']] as const) {
      if (values[field] === undefined && existing) continue;
      const degrees = range(values[field] ?? 0,field,-360,360);
      attr(rotation,key,((Math.round(degrees*60000)%21600000)+21600000)%21600000);
    }
  }
  function replaceColor(parent: OoxmlElement, local: string, value: unknown) {
    if (value === undefined) return;
    const old = child(parent,local);
    if (old) removeNode(parent as OoxmlXmlElement,old as Parameters<typeof removeNode>[1]);
    if (value === null) return;
    const wrapper = ensure(parent,local,formatOrder.slice(formatOrder.indexOf(local)+1));
    const ink = ooxmlElement(name('srgbClr'));
    attr(ink,'val',validateColor(value as string).slice(1));
    wrapper.children.push(ink);
  }

  const existingScene = child(properties,'scene3d');
  if (aspect === 'format') {
    const old = child(properties,'sp3d');
    if (settings === null) {
      if (old) removeNode(properties as OoxmlXmlElement,old as Parameters<typeof removeNode>[1]);
    } else {
      const format = old ?? ensure(properties,'sp3d',['extLst']);
      namespace(format);
      setNumber(format,settings,'depth','z',12700,-1000,1000);
      setNumber(format,settings,'extrusion','extrusionH',12700,0,1000);
      setNumber(format,settings,'contourWidth','contourW',12700,0,1000);
      if (settings.material !== undefined) attr(format,'prstMaterial',choice(settings.material,materials,'3D material'));
      for (const [field, local] of [['bevelTop','bevelT'],['bevelBottom','bevelB']] as const) {
        const value = settings[field];
        const before = child(format,local);
        if (value === null && before) removeNode(format as OoxmlXmlElement,before as Parameters<typeof removeNode>[1]);
        if (value && typeof value === 'object' && !Array.isArray(value)) {
          const bevel = before ?? ensure(format,local,formatOrder.slice(formatOrder.indexOf(local)+1));
          const options = value as Fields;
          if (options.preset !== undefined) attr(bevel,'prst',choice(options.preset,bevels,'bevel'));
          setNumber(bevel,options,'width','w',12700,0,500);
          setNumber(bevel,options,'height','h',12700,0,500);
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
        if (rotation) removeNode(camera as OoxmlXmlElement,rotation as Parameters<typeof removeNode>[1]);
      } else {
        if (settings.preset !== undefined) attr(camera,'prst',choice(settings.preset,cameras,'camera'));
        setNumber(camera,settings,'fieldOfView','fov',60000,1,179);
        setNumber(camera,settings,'zoom','zoom',1000,1,400);
        setRotation(camera,settings);
      }
    } else if (settings === null) {
      attr(light,'rig','threePt');
      attr(light,'dir','t');
      const rotation = child(light,'rot');
      if (rotation) removeNode(light as OoxmlXmlElement,rotation as Parameters<typeof removeNode>[1]);
    } else {
      if (settings.rig !== undefined) attr(light,'rig',choice(settings.rig,lightRigs,'light rig'));
      if (settings.direction !== undefined) attr(light,'dir',choice(settings.direction,lightDirections,'light direction'));
      setRotation(light,settings);
    }
  }
}
