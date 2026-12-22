import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { guideSettingsExtension, guideSettingsNamespace } from '../ast/guideMetadata.js';
import { parsePptxUniversalMeasure } from './coordinates.js';
import { parsePptxColorNode } from './drawingModel.js';

type XmlName = ReturnType<typeof ooxmlName>;
type XmlAttribute = { name: XmlName; value: string };
type XmlElement = { kind: 'element'; name: XmlName; attributes: XmlAttribute[]; children: unknown[] };
const createElement = ooxmlElement as unknown as (name: XmlName, attributes?: XmlAttribute[], children?: unknown[]) => XmlElement;
type Theme = Parameters<typeof parsePptxColorNode>[1];
type Orientation = 'horizontal' | 'vertical';
export type PptxSlideGuide = {
  orientation: Orientation;
  position: number;
  id?: number;
  name?: string;
  userDrawn?: boolean;
  color?: string;
  transparency?: number;
  colorSourceId?: number;
  locked?: true;
};

// MS-PPTX 2.2.11 associates two independent lists with p:presentation.
const slideList = { uri: '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}', name: 'sldGuideLst' };
export const notesList = { uri: '{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}', name: 'notesGuideLst' };
const extendedNamespace = OOXML_NAMESPACE.powerpoint2012;
const step = 12_700 / 8;
const maxGuideId = 0xffffffff;
export const maxPptxSlideGuides = 1_000;

const attr = (node: XmlElement | undefined, name: string): string | undefined => getOoxmlAttribute(node, '', name);
const children = (node: XmlElement | undefined, namespace: string | undefined, name: string | undefined): XmlElement[] =>
  node ? childOoxmlElements(node, namespace, name) : [];
const child = (node: XmlElement | undefined, namespace: string, name: string): XmlElement | undefined => children(node, namespace, name)[0];
const attribute = (localName: string, value: string) => ({ name: ooxmlName('', localName, ''), value });
const declare = (prefix: string, value: string) => ({
  name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value,
});
const enabled = (value: string | undefined) => value === '1' || value === 'true';

function guidePosition(value: number): number {
  if (!Number.isInteger(value) || value < -2_147_483_648 || value > 2_147_483_647) {
    throw new RangeError('PPTX guide position is outside ST_Coordinate32');
  }
  return value * step;
}

function guideId(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value <= maxGuideId ? value : undefined;
}

function nativeId(node: XmlElement): number | undefined {
  const id = attr(node, 'id');
  return id && /^\d+$/u.test(id) ? guideId(Number(id)) : undefined;
}

function readCoordinates(node: XmlElement): PptxSlideGuide {
  // Unitless pos is in eighths of a point. A universal measure already
  // specifies a physical length and must not be scaled a second time.
  const raw = attr(node, 'pos')?.trim() ?? '0';
  const measured = parsePptxUniversalMeasure(raw);
  return {
    orientation: attr(node, 'orient') === 'horz' ? 'horizontal' : 'vertical',
    position: measured ?? guidePosition(/^[+-]?\d+$/u.test(raw) ? Number(raw) : NaN),
  };
}

function extension(owner: XmlElement | undefined, namespace: string, uri: string) {
  const list = child(owner, namespace, 'extLst');
  const node = children(list, namespace, 'ext').find(item => attr(item, 'uri')?.toUpperCase() === uri);
  return { list, node };
}

function extendedList(root: XmlElement | undefined, list = slideList): XmlElement | undefined {
  return root && child(extension(root, root.name.namespaceUri, list.uri).node, extendedNamespace, list.name);
}

export const hasPptxExtendedSlideGuides = (root: XmlElement | undefined, list = slideList): boolean => Boolean(extendedList(root, list));

function guideMetadata(node: XmlElement) {
  const namespace = child(node, OOXML_NAMESPACE.strictPresentationml, 'extLst')
    ? OOXML_NAMESPACE.strictPresentationml : OOXML_NAMESPACE.presentationml;
  const slot = extension(node, namespace, guideSettingsExtension);
  return { ...slot, namespace, settings: child(slot.node, guideSettingsNamespace, 'settings') };
}

export function readPptxSlideGuides(root: XmlElement | undefined, legacyList: XmlElement | undefined,
  presentationml: string, theme: Theme, list = slideList): readonly PptxSlideGuide[] {
  const modern = extendedList(root, list);
  if (!modern) return Object.freeze(children(legacyList, presentationml, 'guide').slice(0, maxPptxSlideGuides)
    .map(node => Object.freeze(readCoordinates(node))));
  return Object.freeze(children(modern, extendedNamespace, 'guide').slice(0, maxPptxSlideGuides).map(node => {
    const id = nativeId(node);
    const name = attr(node, 'name');
    const userDrawn = attr(node, 'userDrawn');
    const { settings } = guideMetadata(node);
    const automatic = enabled(attr(settings, 'automaticColor'));
    const paint = automatic ? undefined : children(child(node, extendedNamespace, 'clr'), undefined, undefined)
      .find(element => ([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml] as readonly string[]).includes(element.name.namespaceUri));
    const { color, transparency } = parsePptxColorNode(paint as OoxmlXmlElement, theme);
    return Object.freeze({
      ...readCoordinates(node),
      ...(id !== undefined ? { id } : {}),
      ...(name !== undefined ? { name } : {}),
      ...(userDrawn !== undefined ? { userDrawn: enabled(userDrawn) } : {}),
      ...(typeof color === 'string' && color ? { color } : {}),
      ...(typeof transparency === 'number' ? { transparency } : {}),
      ...(paint && id !== undefined ? { colorSourceId: id } : {}),
      ...(enabled(attr(settings, 'locked')) ? { locked: true as const } : {}),
    });
  }));
}

export function validatePptxSlideGuides(source: unknown): PptxSlideGuide[] {
  if (!Array.isArray(source)) throw new TypeError('PPTX guides must be an array');
  if (source.length > maxPptxSlideGuides) throw new RangeError(`PPTX guides cannot exceed ${maxPptxSlideGuides}`);
  const guides = source.map((guide: Partial<PptxSlideGuide>, index): PptxSlideGuide => {
    if (!guide || typeof guide !== 'object' || Array.isArray(guide)) throw new TypeError(`PPTX guide ${index} must be an object`);
    if (guide.orientation !== 'horizontal' && guide.orientation !== 'vertical') throw new TypeError('Invalid PPTX guide orientation');
    if (typeof guide.position !== 'number' || !Number.isSafeInteger(guide.position * 2)) {
      throw new RangeError('PPTX guide position must be a whole or half EMU');
    }
    for (const id of [guide.id, guide.colorSourceId]) {
      if (id !== undefined && guideId(id) === undefined) throw new RangeError('PPTX guide ID must be an unsigned integer');
    }
    if (guide.color !== undefined && (typeof guide.color !== 'string' || !/^#[\da-f]{6}$/iu.test(guide.color))) {
      throw new TypeError('PPTX guide color must be a six-digit RGB color');
    }
    if (guide.transparency !== undefined && (!Number.isFinite(guide.transparency) || guide.transparency < 0 || guide.transparency > 100)) {
      throw new RangeError('PPTX guide transparency must be between 0 and 100');
    }
    if ((guide.locked !== undefined && typeof guide.locked !== 'boolean')
      || (guide.userDrawn !== undefined && typeof guide.userDrawn !== 'boolean')
      || (guide.name !== undefined && typeof guide.name !== 'string')) throw new TypeError('Invalid PPTX guide metadata');
    return {
      orientation: guide.orientation, position: guidePosition(Math.round(guide.position / step)),
      ...(guide.id !== undefined ? { id: guide.id } : {}),
      ...(guide.name !== undefined ? { name: guide.name } : {}),
      ...(guide.userDrawn !== undefined ? { userDrawn: guide.userDrawn } : {}),
      ...(guide.color !== undefined ? { color: guide.color.toUpperCase() } : {}),
      ...(guide.transparency !== undefined ? { transparency: guide.transparency } : {}),
      ...(guide.colorSourceId !== undefined ? { colorSourceId: guide.colorSourceId } : {}),
      ...(guide.locked ? { locked: true } : {}),
    };
  });
  const ids = guides.flatMap(guide => guide.id === undefined ? [] : [guide.id]);
  if (ids.length !== new Set(ids).size) throw new RangeError('PPTX guide IDs must be unique');
  return guides;
}

export function assignPptxSlideGuideIds(guides: readonly PptxSlideGuide[], previousIds: readonly number[],
  extended = false): readonly PptxSlideGuide[] {
  if (!extended && !guides.some(guide => Object.keys(guide).length > 2) && !previousIds.length) return guides;
  const used = new Set([...previousIds, ...guides.flatMap(guide => guide.id === undefined ? [] : [guide.id])]);
  let next = Math.max(0, ...used) + 1;
  return guides.map(guide => {
    if (guide.id !== undefined) return guide;
    if (next > maxGuideId) next = 1;
    while (used.has(next)) next++;
    const id = next++;
    used.add(id);
    return { ...guide, id };
  });
}

export function assertPptxSlideGuidesUnlocked(previous: readonly PptxSlideGuide[], next: readonly PptxSlideGuide[]): void {
  const after = new Map(next.map(guide => [guide.id, guide]));
  for (const guide of previous) {
    if (!guide.locked) continue;
    const edited = after.get(guide.id);
    if (!edited || edited.position !== guide.position || edited.orientation !== guide.orientation) {
      throw new Error('Unlock the PPTX guide before moving or deleting it');
    }
  }
}

export function writePptxExtendedSlideGuides(root: XmlElement, guides: readonly PptxSlideGuide[], extended = false, target = slideList): boolean {
  let modern = extendedList(root, target);
  if (!modern && !extended && !guides.some(guide => guide.id !== undefined)) return false;
  const namespace = root.name.namespaceUri;
  if (!modern) {
    let { list, node } = extension(root, namespace, target.uri);
    if (!list) {
      list = createElement(ooxmlName(root.name.prefix, 'extLst', namespace));
      root.children.push(list);
    }
    if (!node) {
      node = createElement(ooxmlName(list.name.prefix, 'ext', namespace), [attribute('uri', target.uri)]);
      list.children.push(node);
    }
    modern = createElement(ooxmlName('p15', target.name, extendedNamespace), [declare('p15', extendedNamespace)]);
    node.children.push(modern);
  }
  const authored = new Map(children(modern, extendedNamespace, 'guide').map(node => [nativeId(node), node]));
  const ids = assignPptxSlideGuideIds(guides, [...authored.keys()].filter(id => id !== undefined), true);
  const replacement = ids.map(guide => {
    const source = authored.get(guide.id);
    const node = source ? cloneOoxmlNode(source) as XmlElement : createElement(ooxmlName(modern.name.prefix, 'guide', extendedNamespace));
    setOoxmlAttribute(node, ooxmlName('', 'id', ''), String(guide.id));
    setOoxmlAttribute(node, ooxmlName('', 'orient', ''), guide.orientation === 'horizontal' ? 'horz' : 'vert');
    setOoxmlAttribute(node, ooxmlName('', 'pos', ''), String(guide.position / step));
    if (guide.name !== undefined) setOoxmlAttribute(node, ooxmlName('', 'name', ''), guide.name);
    if (guide.userDrawn !== undefined && enabled(attr(node, 'userDrawn')) !== guide.userDrawn) {
      setOoxmlAttribute(node, ooxmlName('', 'userDrawn', ''), guide.userDrawn ? '1' : '0');
    }
    const colorGuide = guide.colorSourceId === undefined ? undefined : authored.get(guide.colorSourceId);
    const originalColor = colorGuide && child(colorGuide, extendedNamespace, 'clr');
    const color = originalColor ? cloneOoxmlNode(originalColor) as XmlElement : createColor(modern.name.prefix, guide);
    if (colorGuide && originalColor && colorGuide !== source) {
      for (const declaration of colorGuide.attributes) {
        if (declaration.name.namespaceUri === OOXML_NAMESPACE.xmlns && !color.attributes.some(({ name }) =>
          name.qualifiedName === declaration.name.qualifiedName)) color.attributes.push({ ...declaration });
      }
    }
    const existing = child(node, extendedNamespace, 'clr');
    if (existing) node.children.splice(node.children.indexOf(existing), 1, color);
    else node.children.unshift(color);
    writeGuideSettings(node, Boolean(guide.locked), !originalColor && !guide.color);
    return node;
  });
  // Keep the list's extensions and unrelated markup after the guide sequence.
  const guideNodes = new Set(children(modern, extendedNamespace, 'guide'));
  const keep = modern.children.filter(node => !guideNodes.has(node as XmlElement));
  modern.children = [...replacement, ...keep];
  return true;
}

function createColor(prefix: string, guide: PptxSlideGuide): XmlElement {
  const drawingml = OOXML_NAMESPACE.drawingml;
  const transparency = guide.transparency;
  const transforms = transparency === undefined ? [] : [createElement(ooxmlName('a', 'alpha', drawingml),
    [attribute('val', String(Math.round((100 - transparency) * 1_000)))])];
  return createElement(ooxmlName(prefix, 'clr', extendedNamespace), [declare('a', drawingml)], [
    createElement(ooxmlName('a', 'srgbClr', drawingml), [attribute('val', guide.color?.slice(1) ?? '616C7A')], transforms),
  ]);
}

function writeGuideSettings(owner: XmlElement, locked: boolean, automaticColor: boolean): void {
  let { list, node, settings, namespace } = guideMetadata(owner);
  if (!locked && !automaticColor) {
    if (node && settings) {
      setOoxmlAttribute(settings, ooxmlName('', 'locked', ''), undefined);
      setOoxmlAttribute(settings, ooxmlName('', 'automaticColor', ''), undefined);
      if (settings.children.length || settings.attributes.some(a => a.name.namespaceUri !== OOXML_NAMESPACE.xmlns)) return;
      node.children.splice(node.children.indexOf(settings), 1);
      if (!children(node, undefined, undefined).length) list!.children.splice(list!.children.indexOf(node), 1);
      if (!children(list, undefined, undefined).length) owner.children.splice(owner.children.indexOf(list), 1);
    }
    return;
  }
  if (!list) {
    list = createElement(ooxmlName('p', 'extLst', namespace), [declare('p', namespace)]);
    owner.children.push(list);
  }
  if (!node) {
    node = createElement(ooxmlName(list.name.prefix, 'ext', namespace), [attribute('uri', guideSettingsExtension)]);
    list.children.push(node);
  }
  if (!settings) {
    settings = createElement(ooxmlName('mkGuide', 'settings', guideSettingsNamespace), [declare('mkGuide', guideSettingsNamespace)]);
    node.children.push(settings);
  }
  setOoxmlAttribute(settings, ooxmlName('', 'locked', ''), locked ? '1' : undefined);
  setOoxmlAttribute(settings, ooxmlName('', 'automaticColor', ''), automaticColor ? '1' : undefined);
}
