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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { resolveWordThemeColor, wordThemeSlotName } from '@mokrew/docx-shared/theme-tone';
import { readThemeFormats, type ThemeFormats } from './wordThemeFormats.js';
import { docxSharedValue } from '../ast/sharedValues.js';
import { themeDrawingOptions } from '../wordDrawingOptions.js';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

export const wordThemeSlots = ['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'] as const;
export type WordThemeSlot = typeof wordThemeSlots[number];
export const wordDefaultPalette: Record<WordThemeSlot, string> = {
  dk1:'000000', lt1:'FFFFFF', dk2:'243447', lt2:'F4F1EB', accent1:'2B6590', accent2:'A3533B',
  accent3:'5A7446', accent4:'725B8B', accent5:'347D80', accent6:'B27838', hlink:'105FAC', folHlink:'744283',
};
export const wordThemeFontRoles = ['latin','ea','cs'] as const;

const mappingKeys: Record<string, string> = {
  text1:'t1', background1:'bg1', text2:'t2', background2:'bg2',
  accent1:'accent1', accent2:'accent2', accent3:'accent3', accent4:'accent4', accent5:'accent5', accent6:'accent6',
  hyperlink:'hyperlink', followedHyperlink:'followedHyperlink',
};
const hex = (value: unknown) => typeof value === 'string' && /^[0-9a-f]{6}$/iu.test(value) ? value.toUpperCase() : undefined;

export type WordThemeElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type WordThemeDocument = import('@mokrew/document/opc/ooxml/index').OoxmlXmlDocument;
type WordThemePalette = {
  palette: Record<WordThemeSlot,string>;
  authored: boolean;
  family?: { name: string; id: string; variantId: string };
  obsoleteId?: string;
  colorName?: string;
  fontName?: string;
  formats?: ThemeFormats;
  mappings: Record<string,string>;
  drawingOptions?: ReturnType<typeof themeDrawingOptions>;
};

export function wordThemeRoot(document: WordThemeDocument|undefined): WordThemeElement | undefined {
  const root = document?.children.find((node):node is WordThemeElement => node.kind === 'element' && node.name?.localName === 'theme'
    && ([OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml]).some(uri => uri === node.name.namespaceUri));
  return root;
}

export const themeNamespace = 'http://schemas.microsoft.com/office/thememl/2012/main';

function themeGuid(node: WordThemeElement, namespace: string, key: string) {
  const value = getOoxmlAttribute(node,namespace,key);
  return typeof value==='string' && docxSharedValue('Guid',value,node.name.namespaceUri===OOXML_NAMESPACE.strictDrawingml)
    ? value.trim() : undefined;
}

// The deprecated qualified id on the theme is independent of the family's local id and vid.
export function obsoleteThemeId(root: WordThemeElement) {
  return themeGuid(root,themeNamespace,'id');
}

export function removeObsoleteThemeId(root: WordThemeElement, expected: string) {
  if (obsoleteThemeId(root)!==expected) throw new Error('The original theme identifier is missing or has changed');
  setOoxmlAttribute(root,ooxmlName('','id',themeNamespace),undefined);
}

function themeFamily(root: WordThemeElement) {
  const ns = root.name.namespaceUri;
  const lists = childOoxmlElements(root,ns,'extLst');
  if (lists.length!==1) return;
  const matches: WordThemeElement[] = [];
  for (const ext of childOoxmlElements(itemAt(lists, 0),ns,'ext')) {
    const children = childOoxmlElements(ext,undefined,undefined);
    const uri = getOoxmlAttribute(ext,'','uri')?.trim();
    // Office-authored themes also use a GUID for this same extension slot.
    if (children.length!==1 || uri!==themeNamespace && uri?.toUpperCase()!=='{05A4C25C-085E-4340-85A3-A5531E510DB2}') continue;
    const node = itemAt(children, 0);
    if (node.name.namespaceUri===themeNamespace && node.name.localName==='themeFamily') matches.push(node);
  }
  if (matches.length!==1) return;
  const family = itemAt(matches, 0);
  const children = childOoxmlElements(family,undefined,undefined);
  if (children.length>1 || children.length && (itemAt(children, 0).name.namespaceUri!==themeNamespace || itemAt(children, 0).name.localName!=='extLst')) return;
  const name = getOoxmlAttribute(family,'','name');
  const id = themeGuid(family,'','id'), variantId = themeGuid(family,'','vid');
  if (typeof name==='string' && id && variantId) return {name,id,variantId};
  return undefined;
}

// The document maps references, never the slots displayed by the palette editor.
// Resolve every destination against the original scheme, including swaps.
const drawingRoles: Record<string,string> = {
  text1:'tx1', background1:'bg1', text2:'tx2', background2:'bg2',
  hyperlink:'hlink', followedHyperlink:'folHlink',
};
function drawingColors(palette:WordThemePalette['palette'], mappings:WordThemePalette['mappings']) {
  const effective:Record<string,string> = {...palette};
  for (const [role,destination] of Object.entries(mappings)) {
    const name = wordThemeSlotName(destination);
    const slot = wordThemeSlots.find(candidate => candidate === name);
    if (slot) effective[drawingRoles[role] ?? role] = palette[slot];
  }
  return effective;
}

export function parseWordThemePalette(document: WordThemeDocument|undefined, mapping: WordThemeElement | undefined) {
  const palette = { ...wordDefaultPalette };
  const root = wordThemeRoot(document);
  const ns = root?.name.namespaceUri ?? '';
  const elements = root && firstOoxmlElement(root,ns,'themeElements');
  const colors = elements && firstOoxmlElement(elements,ns,'clrScheme');
  const fonts = elements && firstOoxmlElement(elements,ns,'fontScheme');
  const format = elements && firstOoxmlElement(elements,ns,'fmtScheme');
  for (const name of wordThemeSlots) {
    const element = colors && firstOoxmlElement(colors,ns,name);
    const paint = element && childOoxmlElements(element,ns,undefined)[0];
    const value = getOoxmlAttribute(paint,undefined,paint?.name.localName === 'sysClr' ? 'lastClr' : 'val');
    palette[name] = hex(value) ?? palette[name];
  }
  const family = root && themeFamily(root);
  const obsoleteId = root && obsoleteThemeId(root);
  const mappings:Record<string,string> = Object.fromEntries(Object.entries(mappingKeys).flatMap(([name,key]) => {
    const value = mapping && getOoxmlAttribute(mapping,mapping.name.namespaceUri,key);
    return value ? [[name,value]] : [];
  }));
  const drawingPalette = drawingColors(palette,mappings);
  const themePalette:WordThemePalette = {
    ...(family ? {family} : {}),
    ...(obsoleteId ? {obsoleteId} : {}),
    ...(root ? { drawingOptions:themeDrawingOptions(root) } : {}),
    ...(format ? { formats:readThemeFormats(format,drawingPalette) } : {}),
    palette, authored: Boolean(colors), ...optionalField('colorName', getOoxmlAttribute(colors,undefined,'name')), ...optionalField('fontName', getOoxmlAttribute(fonts,undefined,'name')),
    mappings,
  };
  return {themePalette,drawingPalette};
}

type SurfaceInk = {
  color?: string; themeColor?: string; themeTint?: string; themeShade?: string;
  themeFill?: string; themeFillTint?: string; themeFillShade?: string;
};
type Surface = { borders?: Record<string,SurfaceInk>; shading?: SurfaceInk };

// Apply the palette after style inheritance. The original direct and style
// records still carry their authored fallback colors for editing and saving.
export function themedWordSurface<T extends Surface>(theme: WordThemePalette | undefined, source: T): T {
  if (!theme?.authored) return source;
  const ink = (v: SurfaceInk) => resolveWordThemeColor(theme,v.themeColor,v.themeTint,v.themeShade);
  let result = source;
  if (source.borders) {
    let edges = source.borders;
    for (const [side,edge] of Object.entries(edges)) {
      const color = ink(edge);
      if (!color) continue;
      if (edges === source.borders) edges = {...edges};
      edges[side] = {...edge,color:'#'+color};
    }
    if (edges !== source.borders) result = {...result,borders:edges};
  }
  const shade = source.shading;
  if (shade) {
    const color = ink(shade);
    const fill = resolveWordThemeColor(theme,shade.themeFill,shade.themeFillTint,shade.themeFillShade);
    if (color || fill) result = {...result,shading:{...shade,...(color?{color:'#'+color}:{}),...(fill?{fill:'#'+fill}:{})}};
  }
  return result;
}
