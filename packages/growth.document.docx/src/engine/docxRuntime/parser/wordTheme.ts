import { readThemeFormats, type ThemeFormats } from './wordThemeFormats.js';
import { themeDrawingOptions } from '../wordDrawingOptions.js';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName } from '@mokrew/document/opc/ooxml/index';

export const wordThemeSlots = ['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'] as const;
export type WordThemeSlot = typeof wordThemeSlots[number];
export const wordDefaultPalette: Record<WordThemeSlot, string> = {
  dk1:'000000', lt1:'FFFFFF', dk2:'243447', lt2:'F4F1EB', accent1:'2B6590', accent2:'A3533B',
  accent3:'5A7446', accent4:'725B8B', accent5:'347D80', accent6:'B27838', hlink:'105FAC', folHlink:'744283',
};
export const wordThemeFontRoles = ['latin','ea','cs'] as const;

const wordSlotNames: Record<string, WordThemeSlot> = {
  dark1:'dk1', light1:'lt1', dark2:'dk2', light2:'lt2',
  text1:'dk1', background1:'lt1', text2:'dk2', background2:'lt2',
  hyperlink:'hlink', followedHyperlink:'folHlink',
};
const mappingKeys: Record<string, string> = {
  text1:'t1', background1:'bg1', text2:'t2', background2:'bg2',
  accent1:'accent1', accent2:'accent2', accent3:'accent3', accent4:'accent4', accent5:'accent5', accent6:'accent6',
  hyperlink:'hyperlink', followedHyperlink:'followedHyperlink',
};
const hex = (value: unknown) => typeof value === 'string' && /^[0-9a-f]{6}$/iu.test(value) ? value.toUpperCase() : undefined;

type XmlName = ReturnType<typeof ooxmlName>;
export type WordThemeElement = { kind: 'element'; name: XmlName; attributes: {name: XmlName; value: string}[];
  children: (WordThemeElement | {kind: string; value?: string})[] };
type WordThemeDocument = { children?: { kind: string; name?: XmlName }[] };
type WordThemePalette = {
  palette: Record<WordThemeSlot,string>;
  authored: boolean;
  colorName?: string;
  fontName?: string;
  formats?: ThemeFormats;
  mappings: Record<string,string>;
  drawingOptions?: ReturnType<typeof themeDrawingOptions>;
};

export function wordThemeRoot(document: unknown): WordThemeElement | undefined {
  const root = (document as WordThemeDocument | undefined)?.children?.find(node => node.kind === 'element' && node.name?.localName === 'theme'
    && [OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml].includes(node.name.namespaceUri));
  return root as WordThemeElement | undefined;
}

export function parseWordThemePalette(document: unknown, mapping: WordThemeElement | undefined): WordThemePalette {
  const palette = { ...wordDefaultPalette };
  const root = wordThemeRoot(document);
  const ns = root?.name.namespaceUri;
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
  return {
    ...(root ? { drawingOptions:themeDrawingOptions(root) } : {}),
    ...(format ? { formats:readThemeFormats(format,palette) } : {}),
    palette, authored: Boolean(colors), colorName: getOoxmlAttribute(colors,undefined,'name'), fontName: getOoxmlAttribute(fonts,undefined,'name'),
    mappings: Object.fromEntries(Object.entries(mappingKeys).flatMap(([name,key]) => {
      const value = mapping && getOoxmlAttribute(mapping,mapping.name.namespaceUri,key);
      return value ? [[name,value]] : [];
    })),
  };
}

export function resolveWordThemeColor(theme: WordThemePalette | undefined, token: string | undefined, tint?: string, shade?: string): string | undefined {
  if (!token || token === 'none' || !theme?.authored) return;
  const mapped = theme.mappings[token] ?? token;
  const name = wordSlotNames[mapped] ?? mapped;
  const value = theme.palette[name as WordThemeSlot];
  if (!value) return;
  if (!/^[0-9a-f]{2}$/iu.test(shade ?? '') && !/^[0-9a-f]{2}$/iu.test(tint ?? '')) return value;
  const valueAt = (index: number) => Number.parseInt(value.slice(index,index+2),16) / 255;
  const r = valueAt(0), g = valueAt(2), b = valueAt(4);
  const max = Math.max(r,g,b), min = Math.min(r,g,b);
  const oldLight = (max + min) / 2;
  const span = max - min;
  const sat = span && span / (1 - Math.abs(2 * oldLight - 1));
  const tone = shade && /^[0-9a-f]{2}$/iu.test(shade) ? Number.parseInt(shade,16) / 255 : undefined;
  const light = tone !== undefined ? oldLight * tone : 1 - (1 - oldLight) * Number.parseInt(tint ?? 'FF',16) / 255;
  const spread = sat * (1 - Math.abs(2 * light - 1));
  const shift = light - spread / 2;
  const channel = (color: number) => Math.round(255 * (shift + (span ? (color - min) * spread / span : 0)))
    .toString(16).padStart(2,'0').toUpperCase();
  return [r,g,b].map(channel).join('');
}
